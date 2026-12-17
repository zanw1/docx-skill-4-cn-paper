import { after, before, test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync, spawnSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

function findBasePython() {
  const candidates = process.platform === 'win32'
    ? [
        { cmd: 'python', prefixArgs: [] },
        { cmd: 'py', prefixArgs: ['-3'] },
        { cmd: 'python3', prefixArgs: [] },
      ]
    : [
        { cmd: 'python3', prefixArgs: [] },
        { cmd: 'python', prefixArgs: [] },
      ];

  for (const cand of candidates) {
    const res = spawnSync(
      cand.cmd,
      [...cand.prefixArgs, '-c', 'import sys; assert sys.version_info[0] == 3'],
      { stdio: 'ignore' }
    );
    if (res.status === 0) return cand;
  }
  throw new Error('Python 3 is required to run smoke tests.');
}

function resolveXsdPython(basePython) {
  const direct = spawnSync(
    basePython.cmd,
    [...basePython.prefixArgs, '-c', 'import lxml, defusedxml'],
    { stdio: 'ignore' }
  );
  if (direct.status === 0) {
    return { ...basePython, hasLxml: true };
  }
  if (process.env.DOCX_DISABLE_UV !== '1') {
    const uvCheck = spawnSync('uv', ['--version'], { stdio: 'ignore' });
    if (uvCheck.status === 0) {
      return {
        cmd: 'uv',
        prefixArgs: ['run', '--with', 'lxml', '--with', 'defusedxml', 'python'],
        hasLxml: true,
      };
    }
  }
  return { ...basePython, hasLxml: false };
}

function runCmd(cmd, args, { cwd = ROOT, env = process.env, allowFail = false } = {}) {
  const res = spawnSync(cmd, args, {
    cwd,
    encoding: 'utf8',
    maxBuffer: 50 * 1024 * 1024,
    env: {
      ...env,
      PYTHONUTF8: '1',
      PYTHONIOENCODING: 'utf-8',
    },
  });
  if (!allowFail && res.status !== 0) {
    throw new Error(
      `Command failed (status=${res.status}): ${cmd} ${args.join(' ')}\nSTDOUT:\n${res.stdout}\nSTDERR:\n${res.stderr}`
    );
  }
  return res;
}

const BASE_PY = findBasePython();
const XSD_PY = resolveXsdPython(BASE_PY);

let tmpRoot;
let goldenDocx;

before(() => {
  tmpRoot = fs.mkdtempSync(path.join(os.tmpdir(), 'docx-editor-cn-smoke-'));
  goldenDocx = path.join(tmpRoot, 'paper.docx');
});

after(() => {
  if (tmpRoot && fs.existsSync(tmpRoot)) {
    fs.rmSync(tmpRoot, { recursive: true, force: true });
  }
});

function runValidate(targetPath, originalPath = null) {
  if (process.env.DOCX_REQUIRE_XSD === '1') {
    assert.equal(XSD_PY.hasLxml, true, 'DOCX_REQUIRE_XSD=1 set, but lxml+defusedxml/uv unavailable');
  }
  const args = [...XSD_PY.prefixArgs, path.join(ROOT, 'scripts', 'office', 'validate.py'), targetPath];
  if (originalPath) {
    args.push('--original', originalPath);
  }
  const res = runCmd(XSD_PY.cmd, args);
  assert.match(res.stdout, /All validations PASSED!/);
  if (process.env.DOCX_REQUIRE_XSD === '1') {
    assert.equal(
      res.stderr.includes('skipped XSD check'),
      false,
      `Expected full XSD check, but stderr reported skipped XSD: ${res.stderr}`
    );
  }
  return res;
}

test('1. Golden Markdown -> DOCX AST conversion & OOXML validation', () => {
  const inputMd = path.join(ROOT, 'example', 'markdown论文', '测试论文.md');
  runCmd(process.execPath, [path.join(ROOT, 'scripts', 'md2docx.mjs'), inputMd, goldenDocx]);
  assert.equal(fs.existsSync(goldenDocx), true);

  const inspectPy = `
import json, sys, zipfile
import xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

with zipfile.ZipFile(sys.argv[1], "r") as zf:
    doc_root = ET.fromstring(zf.read("word/document.xml"))
    settings_root = ET.fromstring(zf.read("word/settings.xml"))
    media_files = [n for n in zf.namelist() if n.startswith("word/media/") and not n.endswith("/")]

tbls = doc_root.findall(f".//{{{W_NS}}}tbl")
formula_tbls = 0
data_tbls = 0
for t in tbls:
    rows = t.findall(f"./{{{W_NS}}}tr")
    cols = rows[0].findall(f"./{{{W_NS}}}tc") if rows else []
    if len(rows) == 1 and len(cols) == 3 and t.find(f".//{{{M_NS}}}oMath") is not None:
        formula_tbls += 1
    else:
        data_tbls += 1
omaths = doc_root.findall(f".//{{{M_NS}}}oMath")
blips = doc_root.findall(f".//{{{A_NS}}}blip")
raw_dollars = sum(1 for t in doc_root.findall(f".//{{{W_NS}}}t") if t.text and "$$" in t.text)
uf = settings_root.find(f"{{{W_NS}}}updateFields")
has_uf = uf is not None and uf.get(f"{{{W_NS}}}val") in (None, "true", "1")

print(json.dumps({
    "total_tbl": len(tbls),
    "formula_tbl": formula_tbls,
    "data_tbl": data_tbls,
    "omath_count": len(omaths),
    "blip_count": len(blips),
    "media_count": len(media_files),
    "raw_dollar_dollar": raw_dollars,
    "has_update_fields": has_uf,
}))
`;
  const inspectRes = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, '-c', inspectPy, goldenDocx]);
  const stats = JSON.parse(inspectRes.stdout);

  assert.equal(stats.total_tbl, 41);
  assert.equal(stats.formula_tbl, 40);
  assert.equal(stats.data_tbl, 1);
  assert.ok(stats.omath_count >= 360, `Expected >= 360 <m:oMath>, got ${stats.omath_count}`);
  assert.equal(stats.blip_count, 6);
  assert.equal(stats.media_count, 6);
  assert.equal(stats.raw_dollar_dollar, 0);
  assert.equal(stats.has_update_fields, true);

  runValidate(goldenDocx);
});

test('2. Template injection & migration CT_Settings w:updateFields ordering regression', () => {
  assert.equal(fs.existsSync(goldenDocx), true, 'goldenDocx should be built in test 1');

  const syntheticTpl = path.join(tmpRoot, 'synthetic_tpl.docx');
  const buildTplPy = `
import sys, zipfile
import xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"

ET.register_namespace("w", W_NS)
ET.register_namespace("w14", W14_NS)
ET.register_namespace("mc", MC_NS)

with zipfile.ZipFile(sys.argv[1], "r") as zin, zipfile.ZipFile(sys.argv[2], "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "word/settings.xml":
            root = ET.fromstring(data)
            root.set(f"{{{MC_NS}}}Ignorable", "w14")
            for child in list(root):
                root.remove(child)
            doc_id = ET.Element(f"{{{W14_NS}}}docId")
            doc_id.set(f"{{{W14_NS}}}val", "12345678")
            tab_stop = ET.Element(f"{{{W_NS}}}defaultTabStop")
            tab_stop.set(f"{{{W_NS}}}val", "420")
            shape_def = ET.Element(f"{{{W_NS}}}shapeDefaults")
            dec_sym = ET.Element(f"{{{W_NS}}}decimalSymbol")
            dec_sym.set(f"{{{W_NS}}}val", ".")
            root.extend([doc_id, tab_stop, shape_def, dec_sym])
            data = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        zout.writestr(item, data)
`;
  runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, '-c', buildTplPy, goldenDocx, syntheticTpl]);

  const smallMd = path.join(tmpRoot, 'small.md');
  fs.writeFileSync(
    smallMd,
    '# 测试模板注入\n\n## 一、引言\n\n正文段落含有行内公式 $E = mc^2$。\n',
    'utf8'
  );

  const fromTplDocx = path.join(tmpRoot, 'from_tpl.docx');
  runCmd(process.execPath, [
    path.join(ROOT, 'scripts', 'md2docx.mjs'),
    smallMd,
    fromTplDocx,
    '--template',
    syntheticTpl,
  ]);

  const migratedDocx = path.join(tmpRoot, 'migrated.docx');
  runCmd(BASE_PY.cmd, [
    ...BASE_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'migrate_docx_template.py'),
    goldenDocx,
    migratedDocx,
    '--template',
    syntheticTpl,
  ]);

  const checkOrderPy = `
import json, sys, zipfile
import xml.etree.ElementTree as ET

with zipfile.ZipFile(sys.argv[1], "r") as zf:
    root = ET.fromstring(zf.read("word/settings.xml"))
tags = [c.tag.split("}")[-1] for c in root]
print(json.dumps(tags))
`;
  for (const outDocx of [fromTplDocx, migratedDocx]) {
    const res = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, '-c', checkOrderPy, outDocx]);
    const tags = JSON.parse(res.stdout);
    const idxTab = tags.indexOf('defaultTabStop');
    const idxUf = tags.indexOf('updateFields');
    const idxShape = tags.indexOf('shapeDefaults');
    const idxDec = tags.indexOf('decimalSymbol');
    assert.ok(idxTab !== -1 && idxUf !== -1 && idxShape !== -1 && idxDec !== -1, `Missing expected tags: ${tags}`);
    assert.ok(idxTab < idxUf, `Expected updateFields after defaultTabStop, got: ${tags}`);
    assert.ok(idxUf < idxShape && idxUf < idxDec, `Expected updateFields before shapeDefaults/decimalSymbol, got: ${tags}`);

    runValidate(outDocx, syntheticTpl);
  }
});

test('3. Surgical OOXML round-trip & pack.py validation with and without --original', () => {
  assert.equal(fs.existsSync(goldenDocx), true, 'goldenDocx should be built in test 1');

  const unpackedDir = path.join(tmpRoot, 'unpacked_roundtrip');
  runCmd(BASE_PY.cmd, [
    ...BASE_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'office', 'unpack.py'),
    goldenDocx,
    unpackedDir,
  ]);

  runCmd(BASE_PY.cmd, [
    ...BASE_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'table.py'),
    unpackedDir,
    '9-1',
    '冒烟测试表',
    '--headers',
    '["参数","说明"]',
    '--rows',
    '[["alpha","学习率"]]',
    '--aligns',
    'center,left',
    '--total-width',
    '9070',
    '--anchor',
    '为便于后续讨论',
  ]);

  runCmd(BASE_PY.cmd, [
    ...BASE_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'comment.py'),
    unpackedDir,
    '0',
    '请核对参数',
    '--author',
    'Reviewer',
    '--initials',
    'R',
  ]);

  // pack.py WITHOUT --original must STILL run DOCXSchemaValidator and report PASSED!
  const repackedNoOrig = path.join(tmpRoot, 'repacked_no_orig.docx');
  const packNoOrigRes = runCmd(XSD_PY.cmd, [
    ...XSD_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'office', 'pack.py'),
    unpackedDir,
    repackedNoOrig,
  ]);
  assert.match(packNoOrigRes.stdout, /All validations PASSED!/);
  assert.equal(fs.existsSync(repackedNoOrig), true);

  // pack.py WITH --original must also pass
  const repackedWithOrig = path.join(tmpRoot, 'repacked_with_orig.docx');
  const packWithOrigRes = runCmd(XSD_PY.cmd, [
    ...XSD_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'office', 'pack.py'),
    unpackedDir,
    repackedWithOrig,
    '--original',
    goldenDocx,
  ]);
  assert.match(packWithOrigRes.stdout, /All validations PASSED!/);

  // Negative check: pack.py WITHOUT --original must reject broken XML
  const brokenDir = path.join(tmpRoot, 'unpacked_broken');
  fs.cpSync(unpackedDir, brokenDir, { recursive: true });
  fs.writeFileSync(path.join(brokenDir, 'word', 'document.xml'), '<w:document><w:broken></w:document>', 'utf8');
  const brokenOut = path.join(tmpRoot, 'broken.docx');
  const brokenRes = runCmd(
    XSD_PY.cmd,
    [...XSD_PY.prefixArgs, path.join(ROOT, 'scripts', 'office', 'pack.py'), brokenDir, brokenOut],
    { allowFail: true }
  );
  assert.notEqual(brokenRes.status, 0, 'pack.py without --original must fail on malformed XML');
});

test('4. Priority 2 --config & double-column 2->1->2 --wide-figures layout', async () => {
  const wideDir = path.join(tmpRoot, 'wide_case');
  fs.mkdirSync(wideDir, { recursive: true });
  fs.copyFileSync(
    path.join(ROOT, 'example', 'markdown论文', 'images', '1.jpg'),
    path.join(wideDir, '1.jpg')
  );

  // 4a. Priority 2 --config JSON spec
  const cfgPath = path.join(wideDir, 'custom_spec.json');
  fs.writeFileSync(
    cfgPath,
    JSON.stringify({
      sizes: { body: 21, caption: 21 },
      numberingMode: 'continuous',
    }),
    'utf8'
  );
  const cfgMd = path.join(wideDir, 'cfg.md');
  fs.writeFileSync(cfgMd, '# 自定义配置测试\n\n## 1 引言\n\n正文小五号测试段落 $a^2+b^2=c^2$。\n', 'utf8');
  const cfgDocx = path.join(tmpRoot, 'from_config.docx');
  runCmd(process.execPath, [
    path.join(ROOT, 'scripts', 'md2docx.mjs'),
    cfgMd,
    cfgDocx,
    '--config',
    cfgPath,
  ]);
  runValidate(cfgDocx);

  // 4b. Double-column template + --wide-figures (2 -> 1 -> 2 continuous sections)
  const { createRequire } = await import('node:module');
  const require = createRequire(import.meta.url);
  const { createDocBuilder } = require(path.join(ROOT, 'scripts', 'new_doc.js'));
  const b = createDocBuilder({ numberingMode: 'continuous' });
  const twoColTpl = path.join(wideDir, 'two_col_tpl.docx');
  const tplBuf = await b.toBuffer([
    b.columnSection([b.h1Plain('1 引言'), b.body('模板占位双栏正文。')], 2),
  ]);
  fs.writeFileSync(twoColTpl, tplBuf);

  const mdPath = path.join(wideDir, 'wide.md');
  fs.writeFileSync(
    mdPath,
    '# 双栏通栏测试\n\n## 1 引言\n\n第一段双栏正文内容。\n\n![系统架构总览图](1.jpg)\n\n第二段双栏正文内容。\n',
    'utf8'
  );

  const wideDocx = path.join(tmpRoot, 'wide.docx');
  runCmd(process.execPath, [
    path.join(ROOT, 'scripts', 'md2docx.mjs'),
    mdPath,
    wideDocx,
    '--template',
    twoColTpl,
    '--wide-figures',
  ]);

  const checkSectionsPy = `
import json, sys, zipfile
import xml.etree.ElementTree as ET

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
with zipfile.ZipFile(sys.argv[1], "r") as zf:
    root = ET.fromstring(zf.read("word/document.xml"))

sect_prs = root.findall(f".//{{{W_NS}}}sectPr")
cols_nums = []
sect_types = []
for sp in sect_prs:
    cols = sp.find(f"{{{W_NS}}}cols")
    cols_nums.append(cols.get(f"{{{W_NS}}}num") if cols is not None else None)
    st = sp.find(f"{{{W_NS}}}type")
    sect_types.append(st.get(f"{{{W_NS}}}val") if st is not None else None)

print(json.dumps({"cols_nums": cols_nums, "sect_types": sect_types}))
`;
  const res = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, '-c', checkSectionsPy, wideDocx]);
  const info = JSON.parse(res.stdout);
  assert.ok(info.cols_nums.includes('2'), `Expected 2-column section in ${JSON.stringify(info)}`);
  assert.ok(info.cols_nums.includes('1'), `Expected 1-column wide-figure section in ${JSON.stringify(info)}`);
  assert.ok(info.sect_types.includes('continuous'), `Expected continuous section break in ${JSON.stringify(info)}`);

  runValidate(wideDocx, twoColTpl);
});

test('5. Cross-platform office_backend, soffice & CLI help unit checks', () => {
  const unitPy = `
import os
import sys
import tempfile
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(${JSON.stringify(path.join(ROOT, 'scripts'))})))
from office import office_backend, soffice

assert office_backend.resolve_backend_order("auto", platform="win32") == ["word", "wps", "libreoffice"]
assert office_backend.resolve_backend_order("auto", platform="darwin") == ["libreoffice"]
assert office_backend.resolve_backend_order("auto", platform="linux") == ["libreoffice"]
assert office_backend.resolve_backend_order("libreoffice", platform="win32") == ["libreoffice"]

try:
    office_backend.resolve_backend_order("word", platform="darwin")
    raise AssertionError("Expected RuntimeError for word backend on darwin")
except RuntimeError:
    pass

try:
    office_backend.resolve_backend_order("invalid-backend", platform="win32")
    raise AssertionError("Expected ValueError for invalid backend")
except ValueError:
    pass

with mock.patch.object(soffice.sys, "platform", "win32"):
    env_win = soffice.get_soffice_env()
    assert "SAL_USE_VCLPLUGIN" not in env_win

with mock.patch.object(soffice.sys, "platform", "darwin"):
    env_mac = soffice.get_soffice_env()
    assert "SAL_USE_VCLPLUGIN" not in env_mac

with tempfile.TemporaryDirectory() as td:
    lo_dir = Path(td) / "LibreOffice" / "program"
    lo_dir.mkdir(parents=True)
    com_bin = lo_dir / "soffice.com"
    exe_bin = lo_dir / "soffice.exe"
    com_bin.write_text("", encoding="utf-8")
    exe_bin.write_text("", encoding="utf-8")
    with mock.patch.object(soffice.sys, "platform", "win32"), \
         mock.patch.object(soffice.shutil, "which", return_value=None), \
         mock.patch.dict(os.environ, {"SOFFICE_BIN": "", "PROGRAMFILES": td, "PROGRAMFILES(X86)": td}, clear=False):
        resolved = soffice.find_soffice_binary()
        assert resolved == str(com_bin), f"Expected soffice.com priority, got {resolved}"

print("UNIT_OK")
`;
  const unitRes = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, '-c', unitPy]);
  assert.match(unitRes.stdout, /UNIT_OK/);

  const renderHelp = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, path.join(ROOT, 'scripts', 'render_docx.py'), '--help']);
  assert.match(renderHelp.stdout, /--backend/);
  assert.match(renderHelp.stdout, /--pdf-renderer/);

  const inspectHelp = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, path.join(ROOT, 'scripts', 'inspect_template.py'), '--help']);
  assert.match(inspectHelp.stdout, /--backend/);

  const acceptHelp = runCmd(BASE_PY.cmd, [...BASE_PY.prefixArgs, path.join(ROOT, 'scripts', 'accept_changes.py'), '--help']);
  assert.match(acceptHelp.stdout, /--backend/);
});

test('6. Tier 2 optional visual render smoke test (render_docx.py)', (t) => {
  if (process.env.DOCX_RUN_RENDER_TEST !== '1') {
    t.skip('Set DOCX_RUN_RENDER_TEST=1 to run Office + PDF->PNG visual QA smoke test');
    return;
  }
  assert.equal(fs.existsSync(goldenDocx), true, 'goldenDocx should be built in test 1');

  const qaDir = path.join(tmpRoot, 'qa_pages');
  const res = runCmd(BASE_PY.cmd, [
    ...BASE_PY.prefixArgs,
    path.join(ROOT, 'scripts', 'render_docx.py'),
    goldenDocx,
    '--output-dir',
    qaDir,
    '--keep-pdf',
  ]);
  const lines = res.stdout.trim().split(/\r?\n/).filter(Boolean);
  assert.ok(lines.length >= 8 && lines.length <= 40, `Unexpected rendered page count: ${lines.length}`);
  for (const pngPath of lines) {
    assert.equal(fs.existsSync(pngPath), true, `Missing PNG on stdout: ${pngPath}`);
    assert.ok(fs.statSync(pngPath).size > 0, `Empty PNG: ${pngPath}`);
  }
  const pdfFiles = fs.readdirSync(qaDir).filter((f) => f.endsWith('.pdf'));
  assert.equal(pdfFiles.length, 1, 'Expected retained PDF in qa_pages');
  assert.ok(fs.statSync(path.join(qaDir, pdfFiles[0])).size > 0, 'Retained PDF is empty');
});
