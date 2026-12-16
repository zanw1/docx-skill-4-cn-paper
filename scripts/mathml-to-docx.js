/**
 * mathml-to-docx.js - Compatibility shim delegating MathML -> OMML -> docx component to omml.js
 */

'use strict';

const { mathmlToOmmlString, ommlStringToDocxComponent } = require('./omml');

/**
 * Convert MathML string to an array containing a single unwrapped <m:oMath> docx component.
 * @param {string} mathml
 * @returns {Array}
 */
function mathmlToDocxChildren(mathml) {
  if (!mathml) return [];
  try {
    const omml = mathmlToOmmlString(mathml);
    const component = ommlStringToDocxComponent(omml);
    return component ? [component] : [];
  } catch (err) {
    console.warn('[mathml-to-docx] Conversion error:', err.message);
    return [];
  }
}

module.exports = { mathmlToDocxChildren };
