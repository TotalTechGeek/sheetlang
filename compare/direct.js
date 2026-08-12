/**
 * sheetlang vs. libraries with a similar design point: expressions/formulas over
 * plain JS objects (not a spreadsheet grid).
 *
 *   - formulajs           Excel-function implementations as plain JS functions.
 *                          No formula-string parser — you call FORMULAJS.ROUND(...)
 *                          yourself. Closest match to sheetlang's function library.
 *   - hot-formula-parser   Parses Excel-style formula strings and evaluates them
 *                          against named variables (setVariable). Closest match to
 *                          sheetlang's parser + evaluator design.
 *   - expr-eval            Generic (non-Excel-syntax) expression language over
 *                          plain objects. No IF/error-as-value/Excel semantics.
 *   - jexl                 Generic expression/transform language over plain
 *                          objects, async by design.
 *
 * None of these carry a restrictive licence, so this file lives in the main repo's
 * npm scripts (unlike head-to-head.js, which is HyperFormula-only and GPL-isolated).
 */

import { build, evaluate, functionNames } from '../src/index.js'
import formulajs from 'formulajs'
import { Parser as HotFormulaParser } from 'hot-formula-parser'
import { Parser as ExprEvalParser } from 'expr-eval'
import jexl from 'jexl'

function bench (label, iterations, fn) {
  fn(); fn()
  const started = process.hrtime.bigint()
  for (let i = 0; i < iterations; i++) fn(i)
  return { label, perOp: Number(process.hrtime.bigint() - started) / iterations }
}

function report (title, note, rows) {
  console.log(`\n\x1b[1m${title}\x1b[0m`)
  if (note) console.log(`\x1b[2m${note}\x1b[0m`)
  const format = (ns) => (ns > 1e6 ? `${(ns / 1e6).toFixed(2)} ms` : ns > 1000 ? `${(ns / 1000).toFixed(2)} µs` : `${ns.toFixed(0)} ns`)
  const width = Math.max(...rows.map((r) => r.label.length))
  const fastest = Math.min(...rows.map((r) => r.perOp))
  for (const r of rows) {
    const marker = r.perOp === fastest ? '  <-- fastest' : ''
    console.log(`  ${r.label.padEnd(width)}  ${format(r.perOp).padStart(10)}${marker}`)
  }
}

console.log(`sheetlang: ${functionNames.length} functions`)

// ---------------------------------------------------------------------------
// 1. Scalar formula over many rows — the workload sheetlang is built for
// ---------------------------------------------------------------------------
{
  const rows = Array.from({ length: 1000 }, (_, i) => ({
    qty: (i % 9) + 1, price: 19.99, discount: (i % 5) / 100
  }))

  const priced = build('=ROUND(qty * price * (1 - discount), 2)')
  let i = 0
  const sheetlangRow = bench('sheetlang: build() once, run per row', 2e5, () => priced(rows[i++ % 1000]))

  // formulajs has no formula string at all — this is the JS you'd hand-write.
  i = 0
  const formulajsRow = bench('formulajs: call ROUND() by hand', 2e5, () => {
    const r = rows[i++ % 1000]
    return formulajs.ROUND(r.qty * r.price * (1 - r.discount), 2)
  })

  const hotParser = new HotFormulaParser()
  hotParser.on('callVariable', (name, done) => done(hotParser._row?.[name]))
  i = 0
  const hotRow = bench('hot-formula-parser: parse() per row (no reuse — it cannot precompile)', 2e4, () => {
    hotParser._row = rows[i++ % 1000]
    return hotParser.parse('ROUND(qty * price * (1 - discount), 2)')
  })

  const exprEval = new ExprEvalParser().parse('round(qty * price * (1 - discount) * 100) / 100')
  i = 0
  const exprEvalRow = bench('expr-eval: precompiled expression, run per row', 2e5, () => exprEval.evaluate(rows[i++ % 1000]))

  report('1. Scalar formula/expression per row of data (1,000-row cycle)',
    'formulajs has no parser (hand-written call); hot-formula-parser re-parses every row (no compile step exists); jexl is async, excluded from a sync per-row loop.',
    [sheetlangRow, formulajsRow, hotRow, exprEvalRow])
}

// ---------------------------------------------------------------------------
// 2. One-off evaluation of a formula string (parse + run, no reuse)
// ---------------------------------------------------------------------------
{
  const data = { qty: 3, price: 19.99, discount: 0.1 }

  const sheetlangOnce = bench('sheetlang: evaluate()', 2e4, () =>
    evaluate('=ROUND(qty * price * (1 - discount), 2)', data))

  const hotParser = new HotFormulaParser()
  hotParser.on('callVariable', (name, done) => done(data[name]))
  const hotOnce = bench('hot-formula-parser: parse()', 2e4, () =>
    hotParser.parse('ROUND(qty * price * (1 - discount), 2)'))

  const exprEvalOnce = bench('expr-eval: parse() + evaluate()', 2e4, () =>
    new ExprEvalParser().parse('round(qty * price * (1 - discount) * 100) / 100').evaluate(data))

  report('2. One-off parse + evaluate (no reuse)',
    'formulajs and jexl excluded: formulajs has no string parser, jexl.eval() is async and cannot be timed in the same sync loop fairly.',
    [sheetlangOnce, hotOnce, exprEvalOnce])
}

// ---------------------------------------------------------------------------
// 3. Nested / non-grid data — sheetlang's actual differentiator
// ---------------------------------------------------------------------------
console.log('\n\x1b[1m3. Nested object data with a collection aggregate\x1b[0m')
{
  const data = {
    customer: { address: { city: 'Lisbon' } },
    orders: [{ total: 120 }, { total: 80 }, { total: 40 }]
  }

  console.log('  sheetlang:', JSON.stringify(
    evaluate('=customer.address.city & ": " & SUM(orders[*].total)', data)))

  const exprEvalExpr = new ExprEvalParser().parse('customer.address.city')
  console.log('  expr-eval:  path access only —', JSON.stringify(exprEvalExpr.evaluate(data)),
    '— no SUM-of-collection function exists; you supply your own reduce.')

  const jexlResult = await jexl.eval('orders[.total > 50]', data)
  console.log('  jexl:       has a filter transform,', JSON.stringify(jexlResult),
    '— but no built-in SUM/aggregate function library (235 vs 0).')

  console.log('  hot-formula-parser / formulajs: operate on a flat variable/cell namespace, no dotted-path or array indexing at all.')
}

console.log()
