/**
 * Formula text -> JSON Logic.
 *
 * The parser generated from `grammar.gram` already emits JSON Logic, so this
 * module is only responsible for supplying the known-function set and turning a
 * parse failure into something with a readable message and a location.
 */

import * as parser from './parser.js'
import { FormulaSyntaxError } from './errors.js'

// The semantic methods live in `grammar.gram`'s `methods { ... }` block and are
// generated into the parser, which registers them itself. These come back out
// of it because `compile()` needs them: the block's named exports are re-exported
// by the generated module.
const { useFunctionSet, DEFAULT_FUNCTION_NAMES, DEFAULT_UNARY_NAMES } = parser

const toSet = (names) => new Set(Array.from(names, (name) => String(name).toUpperCase()))

/**
 * Compile a formula into a JSON Logic tree.
 *
 * @param {string} source e.g. `=SUM(A1:A10) * (1 + taxRate)`
 * @param {{ functions?: Iterable<string> | null, unaryFunctions?: Iterable<string> }} [options]
 *   `functions` overrides the set of names accepted; pass `null` to skip the
 *   check entirely (useful when the engine is extended at runtime).
 *   `unaryFunctions` names the functions to emit in the collapsed `{ FN: x }` form;
 *   supply it when a custom engine declares its own `optimizeUnary` methods.
 * @returns {any} JSON Logic
 */
export function compile (source, options = {}) {
  if (typeof source !== 'string') {
    throw new FormulaSyntaxError('A formula must be a string')
  }

  const names = options.functions === null
    ? null
    : options.functions
      ? toSet(options.functions)
      : DEFAULT_FUNCTION_NAMES

  const unary = options.unaryFunctions ? toSet(options.unaryFunctions) : DEFAULT_UNARY_NAMES

  try {
    return useFunctionSet(names, unary, () => parser.parse(source))
  } catch (error) {
    // An unknown function is reported by the grammar's own action, already as
    // the right kind of error; only a parse failure needs translating.
    if (error && error.name === 'ParseError') throw new FormulaSyntaxError(describe(source, error), locate(source, error))
    throw error
  }
}

/**
 * Where the parse stopped, in Peggy's shape — the position of the offending
 * token, or the end of the input when the formula simply ran out.
 *
 * The parser is built with `positions: 'offset'`, which skips scanning for
 * newlines during the parse; the line and column are worked out here instead,
 * and only for a formula that failed.
 */
function locate (source, error) {
  const offset = error.token ? error.token.start : source.length
  const before = source.slice(0, offset)
  const newline = before.lastIndexOf('\n')
  const start = {
    offset,
    line: before.split('\n').length,
    column: offset - newline
  }
  return { start, end: { ...start, offset: error.token ? error.token.end : offset } }
}

/** The parser's message, relocated to a column, plus a caret under it. */
function describe (source, error) {
  const { start } = locate(source, error)
  const what = error.message.replace(/ at offset \d+$/, '')
  const line = source.split('\n')[start.line - 1] ?? source
  const caret = ' '.repeat(Math.max(0, start.column - 1)) + '^'
  return `${what} at column ${start.column}\n  ${line}\n  ${caret}`
}

export { DEFAULT_FUNCTION_NAMES }
