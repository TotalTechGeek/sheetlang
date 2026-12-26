import test from 'node:test'
import assert from 'node:assert/strict'
import { build, createEngine, evaluate } from '../src/index.js'

const chain = '=' + Array(400).fill('x').join('+')

test('a long formula is not refused for its nesting', () => {
  assert.equal(evaluate(chain, { x: 1 }), 400)
  assert.equal(build(chain)({ x: 1 }), 400)
})

test('a limit on nesting can be set', () => {
  const engine = createEngine({ maxRuleDepth: 100 })
  assert.throws(() => evaluate(chain, { x: 1 }, { engine }), { type: 'Exceeded Allowed Rule Depth' })
})
