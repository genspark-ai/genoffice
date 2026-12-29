/**
 * A formula that fails is #VALUE!, and the others are still calculated.
 *
 * Univer calculates all formulas in one go. If one of them throws an error, the
 * whole calculation ends there and none of its results get into the cells. Nothing
 * shows that. From then on, no edit changes a formula in the workbook.
 *
 * Examples are =BASE(5,2,1E+15), or a LET inside of another one that uses the same
 * name: =LET(x,8,LET(x,2,x+x)*x).
 */
import {
  AstTreeBuilder,
  ErrorType,
  ErrorValueObject,
  Interpreter,
  LexerTreeBuilder,
  type LexerNode,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

export function installFailedFormulaFix(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const interpreter = injector.get(Interpreter)
  const builder = injector.get(AstTreeBuilder)
  const lexer = injector.get(LexerTreeBuilder)
  const { execute, executeAsync } = interpreter
  const { parse } = builder

  const failed = (error: unknown): ErrorValueObject => {
    console.error('[formula] A formula failed:', error)
    return ErrorValueObject.create(ErrorType.VALUE)
  }
  interpreter.execute = (node) => {
    try {
      return execute.call(interpreter, node)
    } catch (error) {
      return failed(error)
    }
  }
  interpreter.executeAsync = async (node) => {
    try {
      return await executeAsync.call(interpreter, node)
    } catch (error) {
      return failed(error)
    }
  }
  builder.parse = (formula) => {
    try {
      return parse.call(builder, formula)
    } catch (error) {
      const value = failed(error).getValue()
      return parse.call(builder, lexer.treeBuilder(`=${value}`) as LexerNode)
    }
  }

  return {
    dispose() {
      interpreter.execute = execute
      interpreter.executeAsync = executeAsync
      builder.parse = parse
    },
  }
}
