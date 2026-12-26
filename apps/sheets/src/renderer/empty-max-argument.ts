/**
 * =MAX(A1,) is never below 0, and =MIN(A1,) never above.
 *
 * Excel reads the empty argument as 0. Many tax formulas end like that:
 * =ROUND(MAX((A1-5000)*{0.03,0.1,0.2}-{0,210,1410},),2). Univer leaves out
 * everything that is empty, so somebody who earns 4,000 paid -30.
 *
 * An empty cell doesn't count in Excel either: =MIN(5,B1) is 5. The function gets
 * the same value for an empty argument and for an empty cell that XLOOKUP has
 * found, so the 0 has to be put in before, where the engine still knows which one
 * it is.
 */
import {
  FUNCTION_NAMES_STATISTICAL,
  FunctionNodeFactory,
  NumberValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

const FUNCTIONS: string[] = [FUNCTION_NAMES_STATISTICAL.MAX, FUNCTION_NAMES_STATISTICAL.MIN]

/// NodeType.NULL of the engine, which doesn't export its list.
const EMPTY_ARGUMENT = 13

export function installEmptyMaxArgumentFix(runtime: UniverRuntime): { dispose(): void } {
  const factory = runtime.univer.__getInjector().get(FunctionNodeFactory)
  const create = factory.create.bind(factory)
  factory.create = (token) => {
    const node = create(token)
    if (!FUNCTIONS.includes(token)) return node
    const execute = node.execute.bind(node)
    node.execute = () => {
      for (const argument of node.getChildren()) {
        if ((argument.nodeType as number) === EMPTY_ARGUMENT) {
          argument.setValue(NumberValueObject.create(0))
        }
      }
      execute()
    }
    return node
  }
  return {
    dispose() {
      factory.create = create
    },
  }
}
