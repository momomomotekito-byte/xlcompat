/**
 * 論理関数。
 */

import { flatten, isRange, firstOf, compare, type ArgValue, type FunctionImpl } from '../evaluator.ts';
import { ERR, isError, toBool, XlError } from '../value.ts';
import type { ExcelValue } from '../value.ts';

function boolArgs(args: ArgValue[]): boolean[] | XlError {
  const out: boolean[] = [];
  for (const arg of args) {
    const cells = isRange(arg) ? flatten(arg) : [arg as ExcelValue];
    for (const cell of cells) {
      if (cell === null) continue;
      if (cell instanceof XlError) return cell;
      const b = toBool(cell);
      // Excel の AND/OR は変換できないテキスト引数を無視する
      if (isError(b)) continue;
      out.push(b);
    }
  }
  return out;
}

export const IF: FunctionImpl = (args) => {
  const cond = toBool(firstOf(args[0] ?? null));
  if (isError(cond)) return cond;
  if (cond) return args.length > 1 ? firstOf(args[1]!) : true;
  return args.length > 2 ? firstOf(args[2]!) : false;
};

export const AND: FunctionImpl = (args) => {
  const bools = boolArgs(args);
  if (isError(bools)) return bools;
  if (bools.length === 0) return ERR.VALUE();
  return bools.every(Boolean);
};

export const OR: FunctionImpl = (args) => {
  const bools = boolArgs(args);
  if (isError(bools)) return bools;
  if (bools.length === 0) return ERR.VALUE();
  return bools.some(Boolean);
};

export const XOR: FunctionImpl = (args) => {
  const bools = boolArgs(args);
  if (isError(bools)) return bools;
  return bools.reduce((a, b) => a !== b, false);
};

export const NOT: FunctionImpl = (args) => {
  const b = toBool(firstOf(args[0] ?? null));
  return isError(b) ? b : !b;
};

export const IFERROR: FunctionImpl = (args) => {
  const v = firstOf(args[0] ?? null);
  if (v instanceof XlError) return firstOf(args[1] ?? null);
  return v;
};

export const IFNA: FunctionImpl = (args) => {
  const v = firstOf(args[0] ?? null);
  if (v instanceof XlError && v.code === '#N/A') return firstOf(args[1] ?? null);
  return v;
};

export const TRUE_FN: FunctionImpl = () => true;
export const FALSE_FN: FunctionImpl = () => false;

export const IFS: FunctionImpl = (args) => {
  if (args.length < 2 || args.length % 2 !== 0) return ERR.VALUE();
  for (let i = 0; i + 1 < args.length; i += 2) {
    const cond = toBool(firstOf(args[i]!));
    if (isError(cond)) return cond;
    if (cond) return firstOf(args[i + 1]!);
  }
  return ERR.NA();
};

export const SWITCH: FunctionImpl = (args) => {
  if (args.length < 3) return ERR.VALUE();
  const target = firstOf(args[0]!);
  if (target instanceof XlError) return target;
  let i = 1;
  for (; i + 1 < args.length; i += 2) {
    const candidate = firstOf(args[i]!);
    if (candidate instanceof XlError) return candidate;
    const cmp = compare(target, candidate);
    if (cmp === 0) return firstOf(args[i + 1]!);
  }
  // 奇数個の残りは既定値
  if (i < args.length) return firstOf(args[i]!);
  return ERR.NA();
};

export const LOGIC_FUNCTIONS: Record<string, FunctionImpl> = {
  IF, AND, OR, XOR, NOT, IFERROR, IFNA, TRUE: TRUE_FN, FALSE: FALSE_FN, IFS, SWITCH,
};
