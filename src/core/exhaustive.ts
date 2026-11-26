// A list that names every member of a union, checked by the compiler: a member the union gains fails the type check until it is listed.

/** Every member of `T` once listed: `exhaustive<Kind>()(['a', 'b'])` is the list itself, a type error naming the members it leaves out. */
export const exhaustive =
  <T extends string>() =>
  <const L extends readonly T[]>(list: L & ([Exclude<T, L[number]>] extends [never] ? unknown : { missing: Exclude<T, L[number]> })): readonly T[] =>
    list
