import { describe, expect, it } from 'vitest'
import { exhaustive } from '../src/core/exhaustive'

describe('exhaustive', () => {
  it('returns a list naming every member, and a list missing one fails the type check', () => {
    expect(exhaustive<'a' | 'b'>()(['b', 'a'])).toEqual(['b', 'a'])
    // @ts-expect-error 'c' is not listed
    exhaustive<'a' | 'b' | 'c'>()(['a', 'b'])
    // @ts-expect-error 'd' is not a member
    exhaustive<'a'>()(['a', 'd'])
  })
})
