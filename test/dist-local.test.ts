// The built `./local` entry point: its own file next to the main one, which takes nothing from it; xlcalc stays the host's.
import { mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { build } from 'vite'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'

const root = resolve(import.meta.dirname, '..')
let out = ''

beforeAll(async () => {
  out = mkdtempSync(join(tmpdir(), 'xs-dist-local-'))
  const env = process.env.NODE_ENV
  process.env.NODE_ENV = 'production'
  try {
    // as `npm run build` produces them: the main entry point first, then the local one next to it
    await build({ configFile: resolve(root, 'vite.config.ts'), root, mode: 'production', logLevel: 'silent', build: { outDir: out, emptyOutDir: true } })
    await build({ configFile: resolve(root, 'vite.local.config.ts'), root, mode: 'production', logLevel: 'silent', build: { outDir: out } })
  } finally {
    process.env.NODE_ENV = env
  }
}, 60_000)
afterAll(() => rmSync(out, { recursive: true, force: true }))

const importsOf = (js: string) => [...js.matchAll(/(?:^|[;\n])\s*import\s*(?:[^'";]*?from\s*)?["']([^"']+)["']|import\(\s*["']([^"']+)["']\s*\)/g)].map((m) => m[1] ?? m[2])

describe('dist/local.js', () => {
  it('is one file next to index.js and its ru-RU, shared and xlcalc/entry chunks, which import no xlcalc', () => {
    const files = readdirSync(out).filter((f) => f.endsWith('.js'))
    const ru = files.find((f) => /^ru-RU-[\w-]+\.js$/.test(f))
    const shared = files.find((f) => /^imported-[\w-]+\.js$/.test(f))
    const entry = files.find((f) => /^typed-entry-[\w-]+\.js$/.test(f))
    expect(files.sort()).toEqual(['index.js', 'local.js', ru, shared, entry].sort())
    const index = readFileSync(join(out, 'index.js'), 'utf8')
    expect(new Set(importsOf(index))).toEqual(new Set(['vue', `./${shared}`, `./${ru}`, `./${entry}`]))
  })
  it('keeps optional xlcalc functions in dynamic imports of the local entry', () => {
    const local = readFileSync(join(out, 'local.js'), 'utf8')
    const lazy = [
      'xlcalc/worker', 'xlcalc/xlsx', 'xlcalc/xlsx/keep', 'xlcalc/xlsb', 'xlcalc/xlsb/print', 'xlcalc/xls', 'xlcalc/xls/print', 'xlcalc/xlsx/print', 'xlcalc/xlsx/print/keep',
      'xlcalc/xlsx/charts', 'xlcalc/csv', 'xlcalc/locales/ru-RU', 'xlcalc/function-text', 'xlcalc/function-text/ru-RU',
      'xlcalc/regex', 'xlcalc/pivot', 'xlcalc/table-styles',
    ]
    expect(new Set(importsOf(local))).toEqual(new Set(['xlcalc', 'xlcalc/a1', 'xlcalc/text', ...lazy]))
    for (const id of lazy) {
      expect(local).toMatch(new RegExp(`import\\(\\s*["']${id}["']\\s*\\)`))
      expect(local).not.toMatch(new RegExp(`from\\s*["']${id}["']`))
    }
  })
})
