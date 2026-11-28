// A two-paper-size print job, checked from file open to Chromium's PDF output.
import assert from 'node:assert/strict'
import { mkdir, readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import { chromium } from 'playwright'
import { build, preview } from 'vite'
import type { BookInput } from 'xlcalc'
import { readXlsx, writeXlsx } from 'xlcalc/xlsx'
import type { SheetPrint } from 'xlcalc/xlsx/print'
import { unzipText, zipText } from '../test/zip.ts'

const config = resolve('vite.example.config.ts')
const fixture: BookInput = {
  activeSheet: 'Report',
  sheets: [
    {
      name: 'Report',
      cells: { A1: { value: 'Repeated heading' }, A2: { value: 'First page' }, A3: { value: 'Hidden row' }, A4: { value: 'Second page' }, A5: { value: 'Outside print area' }, B2: { value: 'Hidden column' } },
      columns: { A: { width: 25 }, B: { hidden: true } },
      rows: { '3': { hidden: true } },
      merges: ['A1:B1'],
    },
    { name: 'Summary', columns: { A: { width: 25 } }, cells: { A1: { value: 'Landscape summary', note: { text: 'A note for the printed report' } } } },
    { name: 'Hidden', hidden: true, cells: { A1: { value: 'Hidden sheet' } } },
  ],
}
const settings: SheetPrint[] = [
  { sheet: 'Report', areas: ['A1:B4'], repeatRows: { first: 1, last: 1 }, rowBreaks: [{ before: 4, manual: true }], setup: { paperSize: 1 }, headerFooter: { oddFooter: '&CPage &P of &N' } },
  { sheet: 'Summary', setup: { paperSize: 1, orientation: 'landscape', cellComments: 'atEnd' } },
]
const sheets = fixture.sheets.map((sheet) => {
  const entry = settings.find((candidate) => candidate.sheet === sheet.name)
  if (!entry) return sheet
  const { sheet: _, ...print } = entry
  return { ...sheet, print }
})
const written = await writeXlsx({ book: { ...fixture, sheets } })
// Attach a synthetic picture to the final visible column of the first page.
const parts = unzipText(written.data)
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const rels = 'http://schemas.openxmlformats.org/package/2006/relationships'
parts['[Content_Types].xml'] = parts['[Content_Types].xml']!.replace('</Types>',
  '<Default Extension="svg" ContentType="image/svg+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
parts['xl/worksheets/sheet1.xml'] = parts['xl/worksheets/sheet1.xml']!.replace('</worksheet>', `<drawing xmlns:r="${rel}" r:id="rId1"/></worksheet>`)
parts['xl/worksheets/_rels/sheet1.xml.rels'] = `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${rel}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`
parts['xl/drawings/_rels/drawing1.xml.rels'] = `<Relationships xmlns="${rels}"><Relationship Id="rId1" Type="${rel}/image" Target="../media/print.svg"/></Relationships>`
parts['xl/drawings/drawing1.xml'] = `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${rel}">
  <xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>1473200</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>12700</xdr:rowOff></xdr:from>
  <xdr:ext cx="152400" cy="152400"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="1" name="Print picture" descr="Red square"/></xdr:nvPicPr>
  <xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>`
parts['xl/media/print.svg'] = '<svg xmlns="http://www.w3.org/2000/svg" width="16" height="16"><rect width="16" height="16" fill="#d02030"/></svg>'
const data = Buffer.from(zipText(parts))
await build({ configFile: config, logLevel: 'error' })
const server = await preview({ configFile: config, preview: { host: '127.0.0.1', port: 0 }, logLevel: 'error' })
const browser = await chromium.launch()
try {
  const page = await browser.newPage({ viewport: { width: 1920, height: 1200 } })
  const errors: string[] = []
  page.on('pageerror', (error) => errors.push(error.message))
  await page.goto(new URL('spa.html?lang=en', server.resolvedUrls!.local[0]).href)
  await page.locator('[data-spa-file]').setInputFiles({ name: 'Print.xlsx', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', buffer: data })
  await page.getByText('Second page', { exact: true }).waitFor()
  await page.locator('[data-spa="print"]').click({ timeout: 3000 })
  const pages = page.locator('[data-print-page]')
  await page.getByRole('button', { name: 'Print', exact: true }).last().waitFor()
  await page.waitForFunction(() => document.querySelectorAll('[data-print-page]').length === 2)
  assert.match(await pages.nth(0).innerText(), /Repeated heading[\s\S]*First page/)
  assert.match(await pages.nth(1).innerText(), /Repeated heading[\s\S]*Second page/)
  assert.match(await pages.nth(1).innerText(), /Page 2 of 2/)
  const picture = pages.nth(0).getByRole('img', { name: 'Red square' })
  assert.equal(await picture.evaluate((el) => (el as HTMLImageElement).naturalWidth), 16)
  assert.doesNotMatch((await pages.allTextContents()).join(' '), /Outside print area|Hidden row|Hidden column|Landscape summary/)
  await page.locator('[data-print-scope]').selectOption('workbook')
  await page.waitForFunction(() => document.querySelectorAll('[data-print-page]').length === 4)
  assert.match(await pages.nth(2).innerText(), /Landscape summary/)
  assert.match(await pages.nth(3).innerText(), /A note for the printed report/)
  assert.doesNotMatch((await pages.allTextContents()).join(' '), /Hidden sheet/)
  assert.match(await pages.nth(0).innerText(), /Page 1 of 4/)
  await page.evaluate(() => {
    const doc = document.documentElement
    window.print = () => { doc.dataset.printCalled = 'yes' }
  })
  await page.locator('[data-print-submit]').click()
  assert.equal(await page.locator('html').getAttribute('data-print-called'), 'yes')
  await mkdir('test-results', { recursive: true })
  const pdf = await page.pdf({ path: 'test-results/workbook-print.pdf', preferCSSPageSize: true, printBackground: true })
  const pdfSource = pdf.toString('latin1')
  assert.equal([...pdfSource.matchAll(/\/Type \/Page\b/g)].length, 4)
  const sizes = [...pdfSource.matchAll(/\/MediaBox \[([^\]]+)\]/g)].map((match) => match[1])
  assert.deepEqual(sizes, ['0 0 612 792', '0 0 612 792', '0 0 792 612', '0 0 792 612'])
  assert.equal(await page.locator('dialog').evaluate((dialog) => dialog.matches(':modal')), true)
  await page.keyboard.press('Escape')
  await pages.first().waitFor({ state: 'detached' })
  const [download] = await Promise.all([page.waitForEvent('download'), page.locator('[data-spa="save"]').click()])
  const reopened = await readXlsx(new Uint8Array(await readFile(await download.path())))
  assert.deepEqual(reopened.book.sheets.flatMap((sheet) => sheet.print ? [{ sheet: sheet.name, ...sheet.print }] : []), settings)
  assert.deepEqual(errors, [])

  const phone = await browser.newPage({ viewport: { width: 390, height: 844 }, hasTouch: true })
  await phone.goto(new URL('spa.html?lang=ru', server.resolvedUrls!.local[0]).href)
  await phone.locator('[data-spa="print"]:enabled').waitFor()
  await phone.keyboard.press('Control+p')
  await phone.getByText('Нет данных для печати.').waitFor()
  assert.equal(await phone.locator('[data-print-submit]').isDisabled(), true)
  await phone.getByRole('button', { name: 'Закрыть' }).click()
  await phone.locator('.spa-print').waitFor({ state: 'detached' })
  await phone.close()
  console.log('Print preview and PDF: repeated titles, print areas, hidden lines and sheets, page numbers, mixed orientation, images, end notes and Save As')
} finally {
  await browser.close()
  server.httpServer.close()
}
