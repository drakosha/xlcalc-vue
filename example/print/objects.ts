import type { SheetInput } from 'xlcalc'
import {
  projectPrintDrawings, type PictureDrawing, type PrintRect, type PrintWorkbookPage, type PrintWorkbookSheet, type XlsxDrawings,
} from 'xlcalc/xlsx/print'
import { points, rectStyle } from './cells'

export type PageObject =
  | { kind: 'picture'; clip: PrintRect; style: Record<string, string>; imageStyle: Record<string, string>; url: string; alt: string }
  | { kind: 'note'; clip: PrintRect; style: Record<string, string>; text: string }

export interface PrintImages {
  load(drawing: PictureDrawing): Promise<string | undefined>
  close(): void
}

export function printImages(drawings: XlsxDrawings): PrintImages {
  const assets = new Map<string, Promise<string | undefined>>()
  const urls = new Set<string>()
  let disposed = false
  async function load(drawing: PictureDrawing): Promise<string | undefined> {
    const bytes = await drawings.readImage(drawing.part)
    if (!bytes || disposed) return
    const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: drawing.contentType }))
    urls.add(url)
    const image = new Image()
    image.src = url
    try {
      await image.decode()
      if (!disposed) return url
    } catch {
      urls.delete(url)
      URL.revokeObjectURL(url)
    }
  }
  return {
    load(drawing) {
      let asset = assets.get(drawing.part)
      if (!asset) {
        asset = load(drawing).catch(() => undefined)
        assets.set(drawing.part, asset)
      }
      return asset
    },
    close() {
      disposed = true
      for (const url of urls) URL.revokeObjectURL(url)
      urls.clear()
      assets.clear()
    },
  }
}

function pictureStyle(drawing: PictureDrawing): Record<string, string> {
  const { left = 0, top = 0, right = 0, bottom = 0 } = drawing.crop ?? {}
  const width = 1 - left - right
  const height = 1 - top - bottom
  if (width <= 0 || height <= 0) return {}
  return {
    left: `${-100 * left / width}%`,
    top: `${-100 * top / height}%`,
    width: `${100 / width}%`,
    height: `${100 / height}%`,
  }
}

export async function paintObjects(
  page: PrintWorkbookPage, job: PrintWorkbookSheet, sheet: SheetInput, drawings: XlsxDrawings, images: PrintImages,
): Promise<{ objects: PageObject[]; skipped: boolean }> {
  let skipped = false
  const objects: PageObject[] = []
  const setup = job.settings.setup
  if (setup?.draft) return { objects, skipped }
  for (const { drawing, bounds, regions } of projectPrintDrawings(drawings.drawings, page, job.geometry, { setup })) {
    if (drawing.kind === 'chart') {
      skipped = true
      continue
    }
    if (drawing.kind === 'note') {
      const note = sheet.cells[drawing.cell]?.note
      if (!note?.shown) continue
      for (const { target } of regions) {
        objects.push({
          kind: 'note', clip: target, text: note.text,
          style: { backgroundColor: drawing.fill ?? '#FFFFE1', borderColor: drawing.stroke ?? '#333333', fontSize: points(9 * page.scale) },
        })
      }
      continue
    }
    const url = await images.load(drawing)
    if (!url) {
      skipped = true
      continue
    }
    for (const { source, target } of regions) {
      const box = {
        x: (bounds.x - source.x) * page.scale,
        y: (bounds.y - source.y) * page.scale,
        width: bounds.width * page.scale,
        height: bounds.height * page.scale,
      }
      const transform = `rotate(${drawing.rotation ?? 0}deg) scale(${drawing.flipX ? -1 : 1}, ${drawing.flipY ? -1 : 1})`
      objects.push({
        kind: 'picture', clip: target, url, alt: drawing.alt ?? '',
        style: { ...rectStyle(box), transform }, imageStyle: pictureStyle(drawing),
      })
    }
  }
  return { objects, skipped }
}
