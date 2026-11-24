// Registration also tells existing worker pools to load their copy of the style presets.
let registration: Promise<void> | undefined

export function loadTableStyles(): Promise<void> {
  return (registration ??= import('xlcalc/table-styles').then(({ registerTableStyles }) => registerTableStyles()).catch((error: unknown) => {
    registration = undefined
    throw error
  }))
}
