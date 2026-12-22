/**
 * Colours as the AI bridge's `recolor` ops read them, the same in every app:
 * a colour's everyday family ("make the green ones purple"), and the matcher
 * an op's `from` / `tolerance` fields make.
 *
 * Colours are 6-digit hex, with or without '#'.
 */

const HEX = /^#?([0-9a-f]{6})$/i

/** "#3a7d44" / "3A7D44" → "3A7D44"; anything else → null */
export function normHex(value: unknown): string | null {
  const m = typeof value === 'string' ? HEX.exec(value.trim()) : null
  return m ? m[1]!.toUpperCase() : null
}

function rgbOf(h: string): [number, number, number] {
  const n = parseInt(h, 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

export const COLOR_FAMILIES = [
  'red',
  'orange',
  'yellow',
  'green',
  'teal',
  'blue',
  'purple',
  'pink',
  'brown',
  'gray',
  'black',
  'white',
] as const

/** a colour's everyday name */
export function colorFamily(hex: string): string {
  const [r, g, b] = rgbOf(normHex(hex) ?? '000000').map((v) => v / 255) as [number, number, number]
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  const d = max - min
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1))
  if (l < 0.1) return 'black'
  if (l > 0.94) return 'white'
  if (s < 0.15) return 'gray'
  const sector = max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  const hue = (sector * 60 + 360) % 360
  if (hue >= 15 && hue < 45 && l < 0.4) return 'brown'
  if (hue < 15 || hue >= 345) return 'red'
  if (hue < 45) return 'orange'
  if (hue < 70) return 'yellow'
  if (hue < 165) return 'green'
  if (hue < 195) return 'teal'
  if (hue < 255) return 'blue'
  if (hue < 290) return 'purple'
  return 'pink'
}

export interface ColorMatcher {
  test(hex: string): boolean
  /** what it matches, for plans and errors */
  describe: string
}

/**
 * The matcher of an op's `from` (a colour, a list of them, or a family) and
 * `tolerance` (0–100, how far from those colours still counts); an error
 * message naming `opName` when the fields are wrong.
 */
export function colorMatcher(
  from: unknown,
  tolerance: unknown = 0,
  opName = 'recolor',
): ColorMatcher | string {
  if (
    typeof tolerance !== 'number' ||
    !Number.isFinite(tolerance) ||
    tolerance < 0 ||
    tolerance > 100
  )
    return `${opName}: "tolerance" must be a number from 0 to 100.`
  if (
    typeof from === 'string' &&
    (COLOR_FAMILIES as readonly string[]).includes(from.toLowerCase())
  ) {
    const family = from.toLowerCase()
    return { test: (c) => colorFamily(c) === family, describe: `every ${family}` }
  }
  const list = typeof from === 'string' ? [from] : Array.isArray(from) ? from : null
  const colors = list?.map(normHex)
  if (!colors || colors.length === 0 || colors.some((c) => !c))
    return `${opName}: "from" must be a colour like "#3A7D44", a list of them, or a colour family (${COLOR_FAMILIES.join(', ')}).`
  // tolerance 100 reaches the far corner of the RGB cube
  const reach = (tolerance / 100) * Math.sqrt(3 * 255 * 255)
  const rgbs = (colors as string[]).map(rgbOf)
  return {
    test: (c) => {
      const hex = normHex(c)
      if (!hex) return false
      const [r, g, b] = rgbOf(hex)
      return rgbs.some(([R, G, B]) => Math.hypot(r - R, g - G, b - B) <= reach)
    },
    describe: (colors as string[]).map((c) => `#${c}`).join(', '),
  }
}

/**
 * "Colours in use": each colour with its family and where it is, most used
 * first, at most `max` lines; empty when there are none.
 */
export function paletteLines(uses: Iterable<{ hex: string; place: string }>, max = 40): string {
  const by = new Map<string, Map<string, number>>()
  let total = 0
  for (const { hex, place } of uses) {
    const h = normHex(hex)
    if (!h) continue
    const places = by.get(h) ?? new Map<string, number>()
    places.set(place, (places.get(place) ?? 0) + 1)
    by.set(h, places)
    total++
  }
  if (total === 0) return ''
  const rows = [...by]
    .map(([hex, places]) => ({ hex, places, n: [...places.values()].reduce((a, b) => a + b, 0) }))
    .sort((a, b) => b.n - a.n)
  const lines = rows
    .slice(0, max)
    .map(
      (r) =>
        `#${r.hex} (${colorFamily(r.hex)}): ${[...r.places].map(([p, n]) => `${n} ${p}`).join(', ')}`,
    )
  if (rows.length > max) lines.push(`… and ${rows.length - max} more`)
  return `Colours in use (recolor takes a colour, a list or a family):\n${lines.join('\n')}`
}
