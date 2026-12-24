/**
 * Timeline, pen route and art constants for the launch splash (splash.ts).
 * Times are in "design seconds" — the approved proof's clock
 * (界面打板/开屏动画/splash.html); SPEED compresses them for playback.
 */

/** design seconds per real second: the 3.3 s proof plays in 2.5 s */
export const SPEED = 1.32
/** the book settles and the last stroke lands here (design s) */
export const SETTLE = 3.3
/** the overlay starts fading out here (design s); the glow finishes under the fade */
export const LEAVE_AT = 3.48
/** the final glow ends here (design s) */
export const END = 3.7

export type Span = readonly [number, number]

export const TL = {
  base: [0.0, 0.45], // the stand rises
  glow: [0.22, 0.85], // light wells up from the stand's top
  appear: [0.5, 1.2], // a book-shaped glow firms into leather
  rise: [0.55, 2.05], // rises while opening
  open: [0.95, 1.7], // cover swings open
  pages: [1.25, 3.3], // pages keep turning, slower and slower
  write: [0.82, 3.3], // one continuous pen: Mifolio → dot the i's → underline
  ribbon: [3.0, 3.34], // ribbon drops
  bloom: [3.22, 3.7], // the two meet: a last flash of light
} as const satisfies Record<string, Span>

/** turning pages: [start, duration]; three while rising, the rest after, each slower */
export const SHEETS: ReadonlyArray<Span> = [
  [1.25, 0.4],
  [1.4, 0.42],
  [1.56, 0.46],
  [1.76, 0.52],
  [1.99, 0.6],
  [2.26, 0.7],
  [2.58, 0.72],
]

/** pen strokes in wordmark coordinates (before the skew): g = letter, w = mask nib width */
export const STROKES: ReadonlyArray<{ g: number; w: number; d: string }> = [
  {
    g: 0,
    w: 16,
    d: 'M -11.5 -44 C -15.5 -48.5 -15.8 -56 -9.5 -61.5 C -3.5 -66.5 5 -70 11 -69 C 12.4 -63 11.9 -50 11.2 -38 C 10.5 -26 9.2 -12 6.4 -1.2',
  },
  {
    g: 0,
    w: 16,
    d: 'M 18.5 -68 L 38 -1.5 L 42.5 -12 L 47.6 -25 L 54 -40 L 61 -55 C 64 -61 68 -68 73.3 -72.2 C 77 -75.2 81 -77.5 86 -77.6 C 88 -77.6 89.5 -77.3 90.2 -76.6',
  },
  {
    g: 0,
    w: 14.5,
    d: 'M 69.6 -66 C 69 -50 67.7 -35 67.7 -18 C 67.7 -8 68.5 -1.4 73 -1.2 C 77 -1 80.5 -2 84 -3.6',
  },
  {
    g: 1,
    w: 14,
    d: 'M 89.3 -43.6 C 88.6 -32 87.9 -20 88 -12 C 88.1 -4 89.5 -1.6 92.5 -1.8 C 96 -2 99.5 -3.4 102.9 -4.8',
  },
  {
    g: 2,
    w: 16,
    d: 'M 143 -93.2 C 139 -95.6 131 -95 125 -89.8 C 119 -84 114.5 -76 113.8 -66 C 112.9 -50 112.8 -35 112.2 -25 C 111.7 -10 111 5 109 14 C 107 24 104 31 98.5 34 C 93 37 85 36 79.3 33.4',
  },
  { g: 2, w: 12, d: 'M 99.3 -40.7 L 131.2 -41.2' },
  {
    g: 3,
    w: 16,
    d: 'M 155.8 -39.3 L 151.3 -42.3 L 145.8 -43.1 L 140.5 -41.6 L 136.4 -38.1 L 133.7 -34 L 131.9 -29.8 L 130.9 -25.8 L 130.3 -21.8 L 130.2 -17.7 L 130.9 -13.3 L 132.6 -8.7 L 135.7 -4.4 L 140.3 -1.4 L 145.8 -0.6 L 151.1 -2.1 L 155.1 -5.7 L 157.9 -9.8 L 159.6 -13.9 L 160.7 -17.8 L 161.3 -21.8 L 161.3 -26 L 160.7 -30.4 L 159 -35 L 155.8 -39.3 L 151.3 -42.3 L 147 -43',
  },
  {
    g: 4,
    w: 15,
    d: 'M 208 -94.5 C 205 -96.3 201.6 -95.7 197 -94 C 191 -91.2 186 -87 183.2 -80.4 C 180.5 -74 179.8 -66.5 179 -55 C 178 -40 177.4 -25 177.4 -15 C 177.4 -6 178 -2 181 -1.8 C 185 -1.6 189 -3 192.2 -4.7',
  },
  {
    g: 5,
    w: 14,
    d: 'M 202.07 -43.6 C 201.37 -32 200.67 -20 200.77 -12 C 200.87 -4 202.27 -1.6 205.27 -1.8 C 208.77 -2 212.27 -3.4 215.67 -4.8',
  },
  {
    g: 6,
    w: 16,
    d: 'M 245.4 -39.3 L 240.9 -42.3 L 235.4 -43.1 L 230.1 -41.6 L 226 -38.1 L 223.3 -34 L 221.5 -29.8 L 220.5 -25.8 L 219.9 -21.8 L 219.8 -17.7 L 220.5 -13.3 L 222.2 -8.7 L 225.3 -4.4 L 229.9 -1.4 L 235.4 -0.6 L 240.7 -2.1 L 244.7 -5.7 L 247.5 -9.8 L 249.2 -13.9 L 250.3 -17.8 L 250.9 -21.8 L 250.9 -26 L 250.3 -30.4 L 248.6 -35 L 245.4 -39.3 L 240.9 -42.3 L 236.6 -43',
  },
]

export const UNDER = { w: 10, d: 'M 92.2 32.4 C 135 36.7 198 15.6 264.6 8.0' }

/**
 * One pen's whole journey. ink = write a stroke; glide = slide to the next
 * stroke's start without ink; lift = off the paper to dot an i or underline;
 * dab = drop an i's dot. All of it shares one smoothed speed curve.
 */
export type PenStep =
  | { k: 'ink'; i: number }
  | { k: 'glide' | 'lift'; d: string }
  | { k: 'dab'; dot: 'd1' | 'd2'; x: number; y: number }
  | { k: 'under' }

export const PEN: ReadonlyArray<PenStep> = [
  { k: 'ink', i: 0 },
  {
    k: 'glide',
    d: 'M 6.4 -1.2 C 9.2 -12 10.5 -26 11.2 -38 C 11.9 -50 12.2 -60 13.5 -66 L 18.5 -68',
  },
  { k: 'ink', i: 1 },
  {
    k: 'glide',
    d: 'M 90.2 -76.6 C 89.5 -77.3 88 -77.6 86 -77.6 C 81 -77.5 77 -75.2 73.3 -72.2 C 71.5 -70.5 70 -68.5 69.6 -66',
  },
  { k: 'ink', i: 2 },
  { k: 'glide', d: 'M 84 -3.6 C 86.5 -12 88 -28 89.3 -43.6' },
  { k: 'ink', i: 3 },
  {
    k: 'glide',
    d: 'M 102.9 -4.8 C 106.5 -14 110.5 -30 112.5 -45 C 113.5 -60 114.5 -76 119 -85 C 124 -93 133 -97 143 -93.2',
  },
  { k: 'ink', i: 4 },
  { k: 'glide', d: 'M 79.3 33.4 C 84 22 92 -14 99.3 -40.7' },
  { k: 'ink', i: 5 },
  { k: 'glide', d: 'M 131.2 -41.2 C 140 -41.6 150 -42.2 155.8 -39.3' },
  { k: 'ink', i: 6 },
  {
    k: 'glide',
    d: 'M 147 -43 C 158 -45 170 -48 176 -56 C 180 -66 182 -80 189 -89 C 195 -95 203 -97 208 -94.5',
  },
  { k: 'ink', i: 7 },
  { k: 'glide', d: 'M 192.2 -4.7 C 196 -14 200 -30 202.07 -43.6' },
  { k: 'ink', i: 8 },
  { k: 'glide', d: 'M 215.67 -4.8 C 218 -14 219 -28 224 -37 C 229 -44 239 -45 245.4 -39.3' },
  { k: 'ink', i: 9 },
  { k: 'lift', d: 'M 236.6 -43 C 205 -78 125 -82 95.2 -57.5' },
  { k: 'dab', dot: 'd1', x: 94.59, y: -50.54 },
  { k: 'lift', d: 'M 95.2 -57.5 C 130 -76 180 -76 207.6 -57' },
  { k: 'dab', dot: 'd2', x: 207.26, y: -51.14 },
  { k: 'lift', d: 'M 207.6 -57 C 175 -22 115 18 92.2 32.4' },
  { k: 'under' },
]

/** Illustration colors: brand art, identical in both themes (like the wordmark's ochre). */
export const ART = {
  ochre: '#C2563D',
  leather: ['#4b372d', '#35271f', '#241a15'],
  coverEdge: '#1c1411',
  coverSheen: 'rgba(255, 236, 210, 0.16)',
  gold: '#c9a165',
  sheet: ['#efe8dc', '#fbf8f2', '#f7f2ea'],
  sheetEdge: '#d6cbb9',
  lightFill: '#ffe3a6',
  mote: ['#fff6dc', '#ffd98f', '#f2b25c'],
} as const
