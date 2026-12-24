/**
 * Launch splash: a stand rises, light wells up, a closed book rises out of it
 * and opens while one continuous pen writes the Mifolio wordmark; the book
 * settles as the last stroke lands and the overlay fades onto the app.
 *
 * Plain DOM + SVG driven by requestAnimationFrame (no animation library): every
 * frame is a pure function of the elapsed time. The book, stand and ribbon are
 * layers cut from the app icon, so the final frame is the icon; the glyphs are
 * the wordmark's own paths, revealed through pen-stroke masks that are dropped
 * once a letter is done, so the final wordmark is the brand SVG unchanged.
 *
 * Played only when main/splash-gate.ts says so (a real, visible launch).
 */
import './splash.css'
import logoSvg from '../assets/mifolio-logo.svg?raw'
import baseUrl from './base.webp'
import bookUrl from './book.webp'
import ribbonUrl from './ribbon.webp'
import { ART, END, LEAVE_AT, PEN, SHEETS, SPEED, STROKES, TL, UNDER } from './splash-data'
import type { PenStep, Span } from './splash-data'

const NS = 'http://www.w3.org/2000/svg'
const P = 'mfs-' // id prefix: the overlay shares the document with the app

const clamp = (x: number, a = 0, b = 1): number => Math.min(b, Math.max(a, x))
const seg = (t: number, [a, b]: Span): number => clamp((t - a) / (b - a))
const lerp = (a: number, b: number, x: number): number => a + (b - a) * x
const eOut3 = (x: number): number => 1 - Math.pow(1 - x, 3)
const eInOut3 = (x: number): number => (x < 0.5 ? 4 * x * x * x : 1 - Math.pow(-2 * x + 2, 3) / 2)
const eInOutS = (x: number): number => -(Math.cos(Math.PI * x) - 1) / 2
const bump = (x: number): number => Math.sin(Math.PI * clamp(x))

const COVER_D =
  'M512 236 L800 221 Q826 220 829 240 L840 300 L853 400 L866 482 Q871 524 850 525 L800 523 C760 521 700 518 660 524 C615 530 575 545 548 565 C532 578 520 588 512 594 Z'
const SHEET_D =
  'M513 242 C540 228 590 208 640 200 C670 197 700 205 785 214 L790 300 L795 420 L797 515 C760 517 700 516 660 520 C610 528 565 548 530 578 L513 596 Z'
const NIB_D =
  'M 97.19 -63.34 C 99.99 -58.54 100.19 -54.34 94.59 -50.54 C 90.59 -54.14 91.39 -58.74 97.19 -63.34 Z'

function stops(id: string, list: Array<[number, string, number?]>, tag = 'radialGradient'): string {
  const body = list
    .map(([o, c, a]) => `<stop offset="${o}" style="stop-color:${c};stop-opacity:${a ?? 1}"/>`)
    .join('')
  const attrs =
    tag === 'radialGradient' ? 'cx="50%" cy="50%" r="50%"' : 'x1="0" y1="0" x2="1" y2="1"'
  return `<${tag} id="${P}${id}" ${attrs}>${body}</${tag}>`
}

function iconMarkup(): string {
  const core = 'var(--splash-glow-core)'
  const mid = 'var(--splash-glow-mid)'
  const halo = 'var(--splash-halo)'
  const [l0, l1, l2] = ART.leather
  const [s0, s1, s2] = ART.sheet
  const [m0, m1, m2] = ART.mote
  return `
  <svg class="mf-splash-icon" viewBox="128 150 768 742" aria-hidden="true">
    <defs>
      ${stops('gGlow', [
        [0, core],
        [0.45, mid],
        [1, mid, 0],
      ])}
      ${stops('gBeam', [
        [0, core, 0.9],
        [0.5, mid, 0.55],
        [1, mid, 0],
      ])}
      ${stops('gHalo', [
        [0, halo],
        [0.6, halo, 0.45],
        [1, halo, 0],
      ])}
      ${stops('gMote', [
        [0, m0],
        [0.4, m1, 0.9],
        [1, m2, 0],
      ])}
      ${stops(
        'gLeather',
        [
          [0, l0],
          [0.55, l1],
          [1, l2],
        ],
        'linearGradient',
      )}
      <linearGradient id="${P}gSheet" x1="0" y1="0" x2="1" y2="0">
        <stop offset="0" style="stop-color:${s0}"/><stop offset=".16" style="stop-color:${s1}"/><stop offset="1" style="stop-color:${s2}"/>
      </linearGradient>
      <clipPath id="${P}cpLeft"><rect x="0" y="0" width="512" height="1024"/></clipPath>
      <clipPath id="${P}cpRight">
        <polygon data-r="cpA" points="512,0 512,0 512,0"/>
        <rect data-r="cpB" x="512" y="0" width="512" height="1024"/>
      </clipPath>
      <clipPath id="${P}cpRib"><rect data-r="rib" x="530" y="560" width="80" height="0"/></clipPath>
    </defs>
    <g data-r="halo" opacity="0"><ellipse cx="512" cy="430" rx="360" ry="300" fill="url(#${P}gHalo)"/></g>
    <g data-r="base" opacity="0"><image href="${baseUrl}" x="140" y="617" width="744" height="285"/></g>
    <g data-r="glow" opacity="0">
      <ellipse cx="512" cy="688" rx="250" ry="62" fill="url(#${P}gGlow)"/>
      <ellipse data-r="beam" cx="512" cy="520" rx="150" ry="230" fill="url(#${P}gBeam)"/>
    </g>
    <g data-r="motes"></g>
    <g data-r="book" opacity="0">
      <g clip-path="url(#${P}cpRight)"><image href="${bookUrl}" x="141" y="179" width="741" height="437"/></g>
      <g data-r="left" opacity="0"><g clip-path="url(#${P}cpLeft)"><image href="${bookUrl}" x="141" y="179" width="741" height="437"/></g></g>
      <g data-r="sheets"></g>
      <g data-r="cover">
        <path d="${COVER_D}" fill="url(#${P}gLeather)" stroke="${ART.coverEdge}" stroke-width="3" stroke-linejoin="round"/>
        <path d="M512 236 L800 221 Q826 220 829 240 L840 300" fill="none" stroke="${ART.coverSheen}" stroke-width="3"/>
        <path d="M548 262 L790 250 L812 470 C760 468 690 470 640 482 C605 490 575 505 556 520 Z" fill="none" stroke="${ART.gold}" stroke-width="3" opacity=".75" stroke-linejoin="round"/>
        <path d="M562 274 L778 263 L798 458 C750 457 688 459 642 470 C610 478 584 491 568 503 Z" fill="none" stroke="${ART.gold}" stroke-width="1.5" opacity=".5" stroke-linejoin="round"/>
        <path transform="translate(676 368) scale(4.2) translate(-95.2 -56.9)" d="${NIB_D}" fill="${ART.gold}" opacity=".9"/>
        <path data-r="coverLight" d="${COVER_D}" fill="${ART.lightFill}"/>
      </g>
      <path data-r="bandLight" d="M512 594 C540 572 600 540 660 524 C720 517 800 521 866 524 L880 562 C860 586 800 580 750 572 C700 565 640 572 600 582 C570 595 545 608 520 613 Z" fill="${ART.lightFill}"/>
    </g>
    <g data-r="front" opacity="0"><ellipse cx="512" cy="560" rx="170" ry="190" fill="url(#${P}gBeam)"/></g>
    <g clip-path="url(#${P}cpRib)"><image href="${ribbonUrl}" x="539" y="568" width="64" height="135"/></g>
  </svg>`
}

function wordmarkMarkup(): string {
  const paths = [...logoSvg.matchAll(/<path d="([^"]+)"/g)].map((m) => m[1]!)
  if (paths.length !== 10) throw new Error('splash: unexpected wordmark structure')
  const box = 'maskUnits="userSpaceOnUse" x="-40" y="-120" width="340" height="190"'
  const nib = (id: string, d: string, w: number) =>
    `<path data-r="${id}" d="${d}" stroke="#fff" stroke-width="${w}" fill="none" stroke-linecap="round" stroke-linejoin="round"/>`
  const masks: string[] = []
  for (let g = 0; g < 7; g++) {
    const inner = STROKES.map((s, i) => (s.g === g ? nib(`mk${i}`, s.d, s.w) : '')).join('')
    masks.push(`<mask id="${P}mk${g}" ${box}><g filter="url(#${P}feather)">${inner}</g></mask>`)
  }
  masks.push(
    `<mask id="${P}mkU" ${box}><g filter="url(#${P}feather)">${nib('mkU', UNDER.d, UNDER.w)}</g></mask>`,
  )
  const glyphs = paths
    .slice(0, 7)
    .map((d, i) => `<path data-r="glyph${i}" mask="url(#${P}mk${i})" d="${d}"/>`)
    .join('')
  return `
  <svg class="mf-splash-wm" viewBox="-22.7 -105.0 295.4 150.1" fill="none" aria-label="Mifolio">
    <defs>
      <filter id="${P}feather" filterUnits="userSpaceOnUse" x="-40" y="-120" width="340" height="190"><feGaussianBlur stdDeviation="0.9"/></filter>
      ${masks.join('')}
    </defs>
    <g transform="skewX(-7)">
      <g data-r="guides" fill="none" stroke="none" visibility="hidden"></g>
      <g fill="currentColor" stroke="currentColor" stroke-width="2.25" stroke-linejoin="round" stroke-linecap="round">${glyphs}</g>
      <path data-r="d1" d="${paths[7]}" fill="${ART.ochre}" opacity="0"/>
      <path data-r="d2" d="${paths[8]}" fill="currentColor" opacity="0"/>
      <path data-r="underP" mask="url(#${P}mkU)" d="${paths[9]}" fill="${ART.ochre}" opacity="0.90"/>
    </g>
  </svg>`
}

interface PenSeg {
  step: PenStep
  el: SVGPathElement | null
  len: number
  glyph: number
  n: number
  ds: number
  v: number[]
  rawStart: number
  tt: number[]
  ss: number[]
  t0: number
  t1: number
}

/** pen route → timetable: slow on turns, starts and ends; fast on long arcs; one smooth speed curve */
function schedule(segs: PenSeg[]): void {
  const STEP = 0.35
  const DAB = 0.12
  for (const sg of segs) {
    if (sg.step.k === 'dab' || !sg.el) continue
    const n = Math.max(4, Math.ceil(sg.len / STEP))
    const pts: DOMPoint[] = []
    for (let j = 0; j <= n; j++) pts.push(sg.el.getPointAtLength((sg.len * j) / n))
    const ang: number[] = []
    for (let j = 0; j < n; j++)
      ang.push(Math.atan2(pts[j + 1]!.y - pts[j]!.y, pts[j + 1]!.x - pts[j]!.x))
    sg.n = n
    sg.ds = sg.len / n
    sg.v = []
    for (let j = 0; j < n; j++) {
      const w = 8
      const a0 = ang[Math.max(0, j - w)]!
      const a1 = ang[Math.min(n - 1, j + w)]!
      let da = Math.abs(a1 - a0)
      if (da > Math.PI) da = 2 * Math.PI - da
      const kap = da / (sg.ds * 2 * w)
      const sm = (sg.len * (j + 0.5)) / n
      let v = 0.45 + 0.55 / (1 + 10 * kap)
      if (sg.step.k === 'ink') v *= 0.62 + 0.38 * Math.min(1, (sm + 2) / 9, (sg.len - sm + 2) / 9)
      if (sg.step.k === 'glide') v *= 4
      if (sg.step.k === 'lift') v *= 7
      if (sg.step.k === 'under') v = 1.7 * (0.6 + 0.4 * Math.sin((Math.PI * sm) / sg.len))
      sg.v.push(v)
    }
  }
  // gaussian-smooth the whole route's speed: no jumps where segments meet
  const flat: Array<[PenSeg, number, number]> = []
  for (const sg of segs) sg.v.forEach((v, j) => flat.push([sg, j, v]))
  const SIG = 18
  const RAD = 3 * SIG
  const ker: number[] = []
  for (let i = -RAD; i <= RAD; i++) ker.push(Math.exp((-i * i) / (2 * SIG * SIG)))
  const sv = flat.map((_, i) => {
    let a = 0
    let wsum = 0
    for (let k = -RAD; k <= RAD; k++) {
      const q = i + k
      if (q < 0 || q >= flat.length) continue
      a += flat[q]![2] * ker[k + RAD]!
      wsum += ker[k + RAD]!
    }
    return a / wsum
  })
  let raw = 0
  flat.forEach(([sg, j], i) => {
    if (j === 0) {
      sg.rawStart = raw
      sg.tt = [raw]
      sg.ss = [0]
    }
    raw += sg.ds / sv[i]!
    sg.tt.push(raw)
    sg.ss.push(sg.ds * (j + 1))
  })
  const dabs = segs.filter((sg) => sg.step.k === 'dab').length
  const k = (TL.write[1] - TL.write[0] - dabs * DAB) / raw
  let offset: number = TL.write[0]
  for (const sg of segs) {
    if (sg.step.k === 'dab') {
      sg.t0 = offset
      sg.t1 = offset + DAB
      offset += DAB
      continue
    }
    const base = sg.rawStart
    sg.tt = sg.tt.map((x) => offset + (x - base) * k)
    sg.t0 = sg.tt[0]!
    sg.t1 = sg.tt[sg.tt.length - 1]!
    offset = sg.t1
  }
}

function progressOf(s: PenSeg, t: number): number {
  if (t <= s.t0) return 0
  if (t >= s.t1) return s.len
  let lo = 0
  let hi = s.tt.length - 1
  while (hi - lo > 1) {
    const m = (lo + hi) >> 1
    if (s.tt[m]! <= t) lo = m
    else hi = m
  }
  return lerp(s.ss[lo]!, s.ss[hi]!, (t - s.tt[lo]!) / (s.tt[hi]! - s.tt[lo]!))
}

// opening the book: turn about the spine x = 512, the far edge lifting toward the viewer
const K = 0.3
const flipR = (th: number): string => {
  const c = Math.cos(th)
  const s = Math.sin(th)
  return `matrix(${c} ${-K * s} 0 1 ${512 - 512 * c} ${512 * K * s})`
}
const flipL = (ph: number): string => {
  const c = Math.cos(ph)
  const s = Math.sin(ph)
  return `matrix(${c} ${K * s} 0 1 ${512 - 512 * c} ${-512 * K * s})`
}
const coverTop = (x: number): number => lerp(236, 221, (x - 512) / 288) + 3

const MOTES = Array.from({ length: 10 }, (_, i) => {
  const r = (n: number): number => {
    const x = Math.sin((i + 1) * 9301 + n * 49297) * 233280
    return x - Math.floor(x)
  }
  return {
    x: 512 + (r(1) - 0.5) * 230,
    t0: 0.4 + r(2) * 1.3,
    life: 0.8 + r(3) * 0.5,
    rise: 150 + r(4) * 120,
    rad: 7 + r(5) * 8,
    sway: (r(6) - 0.5) * 40,
  }
})

const nextFrame = (): Promise<number> => new Promise((r) => requestAnimationFrame(r))

/** resolve once three frames in a row arrive on time (or after ~900 ms regardless) */
async function steadyFrames(): Promise<void> {
  const until = performance.now() + 900
  let last = await nextFrame()
  let calm = 0
  while (calm < 3 && last < until) {
    const now = await nextFrame()
    calm = now - last < 24 ? calm + 1 : 0
    last = now
  }
}

export interface Splash {
  /** wait for the art to decode and the app's first render to settle, then play */
  play(): Promise<void>
}

/** Put the overlay up now (an opaque page-colored cover); play() animates and removes it. */
export function mountSplash(onDone: () => void): Splash {
  const root = document.createElement('div')
  root.className = 'mf-splash'
  root.setAttribute('aria-hidden', 'true')
  const stage = document.createElement('div')
  stage.className = 'mf-splash-stage'
  stage.innerHTML = iconMarkup() + wordmarkMarkup()
  root.appendChild(stage)
  document.body.appendChild(root)

  const fitStage = (): void => {
    const s = clamp(Math.min(innerWidth / 640, innerHeight / 300) * 0.72, 0.6, 1.3)
    stage.style.setProperty('--mf-splash-scale', String(s))
  }
  fitStage()
  addEventListener('resize', fitStage)

  const r = <T extends Element = SVGElement>(name: string): T =>
    stage.querySelector(`[data-r="${name}"]`) as T
  const els = {
    halo: r('halo'),
    base: r('base'),
    glow: r('glow'),
    beam: r('beam'),
    book: r('book'),
    left: r('left'),
    cover: r<SVGGElement>('cover'),
    cpA: r('cpA'),
    cpB: r('cpB'),
    rib: r('rib'),
    d1: r('d1'),
    d2: r('d2'),
    underP: r('underP'),
    coverLight: r('coverLight'),
    bandLight: r('bandLight'),
    front: r('front'),
  }
  const glyphs = Array.from({ length: 7 }, (_, g) => r(`glyph${g}`))
  const guides = r('guides')
  const make = (
    tag: string,
    attrs: Record<string, string | number>,
    parent: Element,
  ): SVGElement => {
    const e = document.createElementNS(NS, tag)
    for (const k in attrs) e.setAttribute(k, String(attrs[k]))
    parent.appendChild(e)
    return e
  }
  const moteEls = MOTES.map(() =>
    make('circle', { r: 6, fill: `url(#${P}gMote)`, opacity: 0 }, r('motes')),
  )
  const sheets = SHEETS.map(() =>
    make(
      'path',
      {
        d: SHEET_D,
        fill: `url(#${P}gSheet)`,
        stroke: ART.sheetEdge,
        'stroke-width': 2,
        opacity: 0,
      },
      r('sheets'),
    ),
  )

  let pen: PenSeg[] = []
  let glyphDone: number[] = []
  let underSeg: PenSeg | undefined
  const prepare = (): void => {
    pen = PEN.map((step) => {
      let el: SVGPathElement | null = null
      let glyph = -1
      if (step.k === 'ink') {
        el = r<SVGPathElement>(`mk${step.i}`)
        glyph = STROKES[step.i]!.g
      } else if (step.k === 'under') el = r<SVGPathElement>('mkU')
      else if (step.k !== 'dab') el = make('path', { d: step.d }, guides) as SVGPathElement
      const len = el ? el.getTotalLength() : 0
      return { step, el, len, glyph, n: 0, ds: 0, v: [], rawStart: 0, tt: [], ss: [], t0: 0, t1: 0 }
    })
    schedule(pen)
    for (const s of pen) {
      if ((s.step.k === 'ink' || s.step.k === 'under') && s.el)
        s.el.setAttribute('stroke-dasharray', `${s.len} ${s.len + 20}`)
    }
    glyphDone = glyphs.map((_, g) =>
      Math.max(...pen.filter((s) => s.step.k === 'ink' && s.glyph === g).map((s) => s.t1)),
    )
    underSeg = pen.find((s) => s.step.k === 'under')
  }

  const set = (el: Element, name: string, value: string | number): void =>
    el.setAttribute(name, String(value))

  function render(t: number): void {
    // 1 the stand
    const pb = eOut3(seg(t, TL.base))
    set(els.base, 'opacity', pb)
    set(els.base, 'transform', `translate(0 ${lerp(26, 0, pb)})`)

    // 2 light: wells up, brightest as the book forms, eases off while it opens, flashes at the meeting
    const pg = eOut3(seg(t, TL.glow))
    const fade = 1 - eInOutS(seg(t, [1.5, 2.9]))
    const bloom = bump(seg(t, TL.bloom)) * (1 - seg(t, [3.45, 3.7]))
    set(els.glow, 'opacity', Math.max(pg * fade, 0.55 * bloom))
    set(els.beam, 'ry', lerp(90, 230, eOut3(seg(t, [0.4, 1.3]))))
    set(els.beam, 'cy', lerp(680, 540, eOut3(seg(t, [0.4, 1.3]))))
    set(els.halo, 'opacity', Math.max(bump(seg(t, [0.5, 2.9])) * 0.9, bloom * 0.8))
    MOTES.forEach((m, i) => {
      const p = clamp((t - m.t0) / m.life)
      const e = moteEls[i]!
      if (p <= 0 || p >= 1) {
        set(e, 'opacity', 0)
        return
      }
      set(e, 'cx', m.x + Math.sin(p * 3) * m.sway * p)
      set(e, 'cy', 690 - m.rise * eOut3(p))
      set(e, 'r', m.rad * (1 - 0.4 * p))
      set(e, 'opacity', bump(p) * 0.95)
    })

    // 3 the book forms out of the light: a warm silhouette firming into leather
    const pa = seg(t, TL.appear)
    set(els.book, 'opacity', eInOutS(clamp(pa / 0.6)))
    const lit = 1 - eInOutS(seg(t, [TL.appear[0] + 0.28, TL.appear[1] + 0.1]))
    set(els.coverLight, 'opacity', lit * 0.92)
    set(els.bandLight, 'opacity', lit * 0.92)
    set(els.front, 'opacity', 0.95 * bump(seg(t, [TL.glow[0] + 0.1, TL.appear[1] + 0.15])))

    // 4 rising while opening
    const pr = eInOutS(seg(t, TL.rise)) * 0.7 + eOut3(seg(t, TL.rise)) * 0.3
    const th = Math.PI * eInOut3(seg(t, TL.open))
    const shift = (-184 * (1 + Math.cos(th))) / 2
    const s = lerp(0.42, 1, eOut3(seg(t, [TL.rise[0], TL.rise[1] - 0.2])))
    set(
      els.book,
      'transform',
      `translate(${shift} ${lerp(190, 0, pr)}) translate(696 560) scale(${s}) translate(-696 -560)`,
    )
    const coverOn = th < Math.PI / 2
    els.cover.style.display = coverOn ? '' : 'none'
    set(els.cover, 'transform', flipR(th))
    els.cover.style.filter = `brightness(${1 - 0.45 * Math.sin(th)})`
    const cx = coverOn ? 512 + 358 * Math.cos(th) : 512
    set(els.cpA, 'points', `512,${coverTop(512)} ${cx},${coverTop(cx)} ${cx},1024 512,1024`)
    set(els.cpB, 'x', cx)
    set(els.cpB, 'width', 1024 - cx)
    const ph = Math.PI - th
    set(els.left, 'opacity', coverOn ? 0 : 1)
    set(els.left, 'transform', flipL(ph))
    els.left.style.filter = `brightness(${1 - 0.15 * Math.sin(ph)})`
    SHEETS.forEach(([a0, d], i) => {
      const p = clamp((t - a0) / d)
      // the last two pages land softest
      const e = i < SHEETS.length - 2 ? eInOut3(p) : eInOutS(p) * 0.35 + eOut3(p) * 0.65
      const a = Math.PI * e
      const sh = sheets[i]!
      set(sh, 'transform', flipR(a))
      sh.style.filter = `brightness(${1 - 0.06 * Math.sin(a)})`
      set(sh, 'opacity', p <= 0 || p >= 1 ? 0 : seg(p, [0, 0.1]) * (1 - seg(e, [0.8, 1])))
    })
    set(els.rib, 'height', 150 * eOut3(seg(t, TL.ribbon)))

    // 5 one continuous pen: only the masks move, so only the final wordmark's ink ever shows
    for (const sg of pen) {
      const st = sg.step
      if (st.k === 'dab') {
        const p = seg(t, [sg.t0, sg.t0 + 0.2])
        const e = eOut3(p)
        const el = els[st.dot]
        set(el, 'opacity', e)
        set(
          el,
          'transform',
          p >= 1
            ? ''
            : `translate(${st.x} ${st.y}) scale(${lerp(0.6, 1, e)}) translate(${-st.x} ${-st.y})`,
        )
        continue
      }
      if ((st.k !== 'ink' && st.k !== 'under') || !sg.el) continue
      const L = progressOf(sg, t)
      set(sg.el, 'stroke-dashoffset', sg.len - L)
      set(sg.el, 'stroke-opacity', clamp(L / 3)) // the first touch of ink comes in soft
      sg.el.style.visibility = L > 0 ? 'visible' : 'hidden'
    }
    glyphs.forEach((gEl, g) => {
      if (t >= glyphDone[g]!) gEl.removeAttribute('mask')
      else set(gEl, 'mask', `url(#${P}mk${g})`)
    })
    if (underSeg && t >= underSeg.t1) els.underP.removeAttribute('mask')
    else set(els.underP, 'mask', `url(#${P}mkU)`)
  }

  let finished = false
  let raf = 0
  let leaving = false
  const finish = (): void => {
    if (finished) return
    finished = true
    cancelAnimationFrame(raf)
    removeEventListener('resize', fitStage)
    removeEventListener('keydown', skip, true)
    root.remove()
    onDone()
  }
  const leave = (fast: boolean): void => {
    if (leaving) return
    leaving = true
    if (fast) root.classList.add('is-skipping')
    root.classList.add('is-leaving')
    root.addEventListener('transitionend', finish, { once: true })
    // transitionend never comes for a hidden or throttled page
    setTimeout(finish, 600)
  }
  // any click or key jumps to the finished picture and fades onto the app
  function skip(event: Event): void {
    if (leaving) return
    event.preventDefault()
    event.stopPropagation()
    cancelAnimationFrame(raf)
    try {
      render(END)
    } catch {
      // the art could not be built: just get out of the way
    }
    leave(true)
  }
  root.addEventListener('pointerdown', skip)
  addEventListener('keydown', skip, true)

  return {
    async play() {
      try {
        prepare()
        render(0)
      } catch (err) {
        console.warn('[splash] could not build the animation:', err)
        leave(true)
        return
      }
      // the stand, book and ribbon must be decoded before frame 0, and the app's
      // own first render should be off the main thread before the pen starts
      const decode = Promise.all(
        [baseUrl, bookUrl, ribbonUrl].map((src) => {
          const img = new Image()
          img.src = src
          return img.decode().catch(() => undefined)
        }),
      )
      const settle = new Promise<void>((resolve) => {
        if ('requestIdleCallback' in window) requestIdleCallback(() => resolve(), { timeout: 500 })
        else setTimeout(resolve, 200)
      })
      await Promise.race([Promise.all([decode, settle]), new Promise((r) => setTimeout(r, 1500))])
      if (leaving) return
      // warm-up: paint mid-animation and finished frames at near-zero opacity so
      // the layers, gradients and masks are rasterized before the clock starts,
      // then wait for frames to come at a steady pace (the app's first render)
      stage.style.opacity = '0.01'
      for (const t of [2.0, END]) {
        render(t)
        await nextFrame()
        await nextFrame()
      }
      render(0)
      await steadyFrames()
      stage.style.opacity = ''
      if (leaving) return

      if (matchMedia('(prefers-reduced-motion: reduce)').matches) {
        // reduced motion: the finished picture fades in, holds a moment, fades out
        render(END)
        stage.animate([{ opacity: 0 }, { opacity: 1 }], { duration: 250, easing: 'ease-out' })
        setTimeout(() => leave(false), 850)
        return
      }

      performance.mark('mf-splash-play')
      const start = performance.now()
      const frame = (now: number): void => {
        const t = Math.min(((now - start) / 1000) * SPEED, END)
        render(t)
        if (t >= LEAVE_AT) leave(false)
        if (t < END && !finished) raf = requestAnimationFrame(frame)
      }
      raf = requestAnimationFrame(frame)
    },
  }
}
