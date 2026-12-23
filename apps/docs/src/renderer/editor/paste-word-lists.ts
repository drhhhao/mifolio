/**
 * Word writes a list paragraph as a `p` with `mso-list:lN levelM` whose bullet
 * or number is typed out in a span marked `mso-list:Ignore`; pasted as is, the
 * marker lands in the text (a Wingdings bullet reads as "l"). Rebuild lists.
 */
const LIST_PARAGRAPH = /mso-list:\s*l\d+\s+level(\d+)/i
const MARKER = /mso-list:\s*Ignore/i
/** "1." "2)" "a." "(iv)" or a Chinese numeral: a number; anything else is a bullet glyph */
const NUMBER_MARKER =
  /^[(（[]?(\d+(\.\d+)*|[a-zA-Z]{1,4}|[一二三四五六七八九十百]+)[.)）、\]．]|^\d+$/

const styleOf = (el: Element): string => el.getAttribute('style') ?? ''

/** the next sibling that is content: blank text and conditional comments aside */
function nextContent(node: Node): Node | null {
  let next = node.nextSibling
  while (next && (next.nodeType === 8 || (next.nodeType === 3 && !next.textContent?.trim())))
    next = next.nextSibling
  return next
}

const isListParagraph = (node: Node | null): node is Element =>
  node?.nodeType === 1 &&
  (node as Element).tagName === 'P' &&
  LIST_PARAGRAPH.test(styleOf(node as Element))

/**
 * Drops the conditional blocks Word hides in a comment (`<!--[if …]> … <![endif]-->`).
 * `<!--[if !supportLists]-->` only marks what follows, so it must not open a
 * match: it would swallow the text up to the next hidden block.
 */
export function stripConditionalBlocks(html: string): string {
  return html.replace(/<!--\[if[^\]]*\]>[\s\S]*?<!\[endif\]-->/g, '')
}

/** Returns the input unchanged when it holds no Word list. */
export function wordListsToHtml(html: string): string {
  if (!LIST_PARAGRAPH.test(html)) return html
  try {
    const doc = new window.DOMParser().parseFromString(html, 'text/html')
    const paragraphs = [...doc.body.querySelectorAll('p')].filter(isListParagraph)
    const done = new Set<Element>()
    for (const first of paragraphs) {
      if (done.has(first)) continue
      const run: Element[] = [first]
      for (let next = nextContent(first); isListParagraph(next); next = nextContent(next))
        run.push(next)
      /** the open lists, outermost first */
      const open: HTMLElement[] = []
      const roots: HTMLElement[] = []
      for (const p of run) {
        done.add(p)
        const level = Math.min(Math.max(Number(LIST_PARAGRAPH.exec(styleOf(p))![1]), 1), 9)
        const marker = [...p.querySelectorAll('span')].find((s) => MARKER.test(styleOf(s)))
        const tag = NUMBER_MARKER.test((marker?.textContent ?? '').trim()) ? 'OL' : 'UL'
        marker?.remove()
        if (open.length > level) open.length = level
        if (open.length === level && open[level - 1]!.tagName !== tag) open.length = level - 1
        while (open.length < level) {
          const list = doc.createElement(tag.toLowerCase())
          const parent = open[open.length - 1]
          if (parent) parent.appendChild(list)
          else roots.push(list)
          open.push(list)
        }
        const li = doc.createElement('li')
        const style = styleOf(p)
        if (style) li.setAttribute('style', style)
        while (p.firstChild) li.appendChild(p.firstChild)
        open[level - 1]!.appendChild(li)
      }
      for (const root of roots) first.parentNode!.insertBefore(root, first)
      for (const p of run) p.remove()
    }
    return doc.body.innerHTML
  } catch {
    return html
  }
}
