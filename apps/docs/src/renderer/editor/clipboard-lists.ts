/**
 * The page draws a list item as `div.doc-li` with a CSS marker, which another
 * application reads as a plain paragraph. On the clipboard the items are real
 * lists (`li` keeps the attributes our own parse rules read).
 */
export function wrapClipboardListItems(root: Node): void {
  /** the lists open at this point of the sibling run, outermost first */
  const open: Element[] = []
  for (const child of [...root.childNodes]) {
    const el = child as Element
    if (el.nodeType !== 1 || !el.matches('div.doc-li')) {
      open.length = 0
      continue
    }
    const doc = el.ownerDocument
    const level = Number(/(?:^|\s)ilvl-(\d)(?:\s|$)/.exec(el.className)?.[1] ?? 0) + 1
    const tag = el.classList.contains('doc-li-ordered') ? 'OL' : 'UL'
    if (open.length > level) open.length = level
    if (open.length === level && open[level - 1]!.tagName !== tag) open.length = level - 1
    while (open.length < level) {
      const list = doc.createElement(tag.toLowerCase())
      const parent = open[open.length - 1]
      if (parent) parent.appendChild(list)
      else root.insertBefore(list, el)
      open.push(list)
    }
    const item = doc.createElement('li')
    // without the class: Word would make a style of that name
    for (const attr of el.attributes)
      if (attr.name !== 'class') item.setAttribute(attr.name, attr.value)
    while (el.firstChild) item.appendChild(el.firstChild)
    open[level - 1]!.appendChild(item)
    el.remove()
  }
}
