/**
 * Every kind of content the Insert / Layout / References / Review commands can
 * write, saved one file per kind. With PARITY_OUT set the files are kept so
 * they can be opened in Word; without it the test pins that each one saves and
 * reads back.
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import {
  BLANK_ORDERED_NUM_ID,
  buildBlankDocx,
  parseDocx,
  readSections,
  saveDocx,
  type NewChart,
  type SaveOptions,
  type SectionSettings,
} from '@mifolio/docx-engine'
import { WORDART_PRESETS } from '@mifolio/ui'
import { afterEach, describe, expect, it } from 'vitest'
import { insertNoteRef } from '../src/renderer/ai/note-ops'
import { chartKindOf, CHART_TYPES } from '../src/renderer/components/chart-types'
import {
  insertEquationFromLatex,
  insertInlineEquationFromLatex,
} from '../src/renderer/components/EquationModal'
import {
  insertShapeAt,
  insertTableAt,
  insertTextboxAt,
  insertWordArtAt,
} from '../src/renderer/components/ribbon-tabs'
import {
  insertBibliography,
  insertIndex,
  insertTableOfFigures,
  insertToc,
} from '../src/renderer/commands/reference-commands'
import { addCommentToSelection, addReplyToCommentRange } from '../src/renderer/editor/comments'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { COVER_PRESETS, insertCoverPage } from '../src/renderer/editor/cover-pages'
import { insertCrossReference, listRefTargets } from '../src/renderer/editor/cross-reference'
import { setDropCapFont } from '../src/renderer/editor/drop-cap'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { setFloatingWrap } from '../src/renderer/editor/floating-z-order'
import { insertHorizontalLine } from '../src/renderer/editor/horizontal-line'
import { insertFieldMarks } from '../src/renderer/editor/index-entry'
import { insertPicturesInLine } from '../src/renderer/editor/insert-picture'
import {
  insertColumnBreak,
  insertPageBreak,
  insertTextWrappingBreak,
} from '../src/renderer/editor/page-break'
import {
  DEFAULT_CITATION_STYLE,
  insertCitationField,
} from '../src/renderer/editor/source-citations'
import { rememberPictureVector } from '../src/renderer/editor/picture-vectors'
import { turnedPage } from '../src/renderer/page-margins'

const OUT = process.env.PARITY_OUT ? join(process.env.PARITY_OUT, 'sweep') : null
const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAgAAAAICAIAAABLbSncAAAAEElEQVR4nGP4z8CAFWEXHbQSACj/P8Fu7N9hAAAAAElFTkSuQmCC'
const picture = {
  dataUrl: `data:image/png;base64,${PNG}`,
  base64: PNG,
  mime: 'image/png',
  widthPx: 96,
  heightPx: 96,
  label: 'Picture',
}

const editors: Editor[] = []
afterEach(() => editors.splice(0).forEach((e) => e.destroy()))

const para = (text: string, extra: Record<string, unknown> = {}) => ({
  type: 'docParagraph',
  ...extra,
  content: text ? [{ type: 'text', text }] : [],
})

type Ctx = { editor: Editor; blocks: Awaited<ReturnType<typeof parseDocx>>['blocks'] }

async function sweep(
  name: string,
  act: (ctx: Ctx) => SaveOptions | void,
  content: unknown[] = [para('Before the object.'), para(''), para('After the object.')],
) {
  const parsed = await parseDocx(await buildBlankDocx())
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  editors.push(editor)
  editor.commands.setContent({ type: 'doc', content } as never)
  // caret in the empty middle paragraph
  if (editor.state.doc.childCount > 1)
    editor.commands.setTextSelection(editor.state.doc.child(0).nodeSize + 1)
  const options = act({ editor, blocks: parsed.blocks }) ?? {}
  const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
  const bytes = await saveDocx(parsed, plan.saveBlocks, {
    newPictures: plan.newPictures,
    groups: plan.groups,
    carried: plan.carried,
    ...options,
  })
  if (OUT) {
    mkdirSync(OUT, { recursive: true })
    writeFileSync(join(OUT, `${name}.docx`), bytes)
  }
  return parseDocx(bytes)
}

/** select the first node of a type, as a click on it does */
function selectNode(editor: Editor, type: string) {
  let at = -1
  editor.state.doc.descendants((node, pos) => {
    if (at < 0 && node.type.name === type) at = pos
    return at < 0
  })
  editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, at)))
}

const selectText = (editor: Editor, text: string) => {
  let range: { from: number; to: number } | null = null
  editor.state.doc.descendants((node, pos) => {
    const at = node.isText ? node.text!.indexOf(text) : -1
    if (!range && at >= 0) range = { from: pos + at, to: pos + at + text.length }
    return true
  })
  editor.commands.setTextSelection(range!)
}

const chartSpec = (type: (typeof CHART_TYPES)[number]): NewChart => ({
  ...chartKindOf(type),
  title: type,
  categories: ['1', '2', '3', '4'],
  series: [
    { name: 'East', values: [10, 20, 15, 30] },
    { name: 'West', values: [8, 12, 22, 18] },
    { name: 'North', values: [5, 9, 11, 14] },
    { name: 'South', values: [7, 14, 16, 21] },
  ].slice(0, type === 'stock' ? 3 : type === 'pie' || type.length > 6 ? 1 : 2),
})

describe('content sweep', () => {
  it('pictures in every wrap mode', async () => {
    for (const wrap of [
      null,
      'square-left',
      'tight-right',
      'through-left',
      'topAndBottom',
      'behind',
      'front',
    ]) {
      const saved = await sweep(`picture-${wrap ?? 'inline'}`, ({ editor }) => {
        insertPicturesInLine(editor, [picture])
        selectNode(editor, 'docInlineImage')
        setFloatingWrap(editor, wrap)
      })
      expect(saved.internal.documentXml).toContain(wrap ? '<wp:anchor' : '<wp:inline')
    }
  })

  it('an icon or SVG picture (vector with a bitmap fallback)', async () => {
    const svg =
      '<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96"><circle cx="48" cy="48" r="40"/></svg>'
    // what preparing a library icon records
    rememberPictureVector(PNG, btoa(svg), 'Icon')
    const saved = await sweep('picture-svg', ({ editor }) => {
      insertPicturesInLine(editor, [
        {
          ...picture,
          vectorUrl: `data:image/svg+xml;base64,${Buffer.from(svg).toString('base64')}`,
        },
      ])
    })
    expect(saved.internal.documentXml).toContain('svgBlip')
  })

  it('shapes, lines, text boxes, WordArt and the horizontal line', async () => {
    for (const prst of ['rect', 'ellipse', 'rightArrow', 'line', 'bentConnector3', 'star5']) {
      const saved = await sweep(`shape-${prst}`, ({ editor }) => {
        insertShapeAt(editor, prst)
      })
      expect(saved.internal.documentXml).toContain('<wps:wsp')
    }
    await sweep('textbox', ({ editor }) => {
      insertTextboxAt(editor)
    })
    await sweep('textbox-vertical', ({ editor }) => {
      insertTextboxAt(editor, { vert: 'eaVert' })
    })
    await sweep('wordart', ({ editor }) => {
      insertWordArtAt(editor, WORDART_PRESETS[1]!)
    })
    await sweep('horizontal-line', ({ editor }) => {
      insertHorizontalLine(editor)
    })
  })

  it('equations', async () => {
    const saved = await sweep('equations', ({ editor }) => {
      insertEquationFromLatex(editor, '\\frac{a}{b}+\\sqrt{x^2}')
      selectText(editor, 'After')
      editor.commands.setTextSelection(editor.state.selection.to)
      insertInlineEquationFromLatex(editor, '\\sum_{i=1}^{n} i')
    })
    expect(saved.internal.documentXml).toContain('<m:oMath')
  })

  it('charts of every type', async () => {
    for (const type of CHART_TYPES) {
      const spec = chartSpec(type)
      const saved = await sweep(`chart-${type}`, ({ editor }) => {
        editor.commands.insertContentAt(editor.state.doc.child(0).nodeSize, {
          type: 'docProtected',
          attrs: { docxIndex: null, blockType: 'chart', label: 'Chart', genChart: spec },
        })
      })
      expect(saved.internal.documentXml).toMatch(/<c:chart |<cx:chart /)
    }
  })

  it('cover pages', async () => {
    for (const preset of COVER_PRESETS) {
      await sweep(`cover-${preset.id}`, ({ editor }) => insertCoverPage(editor, preset))
    }
  })

  it('breaks', async () => {
    const saved = await sweep('breaks', ({ editor }) => {
      insertPageBreak(editor)
      selectText(editor, 'the object.')
      insertTextWrappingBreak(editor)
      selectText(editor, 'After')
      editor.commands.setTextSelection(editor.state.selection.to)
      insertColumnBreak(editor)
    })
    expect(saved.internal.documentXml).toContain('w:br w:type="page"')
    expect(saved.internal.documentXml).toContain('w:br w:type="column"')
  })

  it('bookmarks, links, cross-references', async () => {
    const saved = await sweep(
      'links',
      ({ editor, blocks }) => {
        selectText(editor, 'web')
        editor.commands.setMark('link', { href: 'https://example.com/' })
        const heading = editor.state.doc.child(0)
        editor.view.dispatch(
          editor.state.tr.setNodeMarkup(0, undefined, { ...heading.attrs, bookmarks: ['Target'] }),
        )
        selectText(editor, 'inside')
        editor.commands.setMark('link', { href: '#Target', anchor: 'Target' })
        editor.commands.setTextSelection(editor.state.doc.content.size - 1)
        const [target] = listRefTargets(editor, blocks, { kind: 'heading' } as never)
        insertCrossReference(editor, blocks, {
          target: target!,
          content: 'text' as never,
          hyperlink: true,
          includeAboveBelow: false,
          words: { above: 'above', below: 'below', onPage: (p: number) => `on page ${p}` },
        } as never)
      },
      [
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Chapter' }] },
        para('A web link and an inside link.'),
        para('See '),
      ],
    )
    expect(saved.internal.documentXml).toContain('w:name="Target"')
  })

  it('footnotes and endnotes', async () => {
    const saved = await sweep('notes', ({ editor }) => {
      insertNoteRef(editor, 'footnote', '1', 7)
      insertNoteRef(editor, 'endnote', '1', 12)
      return {
        footnotes: [{ id: '1', text: 'A footnote.' }],
        endnotes: [{ id: '1', text: 'An endnote.' }],
      }
    })
    expect(saved.internal.documentXml).toContain('w:footnoteReference')
    expect(saved.internal.documentXml).toContain('w:endnoteReference')
  })

  it('comments', async () => {
    const saved = await sweep('comments', ({ editor }) => {
      selectText(editor, 'Before')
      addCommentToSelection(editor, '1')
      addReplyToCommentRange(editor, '1', '2')
      return {
        comments: [
          { id: '1', author: 'Tester', date: '2026-01-01T00:00:00Z', text: 'A comment.' },
          { id: '2', author: 'Tester', text: 'A reply.', parentId: '1' },
        ],
      }
    })
    expect(saved.internal.documentXml).toContain('w:commentRangeStart')
  })

  it('tracked insertions, deletions and formatting', async () => {
    const rev = { author: 'Tester', date: '2026-01-01T00:00:00Z' }
    const saved = await sweep('revisions', () => undefined, [
      {
        type: 'docParagraph',
        content: [
          { type: 'text', text: 'Kept ' },
          { type: 'text', text: 'added ', marks: [{ type: 'ins', attrs: rev }] },
          { type: 'text', text: 'removed', marks: [{ type: 'del', attrs: rev }] },
          {
            type: 'text',
            text: ' reformatted',
            marks: [{ type: 'bold' }, { type: 'rprChange', attrs: { ...rev, oldRPr: '' } }],
          },
        ],
      },
      para('Paragraph inserted', { attrs: { paraMarkIns: JSON.stringify(rev) } }),
      para('Last'),
    ])
    expect(saved.internal.documentXml).toContain('<w:ins ')
    expect(saved.internal.documentXml).toContain('<w:del ')
    expect(saved.internal.documentXml).toContain('<w:rPrChange ')
  })

  it('table of contents, caption, table of figures, index', async () => {
    const saved = await sweep(
      'reference-tables',
      ({ editor, blocks }) => {
        const pages = (positions: number[]) => positions.map(() => 1)
        editor.commands.setTextSelection(1)
        insertToc(editor, blocks, () => null, undefined, pages)
        selectText(editor, 'indexed')
        insertFieldMarks(editor, [{ at: editor.state.selection.to, attrs: { term: 'indexed' } }])
        editor.commands.setTextSelection(editor.state.doc.content.size - 1)
        insertIndex(editor, blocks, pages)
        editor.commands.setTextSelection(editor.state.doc.content.size - 1)
        insertTableOfFigures(editor, blocks, pages, 'Figure')
      },
      [
        para(''),
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Chapter' }] },
        para('A word to be indexed.'),
        {
          type: 'docProtected',
          attrs: {
            docxIndex: null,
            blockType: 'passthrough',
            label: 'Caption',
            genXml:
              '<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t xml:space="preserve">Figure </w:t></w:r>' +
              '<w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>',
          },
        },
        para('End.'),
      ],
    )
    expect(saved.internal.documentXml).toContain(' INDEX ')
    expect(saved.internal.documentXml).toContain(' XE ')
  })

  it('citation and bibliography', async () => {
    const source = { tag: 'Li2024', type: 'Book', author: 'Li Wei', title: 'Notes', year: '2024' }
    const saved = await sweep('citations', ({ editor, blocks }) => {
      editor.commands.setTextSelection(7)
      insertCitationField(editor, blocks, source, [source], DEFAULT_CITATION_STYLE)
      editor.commands.setTextSelection(editor.state.doc.content.size - 1)
      insertBibliography(editor, blocks, [source], DEFAULT_CITATION_STYLE)
      return { sources: [source], sourcesStyle: DEFAULT_CITATION_STYLE }
    })
    expect(saved.internal.documentXml).toContain('CITATION Li2024')
    expect(saved.internal.documentXml).toContain('BIBLIOGRAPHY')
  })

  it('inline fields', async () => {
    const field = (instr: string, text: string, id: number) => ({
      type: 'text',
      text,
      marks: [{ type: 'instrField', attrs: { instr, fieldId: id, fieldPart: 'single' } }],
    })
    const saved = await sweep('fields', () => undefined, [
      {
        type: 'docParagraph',
        content: [
          field(' DATE \\@ "yyyy-MM-dd" ', '2026-01-01', 1),
          { type: 'text', text: ' page ' },
          field(' PAGE ', '1', 2),
          { type: 'text', text: ' of ' },
          field(' NUMPAGES ', '1', 3),
          field(' MERGEFIELD Name ', '«Name»', 4),
        ],
      },
    ])
    expect(saved.internal.documentXml).toContain('MERGEFIELD Name')
  })

  it('watermark, page color and page numbers', async () => {
    await sweep('watermark-text', () => ({
      watermark: { text: 'DRAFT' },
      pageColor: 'FFF2CC',
      header: { text: 'Head' },
      footer: { text: '', pageNumber: true },
    }))
    await sweep('watermark-picture', () => ({
      watermark: { image: { base64: PNG, mime: 'image/png', widthPx: 96, heightPx: 96 } },
    }))
  })

  it('page borders, columns, line numbers', async () => {
    const blank = await parseDocx(await buildBlankDocx())
    const section = readSections(blank)[0]!.settings
    const settings: SectionSettings = {
      ...section,
      pageBorder: true,
      columns: 2,
      colSep: true,
      lineNumbers: { countBy: 1, start: 1, restart: 'newPage' },
    } as SectionSettings
    const saved = await sweep('page-setup', () => ({ section: settings }))
    expect(saved.internal.documentXml).toContain('<w:pgBorders')
    expect(saved.internal.documentXml).toContain('w:num="2"')
    expect(saved.internal.documentXml).toContain('<w:lnNumType')
  })

  it('breaks inside a table, a new table, list levels, a turned page', async () => {
    const cell = (text: string) => ({
      type: 'docTableCell',
      content: [para(text)],
    })
    const table = {
      type: 'docTable',
      content: ['1', '2'].map((n) => ({
        type: 'docTableRow',
        content: [cell(`a${n}`), cell(`b${n}`)],
      })),
    }
    await sweep(
      'table-page-break',
      ({ editor }) => {
        selectText(editor, 'a2')
        insertPageBreak(editor)
      },
      [table, para('End')],
    )
    await sweep(
      'table-split',
      ({ editor }) => {
        selectText(editor, 'a2')
        insertColumnBreak(editor)
      },
      [table, para('End')],
    )
    await sweep('table-new', ({ editor }) => {
      insertTableAt(editor, 2, 3)
    })
    await sweep(
      'list-levels',
      () => undefined,
      [0, 1, 2, 3].map((ilvl) => ({
        type: 'docListItem',
        attrs: { kind: 'ordered', numId: BLANK_ORDERED_NUM_ID, ilvl },
        content: [{ type: 'text', text: `level ${ilvl}` }],
      })),
    )
    const blank = await parseDocx(await buildBlankDocx())
    const section = { ...readSections(blank)[0]!.settings, marginLeft: 1800, marginTop: 1000 }
    await sweep('page-turned', () => ({ section: turnedPage(section, 'landscape') }))
  })

  it('drop cap', async () => {
    const saved = await sweep('dropcap', ({ editor }) => {
      editor.view.dispatch(
        editor.state.tr.setNodeMarkup(0, undefined, {
          ...editor.state.doc.child(0).attrs,
          dropCap: JSON.stringify({ type: 'drop', lines: 3 }),
        }),
      )
      editor.commands.setTextSelection(3)
      setDropCapFont(editor, 'Georgia')
    })
    expect(saved.internal.documentXml).toContain('w:dropCap="drop"')
  })
})
