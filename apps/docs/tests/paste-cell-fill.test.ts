/**
 * Cells copied from a spreadsheet keep their shading (Sheets and Excel write it
 * inline or through a class rule), and it is saved as cell shading.
 */
import { Editor } from '@tiptap/core'
import { DOMParser as PmDOMParser } from '@tiptap/pm/model'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { inlineCellFills } from '../src/renderer/editor/paste-web-html'

const editor = new Editor({
  element: document.createElement('div'),
  extensions: editorExtensions,
})

function fills(html: string): Array<string | null> {
  const dom = new window.DOMParser().parseFromString(inlineCellFills(html), 'text/html')
  const doc = PmDOMParser.fromSchema(editor.schema).parse(dom.body)
  const out: Array<string | null> = []
  doc.descendants((node) => {
    if (node.type.name === 'docTableCell' || node.type.name === 'docTableHeader')
      out.push(node.attrs.fill as string | null)
    return true
  })
  return out
}

describe('pasted cell shading', () => {
  it('reads inline backgrounds, bgcolor and row color', () => {
    expect(
      fills(
        '<table><tr><td style="background: rgb(255, 255, 0)">a</td>' +
          '<td bgcolor="#00ff00">b</td></tr>' +
          '<tr style="background-color:#D9E1F2"><td>c</td><td style="background:white">d</td></tr></table>',
      ),
    ).toEqual(['FFFF00', '00FF00', 'D9E1F2', 'D9E1F2'])
  })

  it('reads the class rules of an Excel clipboard', () => {
    expect(
      fills(
        '<html><head><style><!--table {mso-displayed-decimal-separator:"\\.";}' +
          ' td {background-color:windowtext;} .xl65 {font-weight:700; background:yellow; mso-pattern:black none;}' +
          '--></style></head><body><table><tr><td class="xl65">a</td><td>b</td></tr></table></body></html>',
      ),
    ).toEqual(['FFFF00', null])
  })

  it('leaves our own tables to their payload', () => {
    expect(
      fills(
        '<div data-pm-slice="0 0 []"><table><tr><td style="background:red">a</td></tr></table></div>',
      ),
    ).toEqual([null])
  })
})
