/**
 * Tests for offline English WordNet thesaurus lookup, menu availability when
 * BUILTIN_AI_ENABLED is false, and single-undo replacement in ProseMirror.
 */
// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { BUILTIN_AI_ENABLED } from '@genoffice/electron-utils'
import { DOCS_MENU } from '../src/shared/menu-layout'
import { runMenuCommand, type CommandHost } from '../src/renderer/commands/menu-commands'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { wordRangeAtCaret } from '../src/renderer/editor/comments'
import {
  baseForms,
  groupSensesByPos,
  lookupIn,
  lookupSynonyms,
  matchCase,
  parseThesaurus,
} from '../src/renderer/thesaurus-offline'

function makeEditor(text: string): Editor {
  return new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: {
      type: 'doc',
      content: [
        {
          type: 'docParagraph',
          content: text ? [{ type: 'text', text }] : [],
        },
      ],
    },
  })
}

function makeReplaceHost(editor: Editor): CommandHost {
  return { editor, hasDoc: true } as unknown as CommandHost
}

describe('offline WordNet thesaurus (Docs P0-08)', () => {
  it('parses synsets and groups synonyms by part of speech', () => {
    const sample = [
      '# WordNet test sample',
      'a fast,quick,rapid',
      'r fast,quickly,rapidly',
      'n fast,fasting',
      'a fast,firm,immobile',
    ].join('\r\n')
    const thesaurus = parseThesaurus(sample)
    const senses = lookupIn(thesaurus, 'fast')
    expect(senses.map((s) => s.pos)).toEqual(['n', 'a', 'a', 'r'])
    for (const sense of senses) expect(sense.words).not.toContain('fast')

    const groups = groupSensesByPos(senses)
    expect(groups).toEqual([
      { pos: 'n', senses: [['fasting']] },
      {
        pos: 'a',
        senses: [
          ['quick', 'rapid'],
          ['firm', 'immobile'],
        ],
      },
      { pos: 'r', senses: [['quickly', 'rapidly']] },
    ])
  })

  it('looks up exact English words from the bundled WordNet dictionary', async () => {
    const senses = await lookupSynonyms('happy')
    expect(senses.length).toBeGreaterThan(0)
    const allWords = senses.flatMap((s) => s.words)
    expect(allWords).not.toContain('happy')
    expect(allWords.some((w) => ['glad', 'felicitous', 'well-chosen'].includes(w))).toBe(true)

    const fastGroups = groupSensesByPos(await lookupSynonyms('fast'))
    expect(fastGroups.map((g) => g.pos)).toEqual(['n', 'a', 'r'])

    const runGroups = groupSensesByPos(await lookupSynonyms('run'))
    expect(runGroups.map((g) => g.pos)).toContain('n')
    expect(runGroups.map((g) => g.pos)).toContain('v')
  })

  it('handles case-insensitive and inflected English words', async () => {
    expect(baseForms('RUNNING')).toContain('run')
    expect(baseForms('Stories')).toContain('story')
    expect(baseForms('happiest')).toContain('happy')
    expect(baseForms('walked')).toContain('walk')

    const running = await lookupSynonyms('RUNNING')
    expect(running.length).toBeGreaterThan(0)
    const happiest = await lookupSynonyms('Happiest')
    expect(happiest.length).toBeGreaterThan(0)
    const stories = await lookupSynonyms('Stories')
    expect(stories.length).toBeGreaterThan(0)

    expect(await lookupSynonyms('')).toEqual([])
    expect(await lookupSynonyms('   ')).toEqual([])
    expect(await lookupSynonyms('zzzznotawordxyz')).toEqual([])
  })

  it('preserves original capitalization via matchCase', () => {
    expect(matchCase('quick', 'rapid')).toBe('rapid')
    expect(matchCase('Quick', 'rapid')).toBe('Rapid')
    expect(matchCase('QUICK', 'rapid')).toBe('RAPID')
    expect(matchCase('', 'rapid')).toBe('rapid')
  })

  it('keeps Tools > Thesaurus visible in DOCS_MENU when BUILTIN_AI_ENABLED is false', () => {
    expect(BUILTIN_AI_ENABLED).toBe(false)
    const toolsMenu = DOCS_MENU.find((top) => top.label === 'menuTools')
    expect(toolsMenu).toBeDefined()
    expect(toolsMenu!.items).toContain('tools-thesaurus')
  })

  it('replaces selected or caret word in ProseMirror in a single undo step', () => {
    const editor = makeEditor('Quick brown fox')
    const host = makeReplaceHost(editor)

    // Selected word replacement keeps bold mark, matches Title Case, and undoes in one step
    editor.chain().setTextSelection({ from: 1, to: 6 }).setMark('bold').run()
    const selectedOrig = editor.state.doc.textBetween(1, 6, ' ')
    runMenuCommand(host, 'synonym-replace', matchCase(selectedOrig, 'rapid'))
    expect(editor.getText()).toBe('Rapid brown fox')
    expect(editor.state.doc.nodeAt(1)?.marks.map((m) => m.type.name)).toContain('bold')
    editor.commands.undo()
    expect(editor.getText()).toBe('Quick brown fox')

    // Word-at-caret replacement works on collapsed selection and undoes in one step
    editor.commands.setTextSelection(9) // inside "brown"
    const caretRange = wordRangeAtCaret(editor)!
    expect(caretRange).not.toBeNull()
    const caretOrig = editor.state.doc.textBetween(caretRange.from, caretRange.to, ' ')
    expect(caretOrig).toBe('brown')
    runMenuCommand(host, 'synonym-replace', matchCase(caretOrig, 'amber'))
    expect(editor.getText()).toBe('Quick amber fox')
    editor.commands.undo()
    expect(editor.getText()).toBe('Quick brown fox')

    editor.destroy()
  })

  it('inserts a synonym cleanly at caret in an empty paragraph', () => {
    const editor = makeEditor('')
    const host = makeReplaceHost(editor)
    editor.commands.setTextSelection(1)
    runMenuCommand(host, 'synonym-replace', 'joyful')
    expect(editor.getText()).toBe('joyful')
    editor.commands.undo()
    expect(editor.getText()).toBe('')
    editor.destroy()
  })
})
