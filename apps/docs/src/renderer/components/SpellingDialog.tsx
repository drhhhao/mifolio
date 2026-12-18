/**
 * Word's Spelling dialog (Tools ▸ Spelling): walks the misspelled words
 * from the caret on, around the end of the document and back to where it
 * started, then through the headers, footers and text boxes.
 */
import { useEffect, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import { useI18n } from '../i18n/locale'
import { proofIssueFrom, replaceEveryWord, type ProofStory } from '../editor/proof-stories'
import { ignoreSpellingOnce, spellingDismissed } from '../editor/spell-menu'
import { nextMisspelling, spellWords, type SpellWord } from '../editor/spell-walk'
import { useModalHoldsFocus, useModalKeys } from './modal-keys'

const CONTEXT_CHARS = 60

/** `story` 0 is the body, the others follow in `stories` order */
type Found = SpellWord & { editor: Editor; story: number }

const isMisspelled = (word: string) => window.desktop.spellIsMisspelled?.(word) ?? false

export function SpellingDialog({
  editor,
  stories,
  onClose,
}: {
  editor: Editor
  /** the stories checked after the body, as they stood when the dialog opened */
  stories?: () => ProofStory[]
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  useModalHoldsFocus(keys.ref)
  const others = useRef<ProofStory[] | null>(null)
  others.current ??= stories?.() ?? []
  const start = editor.state.selection.from
  /** where the check started; the walk wraps around the end and stops here */
  const stop = useRef(start)
  const skipped = useRef(new Set<string>())
  /** the story the walk brought up */
  const opened = useRef<ProofStory | null>(null)
  /** Change All answers: the stories not reached yet take them when the walk gets there */
  const changedAll = useRef(new Map<string, string>())
  const [at, setAt] = useState({ story: 0, pos: start, wrapped: false })
  const [found, setFound] = useState<Found | 'done' | null>(null)
  const [suggestions, setSuggestions] = useState<string[]>([])
  const [picked, setPicked] = useState<string | null>(null)

  useEffect(
    () => () => {
      opened.current?.leave?.()
      opened.current = null
    },
    [],
  )

  useEffect(() => {
    const misspelled = (word: string) => !skipped.current.has(word) && isMisspelled(word)
    const show = (target: Editor, story: number, next: SpellWord) => {
      const offered = window.desktop.spellSuggestions?.(next.word) ?? []
      setFound({ ...next, editor: target, story })
      setSuggestions(offered)
      setPicked(offered[0] ?? null)
      target.commands.setTextSelection({ from: next.from, to: next.to })
      const dom = target.view.domAtPos(next.from).node
      ;(dom instanceof Element ? dom : dom.parentElement)?.scrollIntoView({ block: 'center' })
    }
    const leave = (next: ProofStory | null) => {
      if (opened.current && opened.current !== next) opened.current.leave?.()
      opened.current = next
    }
    if (at.story === 0) {
      const { doc } = editor.state
      const nextIssue = (from: number, to: number): SpellWord | null =>
        nextMisspelling(doc, from, to, misspelled, (w) => spellingDismissed(editor.state, w))
      let wrapped = at.wrapped
      let next = nextIssue(at.pos, wrapped ? stop.current : doc.content.size)
      if (!next && !wrapped) {
        wrapped = true
        next = nextIssue(0, stop.current)
      }
      if (next) {
        if (wrapped !== at.wrapped) return setAt({ story: 0, pos: next.from, wrapped })
        leave(null)
        return show(editor, 0, next)
      }
    }
    let stale = false
    // the answered word goes while a header is brought up: it takes no second answer
    setFound(null)
    const rest = others.current ?? []
    void (async () => {
      let from = Math.max(at.story, 1) - 1
      let pos = at.story === 0 ? 0 : at.pos
      for (;;) {
        const hit = proofIssueFrom(rest, from, pos, misspelled, false)
        if (!hit) break
        if (hit.story !== from) pos = 0
        from = hit.story
        const story = rest[from]
        leave(story)
        const target = await story.open()
        if (stale) return
        const issueFrom = (): SpellWord | null => {
          if (!target || target.isDestroyed) return null
          const next = proofIssueFrom([story], 0, pos, misspelled, false)
          return next ? next.word : null
        }
        let issue = issueFrom()
        // each pass takes one answered word out of the story
        for (let i = changedAll.current.size; issue && target?.isEditable && i > 0; i--) {
          const to = changedAll.current.get(issue.word)
          if (to === undefined || replaceEveryWord(target, issue.word, to) === 0) break
          issue = issueFrom()
        }
        if (issue && target) return show(target, from + 1, issue)
        from++
        pos = 0
      }
      leave(null)
      setFound('done')
    })()
    return () => {
      stale = true
    }
  }, [editor, at])

  const word = found && found !== 'done' ? found : null
  const target = word?.editor ?? editor
  const resume = (pos: number) =>
    setAt((cur) => ({ story: word?.story ?? cur.story, pos, wrapped: cur.wrapped }))
  const ignoreOnce = () => {
    if (!word) return
    ignoreSpellingOnce(target, word)
    resume(word.to)
  }
  const skipAll = (remember?: (word: string) => Promise<unknown> | undefined) => {
    if (!word) return
    skipped.current.add(word.word)
    void remember?.(word.word)
    resume(word.to)
  }
  const change = (all: boolean) => {
    if (!word || picked === null || !target.isEditable) return
    const { doc, schema } = target.state
    const hits = all ? spellWords(doc).filter((w) => w.word === word.word) : [word]
    const tr = target.state.tr
    for (const hit of hits.reverse())
      tr.replaceWith(hit.from, hit.to, schema.text(picked, doc.nodeAt(hit.from)?.marks ?? []))
    if (word.story === 0) stop.current = tr.mapping.map(stop.current)
    if (all && picked !== word.word) changedAll.current.set(word.word, picked)
    target.view.dispatch(tr)
    resume(tr.mapping.map(word.to))
  }

  let context: [string, string, string] | null = null
  if (word) {
    const $from = target.state.doc.resolve(word.from)
    const offset = word.from - $from.start()
    const text = $from.parent.textBetween(0, $from.parent.content.size, undefined, ' ')
    context = [
      text.slice(Math.max(0, offset - CONTEXT_CHARS), offset),
      text.slice(offset, offset + word.to - word.from),
      text.slice(offset + word.to - word.from, offset + word.to - word.from + CONTEXT_CHARS),
    ]
  }

  return (
    <div
      className="modal-backdrop manual-hyphenation-backdrop"
      ref={keys.ref}
      onKeyDown={keys.onKeyDown}
    >
      <form
        className="modal gs-form tco-dialog spelling-dialog"
        role="dialog"
        aria-label={t('appSpellingTitle')}
        noValidate
        onSubmit={(e) => {
          e.preventDefault()
          if (found === 'done') onClose()
          else change(false)
        }}
      >
        <h2>{t('appSpellingTitle')}</h2>
        {found === 'done' ? (
          <p className="spelling-done">{t('appSpellingComplete')}</p>
        ) : (
          <div className="spelling-body">
            <div className="spelling-fields">
              <span className="spelling-problem">{t('appSpellingNotInDictionary')}</span>
              <div className="spelling-context" aria-busy={!word}>
                {context && (
                  <>
                    {context[0]}
                    <b>{context[1]}</b>
                    {context[2]}
                  </>
                )}
              </div>
              <span>{t('appSpellingSuggestions')}</span>
              <div className="spelling-suggestions" role="listbox">
                {suggestions.length === 0 && word ? (
                  <div className="spelling-none">{t('appSpellNoSuggestions')}</div>
                ) : (
                  suggestions.map((s) => (
                    <div
                      key={s}
                      role="option"
                      aria-selected={s === picked}
                      className={s === picked ? 'active' : undefined}
                      onClick={() => setPicked(s)}
                    >
                      {s}
                    </div>
                  ))
                )}
              </div>
            </div>
            <div className="modal-actions spelling-buttons">
              <button type="button" disabled={!word} onClick={ignoreOnce}>
                {t('appSpellingIgnoreOnce')}
              </button>
              <button
                type="button"
                disabled={!word}
                onClick={() => skipAll(window.desktop.spellIgnoreWord)}
              >
                {t('appSpellIgnoreAll')}
              </button>
              <button
                type="button"
                disabled={!word}
                onClick={() => skipAll(window.desktop.spellAddWord)}
              >
                {t('appSpellAddToDictionary')}
              </button>
              <button
                type="submit"
                className="primary"
                disabled={!word || picked === null || !target.isEditable}
              >
                {t('appSpellingChange')}
              </button>
              <button
                type="button"
                disabled={!word || picked === null || !target.isEditable}
                onClick={() => change(true)}
              >
                {t('appSpellingChangeAll')}
              </button>
            </div>
          </div>
        )}
        <div className="modal-actions">
          {found === 'done' ? (
            <button type="submit" className="primary" autoFocus>
              {t('appOk')}
            </button>
          ) : (
            <button type="button" onClick={onClose}>
              {t('appClose')}
            </button>
          )}
        </div>
      </form>
    </div>
  )
}
