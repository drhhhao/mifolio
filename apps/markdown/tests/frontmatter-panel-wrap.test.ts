/**
 * Frontmatter properties with many list items or long unbreakable URLs used to
 * stay on a single horizontal flex row and push `.fm-pill` outside `.fm-panel`,
 * `.doc-page`, and the viewport. jsdom computes no layout, so this verifies
 * both the rendered structure and the stylesheet constraints that keep pills
 * and values bounded inside the page width.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import { FrontmatterPanel } from '../src/renderer/components/FrontmatterPanel'

const styles = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')

function ruleMatches(css: string, el: Element, pattern: RegExp): boolean {
  return [...css.matchAll(/([^{}]+)\{([^{}]*)\}/g)]
    .filter(([, , body]) => pattern.test(body))
    .some(([, sel]) => {
      try {
        return el.matches(sel.replace(/\/\*[\s\S]*?\*\//g, '').trim())
      } catch {
        return false
      }
    })
}

const SAMPLE_YAML = [
  'type: 设计方案',
  'tags:',
  '  - 编队体系设计',
  '  - 设计方案',
  'sources:',
  '  - "[[20261208_工作规划.vsdx]]"',
  '  - "https://www.cnsa.gov.cn/n6758823/n6758839/c6806485/content.html"',
  'date: 2026-12-20',
].join('\n')

describe('FrontmatterPanel wraps multi-value lists and long tokens', () => {
  it('groups values inside .fm-values and marks multi-value non-tag items', () => {
    const html = renderToStaticMarkup(
      createElement(FrontmatterPanel, { value: SAMPLE_YAML, onChange: () => {} }),
    )
    const host = document.createElement('div')
    host.innerHTML = html

    const pills = [...host.querySelectorAll('.fm-pill')]
    expect(pills).toHaveLength(4)

    const [typePill, tagsPill, sourcesPill, datePill] = pills
    expect(typePill.classList.contains('fm-pill-list')).toBe(false)
    expect(typePill.querySelectorAll('.fm-values .fm-v')).toHaveLength(1)
    expect(typePill.querySelectorAll('.fm-v-item')).toHaveLength(0)

    expect(tagsPill.classList.contains('fm-pill-list')).toBe(true)
    expect(tagsPill.querySelectorAll('.fm-values .fm-tag')).toHaveLength(2)
    expect(tagsPill.querySelectorAll('.fm-v-item')).toHaveLength(0)

    expect(sourcesPill.classList.contains('fm-pill-list')).toBe(true)
    expect(sourcesPill.querySelectorAll('.fm-values .fm-v.fm-v-item')).toHaveLength(2)

    expect(datePill.classList.contains('fm-pill-list')).toBe(false)
    expect(datePill.querySelectorAll('.fm-values .fm-v')).toHaveLength(1)
  })

  it('bounds frontmatter pills and wraps values and long tokens within the panel', () => {
    const html = renderToStaticMarkup(
      createElement(FrontmatterPanel, { value: SAMPLE_YAML, onChange: () => {} }),
    )
    const host = document.createElement('div')
    host.innerHTML = html

    const panel = host.querySelector('.fm-panel')!
    const pillsWrap = host.querySelector('.fm-pills')!
    const pill = host.querySelector('.fm-pill-list')!
    const key = pill.querySelector('.fm-k')!
    const values = pill.querySelector('.fm-values')!
    const value = host.querySelector('.fm-v-item')!
    const tag = host.querySelector('.fm-tag')!

    for (const el of [panel, pillsWrap, pill, values]) {
      expect(ruleMatches(styles, el, /\bmax-width\s*:\s*100%(?=\s|;|$)/)).toBe(true)
      expect(ruleMatches(styles, el, /\bmin-width\s*:\s*0\b/)).toBe(true)
    }

    expect(ruleMatches(styles, values, /\bflex-wrap\s*:\s*wrap\b/)).toBe(true)

    for (const textEl of [key, value, tag]) {
      expect(ruleMatches(styles, textEl, /\boverflow-wrap\s*:\s*anywhere\b/)).toBe(true)
      expect(ruleMatches(styles, textEl, /\bmax-width\s*:\s*100%(?=\s|;|$)/)).toBe(true)
    }
  })

  it('prevents flex/grid overflow inside task list items and footnote definitions', () => {
    const editor = document.createElement('div')
    editor.className = 'doc-editor'
    editor.innerHTML =
      '<ul data-type="taskList"><li><label><input type="checkbox"></label><div><p>url</p></div></li></ul>' +
      '<div class="md-footnote-def"><span class="md-footnote-def-label">[1]</span><div class="md-footnote-def-body"><p>url</p></div></div>'

    const taskBody = editor.querySelector('ul[data-type="taskList"] li > div')!
    const footnoteDef = editor.querySelector('.md-footnote-def')!

    expect(ruleMatches(styles, taskBody, /\bmin-width\s*:\s*0\b/)).toBe(true)
    expect(
      ruleMatches(
        styles,
        footnoteDef,
        /\bgrid-template-columns\s*:[^;]*minmax\(\s*0\s*,\s*1fr\s*\)/,
      ),
    ).toBe(true)
  })
})
