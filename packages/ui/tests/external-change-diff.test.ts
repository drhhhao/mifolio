import { describe, expect, it } from 'vitest'
import { diffBlockSnapshots, diffInlineText, tokenizeForDiff } from '../src/external-change-diff'

describe('external-change-diff', () => {
  it('tokenizes Chinese per character, English per word, and preserves emoji surrogate pairs', () => {
    const tokens = tokenizeForDiff('验证 12 个站点 🌿 OK')
    expect(tokens.map((t) => t.text)).toEqual([
      '验',
      '证',
      ' ',
      '12',
      ' ',
      '个',
      '站',
      '点',
      ' ',
      '🌿',
      ' ',
      'OK',
    ])
  })

  it('highlights only changed Chinese characters and records deleted text at exact offset', () => {
    const res = diffInlineText(
      '以 6 个气象站的逐时气温作为验证',
      '以 12 个城郊加密气象站的逐时气温作为验证',
    )
    expect(
      res.addedRanges.map((r) => '以 12 个城郊加密气象站的逐时气温作为验证'.slice(r.from, r.to)),
    ).toEqual(['12', '城郊加密'])
    expect(res.deletions).toEqual([{ offset: 2, text: '6' }])
  })

  it('aligns paragraphs without cascading false diffs when a paragraph is inserted or removed', () => {
    const before = [
      { text: '第一段：背景介绍', kind: 'paragraph' },
      { text: '第二段：旧的研究方法', kind: 'paragraph' },
      { text: '第三段：结论保持不变', kind: 'paragraph' },
    ]
    const after = [
      { text: '第一段：背景介绍', kind: 'paragraph' },
      { text: '新增段落：补充观测数据', kind: 'paragraph' },
      { text: '第二段：新的研究方法', kind: 'paragraph' },
      { text: '第三段：结论保持不变', kind: 'paragraph' },
    ]
    const diff = diffBlockSnapshots(before, after)
    expect(diff.hasChanges).toBe(true)
    expect(diff.removedBlocks).toEqual([])
    expect(diff.blockChanges).toHaveLength(2)
    expect(diff.blockChanges[0]).toMatchObject({
      afterIndex: 1,
      wholeBlockAdded: true,
    })
    expect(diff.blockChanges[1]).toMatchObject({
      afterIndex: 2,
      wholeBlockAdded: false,
      addedRanges: [{ from: 4, to: 5 }],
      deletions: [{ offset: 4, text: '旧' }],
    })
  })

  it('anchors removed whole paragraphs before the next surviving block', () => {
    const before = [{ text: '段落一' }, { text: '将被删除的段落二' }, { text: '段落三' }]
    const after = [{ text: '段落一' }, { text: '段落三' }]
    const diff = diffBlockSnapshots(before, after)
    expect(diff.hasChanges).toBe(true)
    expect(diff.blockChanges).toEqual([])
    expect(diff.removedBlocks).toEqual([{ beforeAfterIndex: 1, texts: ['将被删除的段落二'] }])
  })

  it('returns no changes when an edit is reverted back to baseline (net cumulative diff)', () => {
    const v0 = [{ text: '合同金额为 100 万元' }]
    const v2 = [{ text: '合同金额为 100 万元' }]
    const diff = diffBlockSnapshots(v0, v2)
    expect(diff.hasChanges).toBe(false)
    expect(diff.blockChanges).toEqual([])
    expect(diff.removedBlocks).toEqual([])
  })
})
