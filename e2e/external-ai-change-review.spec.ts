/**
 * Real-machine Electron E2E test verifying External AI Change Review
 * (Scheme 2: emerald dashed frame + inline soft strikethrough + top-center
 * persistent "AI 有过改动 | 我知道了" pill) on both Markdown (.md) and Docs (.docx).
 */
import { test, expect } from '@playwright/test'
import JSZip from 'jszip'
import { mkdir, mkdtemp, rename, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, waitForPageWithUrl } from './helpers'

const SHOT_DIR = resolve(__dirname, 'artifacts/external-ai-change-review')

async function atomicWriteUtf8(targetPath: string, content: string): Promise<void> {
  const tmp = `${targetPath}.${Date.now()}.${Math.random().toString(36).slice(2)}.tmp`
  await writeFile(tmp, content, 'utf8')
  await rename(tmp, targetPath)
}

interface DocxParagraphSpec {
  runs: Array<{ text: string; highlight?: 'yellow' | 'green' }>
}

function escapeXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

/** Builds a valid minimal .docx archive with optional w:highlight runs. */
async function writeStyledDocx(targetPath: string, paragraphs: DocxParagraphSpec[]): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>',
  )
  const bodyXml = paragraphs
    .map((p) => {
      const runsXml = p.runs
        .map((r) => {
          const rPr = r.highlight ? `<w:rPr><w:highlight w:val="${r.highlight}"/></w:rPr>` : ''
          return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(r.text)}</w:t></w:r>`
        })
        .join('')
      return `<w:p>${runsXml}</w:p>`
    })
    .join('')
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      `<w:body>${bodyXml}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body>` +
      '</w:document>',
  )
  const buf = await zip.generateAsync({ type: 'nodebuffer' })
  const tmp = `${targetPath}.${Date.now()}.${Math.random().toString(36).slice(2)}.tmp`
  await writeFile(tmp, buf)
  await rename(tmp, targetPath)
}

test('real-machine external AI edits highlight changes in Markdown and Docs until "我知道了" is clicked', async () => {
  test.setTimeout(120_000)
  await mkdir(SHOT_DIR, { recursive: true })
  const workDir = await mkdtemp(join(tmpdir(), 'mifolio-ai-review-'))
  const mdPath = join(workDir, 'research.md')
  const docxPath = join(workDir, 'report.docx')

  // Seed initial documents (each includes native document highlight to verify visual separation)
  await atomicWriteUtf8(
    mdPath,
    [
      '# 城市绿地对热岛效应的缓解作用研究',
      '',
      '城市绿地被认为是 ==缓解热岛最直接、成本最低的手段之一==，但不同规模与布局的降温效果差异明显。',
      '',
      '本研究以 6 个气象站的逐时气温作为验证，采用地理加权回归分析降温幅度。',
      '',
      '早期研究仅基于单一站点，空间覆盖不足。',
      '',
    ].join('\n'),
  )

  await writeStyledDocx(docxPath, [
    { runs: [{ text: '城市绿地对热岛效应的缓解作用研究' }] },
    {
      runs: [
        { text: '城市绿地被认为是' },
        { text: '缓解热岛最直接、成本最低的手段之一', highlight: 'yellow' },
        { text: '，同时' },
        { text: '遥感影像', highlight: 'green' },
        { text: '提供了连续观测能力，' },
        { text: '夏季热岛效应', highlight: 'yellow' },
        { text: '显著。' },
      ],
    },
    { runs: [{ text: '本研究以 6 个气象站的逐时气温作为验证，采用地理加权回归分析降温幅度。' }] },
    { runs: [{ text: '早期研究仅基于单一站点，空间覆盖不足。' }] },
  ])

  const { app, page } = await launchShell({
    lang: 'zh',
    onboardingSeen: true,
    videoDir: 'external-ai-change-review',
  })

  try {
    await page.waitForTimeout(1000)
    // =========================================================================
    // 1. MARKDOWN (.md) real-machine verification
    // =========================================================================
    await page.evaluate((p) => window.aiOffice.openPath(p), mdPath)
    const mdView = await waitForPageWithUrl(app, '://markdown/')
    await expect(mdView.locator('.ProseMirror')).toContainText('6 个气象站', { timeout: 25_000 })
    await expect(mdView.locator('.ProseMirror mark')).toContainText('缓解热岛最直接')

    // External AI edit #1: modify text, delete a paragraph, keep native ==highlight== intact
    await atomicWriteUtf8(
      mdPath,
      [
        '# 城市绿地对热岛效应的缓解作用研究',
        '',
        '城市绿地被认为是 ==缓解热岛最直接、成本最低的手段之一==，但不同规模与布局的降温效果差异明显。',
        '',
        '本研究以 12 个城郊加密气象站的逐时气温作为验证，采用地理加权回归分析降温幅度。',
        '',
      ].join('\n'),
    )

    const mdToast = mdView.locator('.external-reload-toast--persistent')
    await expect(mdToast).toBeVisible({ timeout: 10_000 })
    await expect(mdToast.locator('.external-reload-toast-label')).toHaveText('AI 有过改动')
    await expect(mdToast.locator('.external-reload-toast-ack')).toHaveText('我知道了')

    // Verify top-center placement inside editor viewport
    const mdGeom = await mdView.evaluate(() => {
      const content = document.querySelector('.app-content')?.getBoundingClientRect()
      const toast = document
        .querySelector('.external-reload-toast--persistent')
        ?.getBoundingClientRect()
      if (!content || !toast) return null
      return {
        toastTopRel: toast.top - content.top,
        centerDelta: Math.abs(toast.left + toast.width / 2 - (content.left + content.width / 2)),
      }
    })
    expect(mdGeom).not.toBeNull()
    expect(mdGeom!.toastTopRel).toBeGreaterThanOrEqual(0)
    expect(mdGeom!.toastTopRel).toBeLessThan(60)
    expect(mdGeom!.centerDelta).toBeLessThan(12)

    // Verify Scheme 2 dashed emerald outline + soft inline deletion + preserved native <mark>
    const mdChanges = mdView.locator('.doc-editor .ext-ai-change')
    const mdDels = mdView.locator('.doc-editor .ext-ai-del')
    await expect(mdChanges.first()).toBeVisible({ timeout: 5_000 })
    await expect(mdDels.first()).toBeVisible({ timeout: 5_000 })

    const mdStyleCheck = await mdView.evaluate(() => {
      const ch = document.querySelector('.doc-editor .ext-ai-change')
      const del = document.querySelector('.doc-editor .ext-ai-del')
      return {
        changeOutlineStyle: ch ? getComputedStyle(ch).outlineStyle : null,
        delTextDeco: del ? getComputedStyle(del).textDecorationLine : null,
        allChangedText: [...document.querySelectorAll('.doc-editor .ext-ai-change')].map(
          (el) => el.textContent,
        ),
        allDeletedText: [...document.querySelectorAll('.doc-editor .ext-ai-del')].map(
          (el) => el.textContent,
        ),
      }
    })
    expect(mdStyleCheck.changeOutlineStyle).toBe('dashed')
    expect(mdStyleCheck.delTextDeco).toContain('line-through')
    expect(mdStyleCheck.allChangedText.join('')).toContain('12')
    expect(mdStyleCheck.allChangedText.join('')).toContain('城郊加密')
    expect(mdStyleCheck.allDeletedText.join('|')).toContain('6')
    expect(mdStyleCheck.allDeletedText.join('|')).toContain('早期研究仅基于单一站点')
    await expect(mdView.locator('.ProseMirror mark')).toContainText('缓解热岛最直接')

    // Persistence check: wait 4.2s (> old 3s auto-hide) and confirm toast & highlights stay visible
    await mdView.waitForTimeout(4200)
    await expect(mdToast).toBeVisible()
    await expect(mdChanges.first()).toBeVisible()
    await expect(mdDels.first()).toBeVisible()

    // External AI edit #2 (consecutive write before user clicks "我知道了"): cumulative net diff
    await atomicWriteUtf8(
      mdPath,
      [
        '# 城市绿地对热岛效应的缓解作用研究',
        '',
        '城市绿地被认为是 ==缓解热岛最直接、成本最低的手段之一==，但不同规模与布局的降温效果差异明显。',
        '',
        '本研究以 12 个城郊加密气象站的逐时气温作为验证，采用地理加权回归分析降温幅度。',
        '',
        '补充结论：2025 年夏季平均热岛强度较 2020 年升高 0.9 ℃。',
        '',
      ].join('\n'),
    )
    await expect(mdView.locator('.ProseMirror')).toContainText('2025 年夏季平均热岛强度', {
      timeout: 10_000,
    })
    const mdCumulativeText = await mdView.evaluate(() =>
      [...document.querySelectorAll('.doc-editor .ext-ai-change')]
        .map((el) => el.textContent)
        .join('|'),
    )
    // Both edit #1 and edit #2 are highlighted together!
    expect(mdCumulativeText).toContain('12')
    expect(mdCumulativeText).toContain('2025 年夏季平均热岛强度')

    await mdView.screenshot({ path: join(SHOT_DIR, 'md-before-ack.png') })

    // Click "我知道了" -> toast & all external AI highlights + deletions vanish; native <mark> stays
    await mdToast.locator('.external-reload-toast-ack').click()
    await expect(mdToast).toBeHidden({ timeout: 3_000 })
    await expect(mdChanges).toHaveCount(0)
    await expect(mdDels).toHaveCount(0)
    await expect(mdView.locator('.ProseMirror mark')).toContainText('缓解热岛最直接')
    await expect(mdView.locator('.ProseMirror')).toContainText('12 个城郊加密气象站')
    await expect(mdView.locator('.ProseMirror')).not.toContainText('早期研究仅基于单一站点')

    await mdView.screenshot({ path: join(SHOT_DIR, 'md-after-ack.png') })

    // =========================================================================
    // 2. DOCS (.docx) real-machine verification
    // =========================================================================
    await page.evaluate((p) => window.aiOffice.openPath(p), docxPath)
    const docsView = await waitForPageWithUrl(app, '://docs/')
    await expect(docsView.locator('.ProseMirror')).toContainText('6 个气象站', { timeout: 30_000 })
    await expect(docsView.locator('.ProseMirror span[data-doc-style*="highlight"]')).toHaveCount(3)

    // External AI updates report.docx on disk (keeps native yellow & green highlights,
    // also edits one highlighted phrase to test highlight + dashed-frame overlap!)
    await writeStyledDocx(docxPath, [
      { runs: [{ text: '城市绿地对热岛效应的缓解作用研究' }] },
      {
        runs: [
          { text: '城市绿地被认为是' },
          { text: '缓解热岛最直接、成本最低的手段之一', highlight: 'yellow' },
          { text: '，同时' },
          { text: '遥感影像', highlight: 'green' },
          { text: '提供了连续观测能力，' },
          { text: '夏季夜间热岛效应', highlight: 'yellow' },
          { text: '显著。' },
        ],
      },
      {
        runs: [
          {
            text: '本研究以 12 个城郊加密气象站的逐时气温作为验证，采用地理加权回归分析降温幅度。',
          },
        ],
      },
      { runs: [{ text: '补充结论：纳入季节性降水波动以评估绿地降温稳定性。' }] },
    ])

    const docsToast = docsView.locator('.external-reload-toast--persistent')
    await expect(docsToast).toBeVisible({ timeout: 15_000 })
    await expect(docsToast.locator('.external-reload-toast-label')).toHaveText('AI 有过改动')
    await expect(docsToast.locator('.external-reload-toast-ack')).toHaveText('我知道了')

    // Verify top-center placement inside .workspace (never covers Ribbon)
    const docsGeom = await docsView.evaluate(() => {
      const ws = document.querySelector('.workspace')?.getBoundingClientRect()
      const toast = document
        .querySelector('.external-reload-toast--persistent')
        ?.getBoundingClientRect()
      if (!ws || !toast) return null
      return {
        toastTopRel: toast.top - ws.top,
        centerDelta: Math.abs(toast.left + toast.width / 2 - (ws.left + ws.width / 2)),
      }
    })
    expect(docsGeom).not.toBeNull()
    expect(docsGeom!.toastTopRel).toBeGreaterThanOrEqual(0)
    expect(docsGeom!.toastTopRel).toBeLessThan(60)
    expect(docsGeom!.centerDelta).toBeLessThan(12)

    const docsChanges = docsView.locator('.doc-page .ext-ai-change')
    const docsDels = docsView.locator('.doc-page .ext-ai-del')
    await expect(docsChanges.first()).toBeVisible({ timeout: 10_000 })
    await expect(docsDels.first()).toBeVisible({ timeout: 10_000 })

    const docsStyleCheck = await docsView.evaluate(() => {
      const ch = document.querySelector('.doc-page .ext-ai-change')
      const del = document.querySelector('.doc-page .ext-ai-del')
      return {
        changeOutlineStyle: ch ? getComputedStyle(ch).outlineStyle : null,
        delTextDeco: del ? getComputedStyle(del).textDecorationLine : null,
        allChangedText: [...document.querySelectorAll('.doc-page .ext-ai-change')].map(
          (el) => el.textContent,
        ),
        allDeletedText: [...document.querySelectorAll('.doc-page .ext-ai-del')].map(
          (el) => el.textContent,
        ),
      }
    })
    expect(docsStyleCheck.changeOutlineStyle).toBe('dashed')
    expect(docsStyleCheck.delTextDeco).toContain('line-through')
    expect(docsStyleCheck.allChangedText.join('')).toContain('12')
    expect(docsStyleCheck.allChangedText.join('')).toContain('城郊加密')
    expect(docsStyleCheck.allChangedText.join('')).toContain('纳入季节性降水波动')
    expect(docsStyleCheck.allDeletedText.join('|')).toContain('6')
    expect(docsStyleCheck.allDeletedText.join('|')).toContain('早期研究仅基于单一站点')
    // Native Word yellow + green highlights remain intact
    await expect(docsView.locator('.ProseMirror span[data-doc-style*="highlight"]')).toHaveCount(3)

    // Persistence check: wait 4.2s (> old 3s auto-hide)
    await docsView.waitForTimeout(4200)
    await expect(docsToast).toBeVisible()
    await expect(docsChanges.first()).toBeVisible()
    await expect(docsDels.first()).toBeVisible()

    await docsView.screenshot({ path: join(SHOT_DIR, 'docs-before-ack.png') })

    // Click "我知道了" -> toast & highlights vanish cleanly; native Word highlights stay
    await docsToast.locator('.external-reload-toast-ack').click()
    await expect(docsToast).toBeHidden({ timeout: 3_000 })
    await expect(docsChanges).toHaveCount(0)
    await expect(docsDels).toHaveCount(0)
    await expect(docsView.locator('.ProseMirror span[data-doc-style*="highlight"]')).toHaveCount(3)
    await expect(docsView.locator('.ProseMirror')).toContainText('12 个城郊加密气象站')
    await expect(docsView.locator('.ProseMirror')).not.toContainText('早期研究仅基于单一站点')

    await docsView.screenshot({ path: join(SHOT_DIR, 'docs-after-ack.png') })
  } finally {
    await app.close().catch(() => {})
    await rm(workDir, { recursive: true, force: true }).catch(() => {})
  }
})
