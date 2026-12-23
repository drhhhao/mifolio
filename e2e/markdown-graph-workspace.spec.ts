import { test, expect } from '@playwright/test'
import { mkdtemp, mkdir, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/** Notes kept in a sidebar workspace (or anywhere outside the default save
 *  folder) get their link graph from that folder, not from an empty default
 *  vault. */
test('the link graph reads the workspace that holds the open note', async () => {
  test.setTimeout(180_000)
  const base = await mkdtemp(join(tmpdir(), 'md-graph-workspace-'))
  const saveDir = join(base, 'default-save')
  const workspace = join(base, 'thesis')
  await mkdir(saveDir, { recursive: true })
  await mkdir(join(workspace, 'design'), { recursive: true })
  const notePath = join(workspace, 'design', 'requirements.md')
  await writeFile(notePath, '# Requirements\n\nDerivation in [[derivation]].\n')
  await writeFile(join(workspace, 'derivation.md'), '# Derivation\n\nBack to [[requirements]].\n')
  await writeFile(join(workspace, 'design', 'orphan.md'), '# Orphan\n')

  const launched = await launchShell({
    onboardingSeen: true,
    openFile: notePath,
    settings: { defaultSaveDir: saveDir, folderRoots: [workspace] },
    videoDir: 'markdown-graph-workspace',
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://markdown/')
    await page.locator('.ProseMirror').first().waitFor({ timeout: 60_000 })

    const graph = await page.evaluate(() => window.markdownApi.wikiGraph())
    expect(graph.nodes.map((n) => n.name).sort()).toEqual(['derivation', 'orphan', 'requirements'])
    const byPath = new Map(graph.nodes.map((n) => [n.path, n.name]))
    const edges = graph.edges.map((e) => `${byPath.get(e.from)}->${byPath.get(e.to)}`).sort()
    expect(edges).toEqual(['derivation->requirements', 'requirements->derivation'])

    // the view the user opens shows them instead of "the vault has no notes"
    await page.getByRole('button', { name: 'Graph view' }).click()
    const overlay = page.locator('.graph-overlay')
    await expect(overlay).toBeVisible()
    await expect(overlay.locator('.md-count-chip')).toHaveText('3')
    await expect(overlay.locator('.graph-empty')).toHaveCount(0)
  } finally {
    await closeAndSaveVideo(launched)
  }
})
