import { describe, expect, it } from 'vitest'
import { parseDocx } from '@genoffice/docx-engine'
import {
  BUILTIN_TEMPLATES,
  buildBuiltinTemplateDocx,
  isBuiltinTemplateName,
  listBuiltinTemplateEntries,
} from '../src/main/builtin-templates'

describe('builtin-templates', () => {
  it('ships 5 starter templates with SVG thumbnails so the gallery is never empty', () => {
    expect(BUILTIN_TEMPLATES).toHaveLength(5)
    const entries = listBuiltinTemplateEntries()
    expect(entries).toHaveLength(5)
    expect(entries.map((e) => e.name)).toEqual([
      'Blank Document.dotx',
      'Business Report.dotx',
      'Resume.dotx',
      'Meeting Minutes.dotx',
      'Project Proposal.dotx',
    ])
    for (const entry of entries) {
      expect(entry.thumbnail).toMatch(/^data:image\/svg\+xml;base64,/)
      expect(isBuiltinTemplateName(entry.name)).toBe(true)
    }
    expect(isBuiltinTemplateName('Nonexistent.dotx')).toBe(false)
  })

  it('builds valid OOXML .docx buffers for every starter template that parse cleanly in docx-engine', async () => {
    for (const meta of BUILTIN_TEMPLATES) {
      const bytes = await buildBuiltinTemplateDocx(meta.name)
      expect(bytes).not.toBeNull()
      expect(bytes!.length).toBeGreaterThan(500)

      const parsed = await parseDocx(bytes!)
      const contentBlocks = parsed.blocks.filter((b) => b.type !== 'passthrough')
      expect(contentBlocks.length).toBeGreaterThanOrEqual(1)

      if (meta.id !== 'blank') {
        // Non-blank starter templates carry structured headings and rich content
        expect(contentBlocks.some((b) => b.type === 'heading')).toBe(true)
      }
      if (
        meta.id === 'business-report' ||
        meta.id === 'meeting-minutes' ||
        meta.id === 'project-proposal'
      ) {
        const tables = contentBlocks.filter((b) => b.type === 'table')
        expect(tables.length).toBeGreaterThanOrEqual(1)
        // Tables include a repeating header row and accessible descriptions
        expect(tables[0]?.table?.rows.length).toBeGreaterThanOrEqual(2)
      }
    }
  })

  it('returns null for unknown template names', async () => {
    expect(await buildBuiltinTemplateDocx('Unknown.dotx')).toBeNull()
  })
})
