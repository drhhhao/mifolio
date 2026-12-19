import { BLANK_BULLET_NUM_ID, buildBlankDocx, docxWithBody } from '@genoffice/docx-engine'
import type { TemplateEntry } from '../shared/ipc'

/**
 * Built-in starter document templates shipped with GenOffice Docs so the
 * Template Gallery is always populated out of the box alongside user-saved
 * `.dotx` templates.
 */

export type BuiltinTemplateId =
  'blank' | 'business-report' | 'resume' | 'meeting-minutes' | 'project-proposal'

export interface BuiltinTemplateMeta {
  id: BuiltinTemplateId
  /** Gallery filename (matches the .dotx naming convention used by TemplateGalleryDialog) */
  name: string
  title: string
  category: string
  description: string
  /** Miniature SVG page preview encoded as a data URL */
  thumbnail: string
}

function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function runXml(
  text: string,
  opts?: { bold?: boolean; italic?: boolean; color?: string; sz?: number },
): string {
  const rPr: string[] = []
  if (opts?.bold) rPr.push('<w:b/><w:bCs/>')
  if (opts?.italic) rPr.push('<w:i/><w:iCs/>')
  if (opts?.color) rPr.push(`<w:color w:val="${opts.color}"/>`)
  if (opts?.sz) rPr.push(`<w:sz w:val="${opts.sz}"/><w:szCs w:val="${opts.sz}"/>`)
  const rPrXml = rPr.length > 0 ? `<w:rPr>${rPr.join('')}</w:rPr>` : ''
  const preserve = /^\s|\s$|\s{2}/.test(text) ? ' xml:space="preserve"' : ''
  return `<w:r>${rPrXml}<w:t${preserve}>${escapeXml(text)}</w:t></w:r>`
}

function paraXml(
  runs: string,
  opts?: {
    styleId?: string
    align?: 'left' | 'center' | 'right' | 'both'
    spaceBefore?: number
    spaceAfter?: number
    bottomBorderColor?: string
    listBullet?: boolean
  },
): string {
  const pPr: string[] = []
  if (opts?.styleId) pPr.push(`<w:pStyle w:val="${opts.styleId}"/>`)
  if (opts?.listBullet) {
    pPr.push(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${BLANK_BULLET_NUM_ID}"/></w:numPr>`)
  }
  if (opts?.bottomBorderColor) {
    pPr.push(
      `<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="${opts.bottomBorderColor}"/></w:pBdr>`,
    )
  }
  if (opts?.spaceBefore !== undefined || opts?.spaceAfter !== undefined) {
    const attrs: string[] = []
    if (opts.spaceBefore !== undefined) attrs.push(`w:before="${opts.spaceBefore}"`)
    if (opts.spaceAfter !== undefined) attrs.push(`w:after="${opts.spaceAfter}"`)
    pPr.push(`<w:spacing ${attrs.join(' ')}/>`)
  }
  if (opts?.align) pPr.push(`<w:jc w:val="${opts.align}"/>`)
  const pPrXml = pPr.length > 0 ? `<w:pPr>${pPr.join('')}</w:pPr>` : ''
  return `<w:p>${pPrXml}${runs}</w:p>`
}

function headingXml(level: 1 | 2 | 3, text: string): string {
  return paraXml(runXml(text), { styleId: `Heading${level}` })
}

function bulletXml(lead: string, rest?: string): string {
  const runs = rest ? runXml(lead, { bold: true }) + runXml(rest) : runXml(lead)
  return paraXml(runs, { styleId: 'ListParagraph', listBullet: true })
}

function styledTableXml(options: {
  caption: string
  description: string
  colWidths: number[]
  headers: string[]
  rows: string[][]
  accentFill?: string
}): string {
  const fill = options.accentFill ?? '156082'
  const tblPr =
    '<w:tblPr>' +
    '<w:tblStyle w:val="TableNormal"/>' +
    '<w:tblW w:w="0" w:type="auto"/>' +
    '<w:tblBorders>' +
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>' +
    '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
    '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="156082"/>' +
    '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E5E7EB"/>' +
    '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
    '</w:tblBorders>' +
    '<w:tblCellMar>' +
    '<w:top w:w="100" w:type="dxa"/><w:left w:w="140" w:type="dxa"/>' +
    '<w:bottom w:w="100" w:type="dxa"/><w:right w:w="140" w:type="dxa"/>' +
    '</w:tblCellMar>' +
    `<w:tblCaption w:val="${escapeXml(options.caption)}"/>` +
    `<w:tblDescription w:val="${escapeXml(options.description)}"/>` +
    '</w:tblPr>'

  const grid = `<w:tblGrid>${options.colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`

  const headerRow =
    '<w:tr><w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' +
    options.headers
      .map((cell, idx) => {
        const w = options.colWidths[idx] ?? 2200
        return (
          `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>` +
          `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>` +
          paraXml(runXml(cell, { bold: true, color: 'FFFFFF', sz: 20 }), {
            spaceBefore: 0,
            spaceAfter: 0,
          }) +
          '</w:tc>'
        )
      })
      .join('') +
    '</w:tr>'

  const bodyRows = options.rows
    .map((row, rowIdx) => {
      const zebra = rowIdx % 2 === 1 ? '<w:shd w:val="clear" w:color="auto" w:fill="F6F8FA"/>' : ''
      const cells = row
        .map((cell, idx) => {
          const w = options.colWidths[idx] ?? 2200
          return (
            `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${zebra}</w:tcPr>` +
            paraXml(runXml(cell, { sz: 20 }), { spaceBefore: 0, spaceAfter: 0 }) +
            '</w:tc>'
          )
        })
        .join('')
      return `<w:tr><w:trPr><w:cantSplit/></w:trPr>${cells}</w:tr>`
    })
    .join('')

  return `<w:tbl>${tblPr}${grid}${headerRow}${bodyRows}</w:tbl>`
}

function svgThumbnail(accent: string, lines: string): string {
  const svg =
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 156" width="120" height="156">` +
    `<rect x="1" y="1" width="118" height="154" rx="4" fill="#FFFFFF" stroke="#D9DCE2" stroke-width="1.5"/>` +
    `<rect x="14" y="14" width="92" height="5" rx="2" fill="${accent}"/>` +
    lines +
    `</svg>`
  return `data:image/svg+xml;base64,${Buffer.from(svg, 'utf8').toString('base64')}`
}

export const BUILTIN_TEMPLATES: readonly BuiltinTemplateMeta[] = [
  {
    id: 'blank',
    name: 'Blank Document.dotx',
    title: 'Blank Document',
    category: 'General',
    description: 'Start fresh with a clean page and standard document styles.',
    thumbnail: svgThumbnail(
      '#E5E7EB',
      '<rect x="14" y="28" width="56" height="3" rx="1.5" fill="#E5E7EB"/>',
    ),
  },
  {
    id: 'business-report',
    name: 'Business Report.dotx',
    title: 'Business Report',
    category: 'Business',
    description: 'Executive summary, key performance metrics table, analysis, and recommendations.',
    thumbnail: svgThumbnail(
      '#156082',
      '<rect x="14" y="24" width="66" height="6" rx="1.5" fill="#1F2937"/>' +
        '<rect x="14" y="34" width="44" height="3" rx="1.5" fill="#6B7280"/>' +
        '<rect x="14" y="46" width="92" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="53" width="84" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="66" width="92" height="10" rx="1" fill="#156082"/>' +
        '<rect x="14" y="78" width="92" height="9" rx="1" fill="#F3F4F6"/>' +
        '<rect x="14" y="89" width="92" height="9" rx="1" fill="#FFFFFF" stroke="#E5E7EB"/>' +
        '<rect x="14" y="108" width="50" height="4" rx="1" fill="#156082"/>' +
        '<rect x="14" y="117" width="88" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="124" width="76" height="3" rx="1" fill="#D1D5DB"/>',
    ),
  },
  {
    id: 'resume',
    name: 'Resume.dotx',
    title: 'Resume / CV',
    category: 'Personal',
    description: 'Clean single-column resume with summary, work experience, education, and skills.',
    thumbnail: svgThumbnail(
      '#2F5496',
      '<rect x="30" y="24" width="60" height="6" rx="1.5" fill="#1F2937"/>' +
        '<rect x="24" y="34" width="72" height="2.5" rx="1" fill="#6B7280"/>' +
        '<line x1="14" y1="43" x2="106" y2="43" stroke="#2F5496" stroke-width="1.5"/>' +
        '<rect x="14" y="50" width="38" height="4" rx="1" fill="#2F5496"/>' +
        '<rect x="14" y="58" width="92" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="64" width="82" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="76" width="42" height="4" rx="1" fill="#2F5496"/>' +
        '<rect x="14" y="84" width="64" height="3.5" rx="1" fill="#374151"/>' +
        '<rect x="18" y="91" width="84" height="2.5" rx="1" fill="#D1D5DB"/>' +
        '<rect x="18" y="97" width="78" height="2.5" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="110" width="36" height="4" rx="1" fill="#2F5496"/>' +
        '<rect x="14" y="118" width="80" height="3" rx="1" fill="#D1D5DB"/>',
    ),
  },
  {
    id: 'meeting-minutes',
    name: 'Meeting Minutes.dotx',
    title: 'Meeting Minutes',
    category: 'Team',
    description: 'Structured meeting overview, agenda notes, decisions, and action items tracker.',
    thumbnail: svgThumbnail(
      '#196B24',
      '<rect x="14" y="24" width="62" height="6" rx="1.5" fill="#1F2937"/>' +
        '<rect x="14" y="35" width="92" height="18" rx="2" fill="#F3F4F6" stroke="#D1D5DB"/>' +
        '<rect x="14" y="61" width="44" height="4" rx="1" fill="#196B24"/>' +
        '<rect x="18" y="69" width="82" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="18" y="76" width="76" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="88" width="48" height="4" rx="1" fill="#196B24"/>' +
        '<rect x="14" y="96" width="92" height="9" rx="1" fill="#196B24"/>' +
        '<rect x="14" y="107" width="92" height="9" rx="1" fill="#F3F4F6"/>' +
        '<rect x="14" y="118" width="92" height="9" rx="1" fill="#FFFFFF" stroke="#E5E7EB"/>',
    ),
  },
  {
    id: 'project-proposal',
    name: 'Project Proposal.dotx',
    title: 'Project Proposal',
    category: 'Planning',
    description:
      'Objectives, proposed solution, milestones schedule, budget overview, and sign-off.',
    thumbnail: svgThumbnail(
      '#0F7FFF',
      '<rect x="14" y="24" width="72" height="6" rx="1.5" fill="#1F2937"/>' +
        '<rect x="14" y="34" width="52" height="3" rx="1" fill="#6B7280"/>' +
        '<rect x="14" y="46" width="46" height="4" rx="1" fill="#0F7FFF"/>' +
        '<rect x="14" y="54" width="92" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="60" width="86" height="3" rx="1" fill="#D1D5DB"/>' +
        '<rect x="14" y="72" width="48" height="4" rx="1" fill="#0F7FFF"/>' +
        '<rect x="14" y="80" width="92" height="9" rx="1" fill="#0F7FFF"/>' +
        '<rect x="14" y="91" width="92" height="8" rx="1" fill="#F3F4F6"/>' +
        '<rect x="14" y="101" width="92" height="8" rx="1" fill="#FFFFFF" stroke="#E5E7EB"/>' +
        '<rect x="14" y="118" width="44" height="4" rx="1" fill="#0F7FFF"/>' +
        '<rect x="14" y="126" width="84" height="3" rx="1" fill="#D1D5DB"/>',
    ),
  },
]

function buildBodyXml(id: BuiltinTemplateId): string {
  switch (id) {
    case 'blank':
      return '<w:p/>'

    case 'business-report':
      return [
        paraXml(runXml('Quarterly Business Report'), { styleId: 'Title' }),
        paraXml(runXml('Q4 Performance Summary  |  Prepared by Strategy & Operations'), {
          styleId: 'Subtitle',
          bottomBorderColor: '156082',
        }),
        headingXml(1, '1. Executive Summary'),
        paraXml(
          runXml(
            'Summarize the quarter’s headline outcomes, strategic milestones, and primary risks in two to three concise paragraphs for executive readers.',
          ),
        ),
        headingXml(1, '2. Key Performance Metrics'),
        styledTableXml({
          caption: 'Key Performance Metrics',
          description: 'Quarterly targets compared against actual performance across core metrics.',
          colWidths: [3200, 1900, 1900, 2000],
          headers: ['Metric', 'Target', 'Actual', 'Variance'],
          rows: [
            ['Quarterly Revenue', '$2.40M', '$2.58M', '+7.5%'],
            ['Customer Retention', '94.0%', '95.6%', '+1.6%'],
            ['Net Promoter Score', '55', '61', '+6 pts'],
            ['Operating Margin', '18.0%', '19.2%', '+1.2%'],
          ],
          accentFill: '156082',
        }),
        headingXml(1, '3. Key Findings'),
        bulletXml(
          'Growth Drivers: ',
          'Enterprise renewals and self-serve onboarding drove top-line expansion.',
        ),
        bulletXml(
          'Operational Efficiency: ',
          'Automation reduced cycle time by 22% across fulfillment workflows.',
        ),
        bulletXml(
          'Risk Watchlist: ',
          'Supply-chain lead times require proactive Q1 inventory buffers.',
        ),
        headingXml(1, '4. Recommendations & Next Steps'),
        paraXml(
          runXml(
            'Outline prioritized initiatives for the next quarter, including accountable owners, target dates, and required resources.',
          ),
        ),
      ].join('')

    case 'resume':
      return [
        paraXml(runXml('Jordan Taylor'), { styleId: 'Title', align: 'center' }),
        paraXml(
          runXml(
            'San Francisco, CA  |  jordan.taylor@example.com  |  (555) 010-2030  |  linkedin.com/in/jordantaylor',
          ),
          { align: 'center', bottomBorderColor: '2F5496', spaceAfter: 180 },
        ),
        headingXml(1, 'Professional Summary'),
        paraXml(
          runXml(
            'Results-oriented Senior Product Engineer with 8+ years of experience building reliable desktop and web applications, leading cross-functional teams, and delivering measurable user impact.',
          ),
        ),
        headingXml(1, 'Experience'),
        headingXml(2, 'Senior Software Engineer — Northstar Labs (2022 – Present)'),
        bulletXml(
          'Architecture: ',
          'Led the core document rendering engine overhaul, improving load latency by 45%.',
        ),
        bulletXml(
          'Collaboration: ',
          'Partnered with design and product leads to ship 12 quarterly feature releases.',
        ),
        bulletXml(
          'Mentorship: ',
          'Coached 4 engineers through code reviews, RFC authoring, and on-call practices.',
        ),
        headingXml(2, 'Software Engineer — Beacon Systems (2019 – 2022)'),
        bulletXml(
          'Reliability: ',
          'Built automated end-to-end regression pipelines that reduced escaped defects by 60%.',
        ),
        bulletXml(
          'Accessibility: ',
          'Audited and remediated WCAG AA keyboard navigation and screen-reader flows.',
        ),
        headingXml(1, 'Education'),
        paraXml(
          runXml('B.S. in Computer Science', { bold: true }) +
            runXml(' — University of Washington (2015 – 2019)'),
        ),
        headingXml(1, 'Core Skills'),
        paraXml(
          runXml('Languages & Frameworks: ', { bold: true }) +
            runXml('TypeScript, React, Node.js, Electron, Python, SQL, HTML/CSS'),
        ),
      ].join('')

    case 'meeting-minutes':
      return [
        paraXml(runXml('Meeting Minutes'), { styleId: 'Title' }),
        paraXml(runXml('Weekly Product & Engineering Sync'), {
          styleId: 'Subtitle',
          bottomBorderColor: '196B24',
        }),
        styledTableXml({
          caption: 'Meeting Details',
          description: 'Date, location, facilitator, and attendees for this meeting.',
          colWidths: [2400, 6600],
          headers: ['Field', 'Details'],
          rows: [
            ['Date & Time', 'Monday, 10:00 AM – 10:45 AM'],
            ['Facilitator', 'Alex Rivera'],
            ['Attendees', 'Alex Rivera, Maya Chen, David Park, Priya Nair'],
            ['Location / Link', 'Conference Room B / Video Call'],
          ],
          accentFill: '196B24',
        }),
        headingXml(1, 'Agenda & Discussion Notes'),
        bulletXml(
          'Release Readiness: ',
          'Reviewed launch checklist; all critical tests passing on staging.',
        ),
        bulletXml(
          'Customer Feedback: ',
          'Prioritized split-view editing and template gallery enhancements.',
        ),
        bulletXml('Upcoming Milestones: ', 'Confirmed freeze date for next Friday at 5:00 PM.'),
        headingXml(1, 'Key Decisions'),
        bulletXml(
          'Approved ',
          'rolling out the updated onboarding templates to 100% of new workspaces.',
        ),
        bulletXml('Deferred ', 'optional third-party export plug-ins to the following sprint.'),
        headingXml(1, 'Action Items'),
        styledTableXml({
          caption: 'Action Items',
          description: 'Follow-up tasks, assigned owners, due dates, and current status.',
          colWidths: [3400, 2000, 1800, 1800],
          headers: ['Action Item', 'Owner', 'Due Date', 'Status'],
          rows: [
            ['Finalize release notes and user guide', 'Maya Chen', 'Wednesday', 'In Progress'],
            ['Verify accessibility audit across core panes', 'David Park', 'Thursday', 'Open'],
            ['Schedule post-launch telemetry review', 'Priya Nair', 'Friday', 'Open'],
          ],
          accentFill: '196B24',
        }),
        headingXml(1, 'Next Meeting'),
        paraXml(
          runXml('Monday at 10:00 AM — Topic: Post-release retrospective and Q2 roadmap review.'),
        ),
      ].join('')

    case 'project-proposal':
      return [
        paraXml(runXml('Project Proposal'), { styleId: 'Title' }),
        paraXml(runXml('Workspace Productivity Modernization Initiative'), {
          styleId: 'Subtitle',
          bottomBorderColor: '0F7FFF',
        }),
        headingXml(1, '1. Problem Statement'),
        paraXml(
          runXml(
            'Describe the current operational pain points, customer impact, and why solving this problem now delivers high strategic value.',
          ),
        ),
        headingXml(1, '2. Proposed Solution'),
        paraXml(
          runXml(
            'Detail the proposed approach, technical architecture, key deliverables, and explicit out-of-scope boundaries.',
          ),
        ),
        bulletXml(
          'Phase 1 — Discovery & Design: ',
          'Validate user workflows and finalize UI specifications.',
        ),
        bulletXml(
          'Phase 2 — Core Implementation: ',
          'Build and test core capabilities behind staged rollouts.',
        ),
        bulletXml(
          'Phase 3 — Launch & Enablement: ',
          'Publish documentation, gather feedback, and monitor KPIs.',
        ),
        headingXml(1, '3. Milestones & Timeline'),
        styledTableXml({
          caption: 'Project Milestones',
          description: 'Planned project phases, deliverables, owners, and target completion weeks.',
          colWidths: [2000, 3600, 1800, 1600],
          headers: ['Phase', 'Deliverable', 'Lead', 'Target'],
          rows: [
            ['Discovery', 'Requirements & technical specification', 'Product', 'Week 2'],
            ['Build', 'Alpha feature build & automated test suite', 'Engineering', 'Week 6'],
            ['Beta', 'Pilot cohort feedback & polish', 'Design / QA', 'Week 8'],
            ['Launch', 'General availability & training materials', 'Operations', 'Week 10'],
          ],
          accentFill: '0F7FFF',
        }),
        headingXml(1, '4. Budget & Resource Summary'),
        paraXml(
          runXml(
            'Summarize estimated engineering hours, infrastructure costs, and expected return on investment within 6 months of launch.',
          ),
        ),
        headingXml(1, '5. Approval Sign-Off'),
        paraXml(
          runXml('Sponsor: ', { bold: true }) +
            runXml('_________________________    ') +
            runXml('Date: ', { bold: true }) +
            runXml('_______________'),
        ),
      ].join('')
  }
}

function findBuiltinMeta(nameOrId: string): BuiltinTemplateMeta | undefined {
  const key = nameOrId.trim().toLowerCase()
  return BUILTIN_TEMPLATES.find(
    (t) => t.id === key || t.name.toLowerCase() === key || t.title.toLowerCase() === key,
  )
}

/** True when `nameOrId` refers to one of the shipped built-in starter templates. */
export function isBuiltinTemplateName(nameOrId: string): boolean {
  return findBuiltinMeta(nameOrId) !== undefined
}

/** Gallery entries for all 5 built-in starter templates. */
export function listBuiltinTemplateEntries(): TemplateEntry[] {
  return BUILTIN_TEMPLATES.map((t) => ({
    name: t.name,
    thumbnail: t.thumbnail,
  }))
}

/**
 * Build a valid OOXML `.docx` byte buffer for a built-in starter template.
 * Returns null if `nameOrId` does not match any built-in template.
 */
export async function buildBuiltinTemplateDocx(nameOrId: string): Promise<Uint8Array | null> {
  const meta = findBuiltinMeta(nameOrId)
  if (!meta) return null
  const blank = await buildBlankDocx({ wordDefaults: true })
  if (meta.id === 'blank') return blank
  const bodyXml = buildBodyXml(meta.id)
  return docxWithBody(blank, bodyXml)
}
