/**
 * Insert > Icons dialog for Slides:
 * Searchable, categorized vector SVG icon picker matching the Docs icon UX.
 * Returns crisp SVG payloads ready for slide insertion.
 */
import { useMemo, useState } from 'react'
import { useI18n } from '../i18n/locale'
import { useModalDialog } from './modal-dialog'
import { SpringTrack } from './SpringTrack'
import './IconsDialog.css'

export const SLIDE_ICON_CATEGORIES = [
  'business',
  'analytics',
  'technology',
  'communication',
  'people',
  'arrows',
  'office',
  'education',
  'security',
  'nature',
] as const

export type SlideIconCategory = (typeof SLIDE_ICON_CATEGORIES)[number]

export const SLIDE_ICON_CATEGORY_NAMES: Record<SlideIconCategory, string> = {
  business: 'Business',
  analytics: 'Analytics',
  technology: 'Technology',
  communication: 'Communication',
  people: 'People',
  arrows: 'Arrows & Flow',
  office: 'Office',
  education: 'Education',
  security: 'Security',
  nature: 'Nature & Energy',
}

export interface SlideLibraryIcon {
  name: string
  category: SlideIconCategory
  label: string
  keywords: string
  /** Single SVG path `d` in a 24x24 viewBox */
  path: string
}

export const SLIDE_ICON_VIEW_BOX = 24
export const SLIDE_ICON_INSERT_PX = 96

export const SLIDE_ICONS: readonly SlideLibraryIcon[] = [
  // Business
  {
    name: 'briefcase',
    category: 'business',
    label: 'Briefcase',
    keywords: 'work job portfolio company corporate',
    path: 'M9 4a2 2 0 0 0-2 2v1H4a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V9a2 2 0 0 0-2-2h-3V6a2 2 0 0 0-2-2H9zm0 2h6v1H9V6zm-5 3h16v3H4V9zm0 5h16v4H4v-4z',
  },
  {
    name: 'target',
    category: 'business',
    label: 'Target',
    keywords: 'goal okr kpi objective bullseye strategy',
    path: 'M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2zm0 2a8 8 0 1 1-8 8 8 8 0 0 1 8-8zm0 3a5 5 0 1 0 5 5 5 5 0 0 0-5-5zm0 2a3 3 0 1 1-3 3 3 3 0 0 1 3-3zm0 2a1 1 0 1 0 1 1 1 1 0 0 0-1-1z',
  },
  {
    name: 'trophy',
    category: 'business',
    label: 'Trophy',
    keywords: 'award win success milestone prize',
    path: 'M6 3h12v3h3v3a4 4 0 0 1-4 4h-.3A5 5 0 0 1 13 15.9V19h4v2H7v-2h4v-3.1A5 5 0 0 1 7.3 13H7a4 4 0 0 1-4-4V6h3V3zm-1 5v1a2 2 0 0 0 2 2V8H5zm14 0h-2v3a2 2 0 0 0 2-2V8z',
  },
  {
    name: 'building',
    category: 'business',
    label: 'Building',
    keywords: 'enterprise headquarters office tower city',
    path: 'M4 21V4a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v5h3a1 1 0 0 1 1 1v11H4zm2-2h8V5H6v14zm10 0h2v-8h-2v8zM8 7h2v2H8V7zm4 0h2v2h-2V7zm-4 4h2v2H8v-2zm4 0h2v2h-2v-2zm-4 4h2v2H8v-2z',
  },
  {
    name: 'rocket',
    category: 'business',
    label: 'Rocket',
    keywords: 'launch startup growth speed boost',
    path: 'M14 3c4 0 7 3 7 7-1 3-3 5-6 7l-3 3v-4l-4-4H4l3-3c2-3 4-5 7-6zm1 4a2 2 0 1 0 0 4 2 2 0 0 0 0-4zM5 19l3-1-2-2-1 3z',
  },
  {
    name: 'currency',
    category: 'business',
    label: 'Finance',
    keywords: 'money dollar revenue budget profit sales',
    path: 'M11 2h2v2.1c1.8.3 3 1.4 3 3.1h-2c0-.9-.8-1.5-2-1.5s-2 .6-2 1.4c0 .8.7 1.2 2.4 1.6 2.5.6 3.6 1.6 3.6 3.5 0 1.8-1.3 3-3 3.4V20h-2v-2.1c-2-.3-3.3-1.6-3.3-3.4h2c0 1 .9 1.7 2.3 1.7 1.3 0 2-.6 2-1.5s-.6-1.3-2.5-1.8C9.1 12.3 8 11.3 8 9.5c0-1.7 1.2-2.9 3-3.3V2z',
  },

  // Analytics
  {
    name: 'chart_bar',
    category: 'analytics',
    label: 'Bar Chart',
    keywords: 'metrics graph report stats data',
    path: 'M3 20v-2h18v2H3zm2-4V10h3v6H5zm5 0V6h3v10h-3zm5 0V3h3v13h-3z',
  },
  {
    name: 'chart_line',
    category: 'analytics',
    label: 'Trend Line',
    keywords: 'growth curve forecast analytics performance',
    path: 'M3 19V5h2v12h16v2H3zm4-4l4-4 3 3 5-6 1.5 1.3-6.4 7.7-3.1-3.1-2.6 2.6L7 15z',
  },
  {
    name: 'chart_pie',
    category: 'analytics',
    label: 'Pie Chart',
    keywords: 'share breakdown distribution percentage',
    path: 'M11 2.05V13h10.95A10 10 0 1 1 11 2.05zm2 0A10 10 0 0 1 21.95 11H13V2.05z',
  },
  {
    name: 'gauge',
    category: 'analytics',
    label: 'Dashboard Gauge',
    keywords: 'speedometer kpi benchmark score meter',
    path: 'M12 4a10 10 0 0 0-8.66 15h17.32A10 10 0 0 0 12 4zm0 2a8 8 0 0 1 6.77 11H5.23A8 8 0 0 1 12 6zm0 3a1 1 0 0 0-1 1v3.27a2 2 0 1 0 2.73 1.73L16 11l-1.4-1.4-2.6 2.6V10a1 1 0 0 0-1-1z',
  },
  {
    name: 'funnel',
    category: 'analytics',
    label: 'Funnel',
    keywords: 'conversion filter pipeline sales marketing',
    path: 'M3 4h18l-7 8v7l-4 2v-9L3 4z',
  },
  {
    name: 'table_grid',
    category: 'analytics',
    label: 'Data Table',
    keywords: 'spreadsheet matrix rows columns grid',
    path: 'M3 4h18a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1zm1 5v4h7V9H4zm9 0v4h7V9h-7zm-9 6v3h7v-3H4zm9 0v3h7v-3h-7z',
  },

  // Technology
  {
    name: 'cloud',
    category: 'technology',
    label: 'Cloud',
    keywords: 'saas server hosting infrastructure storage',
    path: 'M7 18h11a4 4 0 0 0 .6-7.95A6 6 0 0 0 7.1 7.6 4.5 4.5 0 0 0 7 18z',
  },
  {
    name: 'cpu',
    category: 'technology',
    label: 'Processor',
    keywords: 'chip ai hardware compute silicon tech',
    path: 'M9 2h2v3H9V2zm4 0h2v3h-2V2zM9 19h2v3H9v-3zm4 0h2v3h-2v-3zM2 9h3v2H2V9zm0 4h3v2H2v-2zm17-4h3v2h-3V9zm0 4h3v2h-3v-2zM7 6h10a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1zm2 3v6h6V9H9z',
  },
  {
    name: 'database',
    category: 'technology',
    label: 'Database',
    keywords: 'sql storage data warehouse server',
    path: 'M12 3C7.58 3 4 4.34 4 6v12c0 1.66 3.58 3 8 3s8-1.34 8-3V6c0-1.66-3.58-3-8-3zm0 2c3.31 0 6 .9 6 1s-2.69 1-6 1-6-.9-6-1 2.69-1 6-1zm0 7c-3.31 0-6-.9-6-1V8.6c1.45.88 3.63 1.4 6 1.4s4.55-.52 6-1.4V11c0 .1-2.69 1-6 1zm0 7c-3.31 0-6-.9-6-1v-4.4c1.45.88 3.63 1.4 6 1.4s4.55-.52 6-1.4V18c0 .1-2.69 1-6 1z',
  },
  {
    name: 'laptop',
    category: 'technology',
    label: 'Laptop',
    keywords: 'computer device screen desktop code',
    path: 'M4 5h16a1 1 0 0 1 1 1v10H3V6a1 1 0 0 1 1-1zm1 2v7h14V7H5zm-4 11h22v2H1v-2z',
  },
  {
    name: 'code',
    category: 'technology',
    label: 'Code',
    keywords: 'developer engineering programming software api',
    path: 'M8.7 16.3L4.4 12l4.3-4.3-1.4-1.4L1.6 12l5.7 5.7 1.4-1.4zm6.6 0l4.3-4.3-4.3-4.3 1.4-1.4L22.4 12l-5.7 5.7-1.4-1.4zM13.5 4l-3 16h2l3-16h-2z',
  },
  {
    name: 'gear',
    category: 'technology',
    label: 'Settings Gear',
    keywords: 'config automation engine system workflow',
    path: 'M10 2h4l.6 2.5a7.5 7.5 0 0 1 2 .8l2.2-1.3 2.8 2.8-1.3 2.2c.3.6.6 1.3.8 2L24 11.6v.8L21.5 13a7.5 7.5 0 0 1-.8 2l1.3 2.2-2.8 2.8-2.2-1.3a7.5 7.5 0 0 1-2 .8L14 22h-4l-.6-2.5a7.5 7.5 0 0 1-2-.8l-2.2 1.3-2.8-2.8 1.3-2.2a7.5 7.5 0 0 1-.8-2L.4 12.4v-.8L2.9 11a7.5 7.5 0 0 1 .8-2L2.4 6.8 5.2 4l2.2 1.3a7.5 7.5 0 0 1 2-.8L10 2zm2 6.5a3.5 3.5 0 1 0 0 7 3.5 3.5 0 0 0 0-7z',
  },

  // Communication
  {
    name: 'chat',
    category: 'communication',
    label: 'Speech Bubble',
    keywords: 'message comment feedback talk discuss',
    path: 'M4 4h16a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H8l-5 4V6a2 2 0 0 1 2-2z',
  },
  {
    name: 'mail',
    category: 'communication',
    label: 'Mail',
    keywords: 'email inbox newsletter contact envelope',
    path: 'M3 5h18a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1zm9 7.2L4.5 7h15L12 12.2zM4 8.9V17h16V8.9l-8 5.6-8-5.6z',
  },
  {
    name: 'megaphone',
    category: 'communication',
    label: 'Announcement',
    keywords: 'marketing campaign broadcast speaker news',
    path: 'M19 4v14l-7-3H6v5H4v-5H3a2 2 0 0 1-2-2v-2a2 2 0 0 1 2-2h9l7-5zm2 4a4 4 0 0 1 0 6V8z',
  },
  {
    name: 'globe',
    category: 'communication',
    label: 'Globe',
    keywords: 'world international global internet web',
    path: 'M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2zm6.9 6h-3a15 15 0 0 0-1.4-3.6A8 8 0 0 1 18.9 8zM12 4.1c.9 1.2 1.6 2.5 2 3.9h-4c.4-1.4 1.1-2.7 2-3.9zM4.2 14a8 8 0 0 1 0-4h3.4a16 16 0 0 0 0 4H4.2zm.9 2h3a15 15 0 0 0 1.4 3.6A8 8 0 0 1 5.1 16zm3-8h-3a8 8 0 0 1 4.4-3.6A15 15 0 0 0 8.1 8zm3.9 11.9c-.9-1.2-1.6-2.5-2-3.9h4c-.4 1.4-1.1 2.7-2 3.9zm2.3-5.9H9.7a14 14 0 0 1 0-4h4.6a14 14 0 0 1 0 4zm.2 5.6a15 15 0 0 0 1.4-3.6h3a8 8 0 0 1-4.4 3.6zm1.9-5.6a16 16 0 0 0 0-4h3.4a8 8 0 0 1 0 4h-3.4z',
  },
  {
    name: 'bell',
    category: 'communication',
    label: 'Notification Bell',
    keywords: 'alert reminder alarm update',
    path: 'M12 2a7 7 0 0 0-7 7v4l-2 3h18l-2-3V9a7 7 0 0 0-7-7zm-2 17a2 2 0 0 0 4 0h-4z',
  },
  {
    name: 'share',
    category: 'communication',
    label: 'Network Share',
    keywords: 'connect nodes graph distribution',
    path: 'M18 16a3 3 0 0 0-2.4 1.2l-6.7-3.4a3 3 0 0 0 0-3.6l6.7-3.4A3 3 0 1 0 15 5a3 3 0 0 0 .1.8L8.4 9.2a3 3 0 1 0 0 5.6l6.7 3.4A3 3 0 1 0 18 16z',
  },

  // People
  {
    name: 'person',
    category: 'people',
    label: 'Person',
    keywords: 'user profile customer member human',
    path: 'M12 3a4.5 4.5 0 1 0 4.5 4.5A4.5 4.5 0 0 0 12 3zm0 11c-4.4 0-8 2.2-8 5v2h16v-2c0-2.8-3.6-5-8-5z',
  },
  {
    name: 'team',
    category: 'people',
    label: 'Team',
    keywords: 'group collaboration organization staff users',
    path: 'M9 5a3.5 3.5 0 1 0 3.5 3.5A3.5 3.5 0 0 0 9 5zm7 2a2.5 2.5 0 1 0 2.5 2.5A2.5 2.5 0 0 0 16 7zM9 14c-3.5 0-6 1.7-6 4v2h12v-2c0-2.3-2.5-4-6-4zm7.5.5c-.6 0-1.2.1-1.7.3 1.4 1 2.2 2.4 2.2 4.2v1h4v-1.5c0-2.2-2-4-4.5-4z',
  },
  {
    name: 'handshake',
    category: 'people',
    label: 'Partnership',
    keywords: 'deal agreement trust collaboration',
    path: 'M2 10l4-4h5l3 3h4l4 4-3 3-3-1-3 3-4-1-3-3-4-4zm7 1l2 2 3-3-2-2-3 3z',
  },
  {
    name: 'star',
    category: 'people',
    label: 'Star',
    keywords: 'favorite rating highlight featured quality',
    path: 'M12 2l3.1 6.3 6.9 1-5 4.9 1.2 6.8L12 17.8 5.8 21 7 14.2 2 9.3l6.9-1L12 2z',
  },
  {
    name: 'heart',
    category: 'people',
    label: 'Heart',
    keywords: 'care health wellness customer love',
    path: 'M12 21s-8.5-5.3-9.8-10.3C1.3 7.2 3.8 4 7.3 4c2 0 3.7 1.1 4.7 2.7C13 5.1 14.7 4 16.7 4c3.5 0 6 3.2 5.1 6.7C20.5 15.7 12 21 12 21z',
  },

  // Arrows
  {
    name: 'arrow_right',
    category: 'arrows',
    label: 'Arrow Right',
    keywords: 'next forward flow process step',
    path: 'M4 11h12.2l-4.6-4.6L13 5l7 7-7 7-1.4-1.4 4.6-4.6H4v-2z',
  },
  {
    name: 'arrow_up_right',
    category: 'arrows',
    label: 'Growth Arrow',
    keywords: 'increase trend upward scale',
    path: 'M7 7h10v10h-2v-6.6l-8.3 8.3-1.4-1.4L13.6 9H7V7z',
  },
  {
    name: 'cycle',
    category: 'arrows',
    label: 'Cycle Refresh',
    keywords: 'loop iterate agile continuous sync',
    path: 'M17.6 6.4A8 8 0 1 0 19.7 14h-2.1a6 6 0 1 1-1.4-6.2L13 11h7V4l-2.4 2.4z',
  },
  {
    name: 'swap',
    category: 'arrows',
    label: 'Compare Swap',
    keywords: 'exchange bidirectional transfer sync',
    path: 'M7 7h11.2l-2.6-2.6L17 3l5 5-5 5-1.4-1.4L18.2 9H7V7zm10 10H5.8l2.6 2.6L7 21l-5-5 5-5 1.4 1.4L5.8 15H17v2z',
  },
  {
    name: 'branch',
    category: 'arrows',
    label: 'Decision Branch',
    keywords: 'fork split workflow git path',
    path: 'M6 3a3 3 0 1 0 1 5.8V15a3 3 0 1 0 2 0v-2h5a3 3 0 0 0 3-3V8.8a3 3 0 1 0-2 0V10a1 1 0 0 1-1 1H9V8.8A3 3 0 0 0 6 3z',
  },

  // Office
  {
    name: 'document',
    category: 'office',
    label: 'Document',
    keywords: 'file page contract report spec',
    path: 'M6 2h8l6 6v13a1 1 0 0 1-1 1H6a1 1 0 0 1-1-1V3a1 1 0 0 1 1-1zm7 2v5h5l-5-5zM8 12h8v2H8v-2zm0 4h8v2H8v-2z',
  },
  {
    name: 'calendar',
    category: 'office',
    label: 'Calendar',
    keywords: 'schedule date timeline roadmap milestone',
    path: 'M6 2h2v2h8V2h2v2h2a1 1 0 0 1 1 1v16a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1h2V2zm-1 8v10h14V10H5zm2 2h3v3H7v-3zm5 0h3v3h-3v-3z',
  },
  {
    name: 'clock',
    category: 'office',
    label: 'Clock',
    keywords: 'time deadline duration speed timer',
    path: 'M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2zm0 2a8 8 0 1 1-8 8 8 8 0 0 1 8-8zm-1 3h2v5.4l3.5 2.1-1 1.7L11 13.5V7z',
  },
  {
    name: 'checklist',
    category: 'office',
    label: 'Checklist',
    keywords: 'tasks done verify audit complete',
    path: 'M4 5l2 2 4-4 1.4 1.4L6 9.8 2.6 6.4 4 5zm8 1h9v2h-9V6zM4 13l2 2 4-4 1.4 1.4L6 17.8 2.6 14.4 4 13zm8 1h9v2h-9v-2z',
  },
  {
    name: 'folder',
    category: 'office',
    label: 'Folder',
    keywords: 'archive directory project collection',
    path: 'M3 5a1 1 0 0 1 1-1h5l2 2h9a1 1 0 0 1 1 1v12a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V5z',
  },

  // Education
  {
    name: 'lightbulb',
    category: 'education',
    label: 'Idea Lightbulb',
    keywords: 'innovation insight concept brain tip',
    path: 'M12 2a7 7 0 0 0-4 12.7V17a1 1 0 0 0 1 1h6a1 1 0 0 0 1-1v-2.3A7 7 0 0 0 12 2zm-3 18h6v2H9v-2z',
  },
  {
    name: 'book',
    category: 'education',
    label: 'Book',
    keywords: 'learn study guide handbook knowledge',
    path: 'M4 4a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v16a2 2 0 0 1-2 2H6a2 2 0 0 1-2-2V4zm4 2v12h10V6H8z',
  },
  {
    name: 'graduation',
    category: 'education',
    label: 'Graduation Cap',
    keywords: 'training academy university degree course',
    path: 'M12 3L1 9l11 6 9-4.9V17h2V9L12 3zm-6 9.7V16c0 2.2 2.7 4 6 4s6-1.8 6-4v-3.3L12 16l-6-3.3z',
  },
  {
    name: 'compass',
    category: 'education',
    label: 'Compass',
    keywords: 'explore direction navigation strategy',
    path: 'M12 2a10 10 0 1 0 10 10A10 10 0 0 0 12 2zm0 2a8 8 0 1 1-8 8 8 8 0 0 1 8-8zm4.5 3.5l-2.3 6.8-6.7 2.2 2.2-6.7 6.8-2.3zM12 10.8a1.2 1.2 0 1 0 1.2 1.2 1.2 1.2 0 0 0-1.2-1.2z',
  },

  // Security
  {
    name: 'shield_check',
    category: 'security',
    label: 'Verified Shield',
    keywords: 'security compliance trust safe protect',
    path: 'M12 2l8 3v6c0 5.2-3.4 9.9-8 11-4.6-1.1-8-5.8-8-11V5l8-3zm-1 13l5-5-1.4-1.4L11 12.2l-1.6-1.6L8 12l3 3z',
  },
  {
    name: 'lock',
    category: 'security',
    label: 'Lock',
    keywords: 'privacy encryption password secure access',
    path: 'M12 2a5 5 0 0 0-5 5v3H5a1 1 0 0 0-1 1v10a1 1 0 0 0 1 1h14a1 1 0 0 0 1-1V11a1 1 0 0 0-1-1h-2V7a5 5 0 0 0-5-5zm-3 5a3 3 0 0 1 6 0v3H9V7zm3 7a2 2 0 1 1-2 2 2 2 0 0 1 2-2z',
  },
  {
    name: 'key',
    category: 'security',
    label: 'Key',
    keywords: 'token auth unlock credential',
    path: 'M7 14a5 5 0 1 1 4.9-6H22v4h-2v2h-2v-2h-6.1A5 5 0 0 1 7 14zm0-7a2 2 0 1 0 2 2 2 2 0 0 0-2-2z',
  },
  {
    name: 'warning',
    category: 'security',
    label: 'Risk Warning',
    keywords: 'alert issue risk caution attention',
    path: 'M12 2L1 21h22L12 2zm0 5l7.5 12h-15L12 7zm-1 4v4h2v-4h-2zm0 5v2h2v-2h-2z',
  },

  // Nature & Energy
  {
    name: 'leaf',
    category: 'nature',
    label: 'Leaf',
    keywords: 'sustainability green eco esg environment',
    path: 'M20 4C11 4 5 8 5 16c0 1.4.4 2.7 1 3.8l1.6-1.6C9.5 14 13 11 17 9c-3 3-6 6-8 10.6 1 .3 2 .4 3 .4 6 0 9-5 8-16z',
  },
  {
    name: 'bolt',
    category: 'nature',
    label: 'Lightning Bolt',
    keywords: 'energy power fast electric performance',
    path: 'M13 2L4 14h6l-1 8 9-12h-6l1-8z',
  },
  {
    name: 'sun',
    category: 'nature',
    label: 'Sun',
    keywords: 'solar bright light clean energy',
    path: 'M12 7a5 5 0 1 0 5 5 5 5 0 0 0-5-5zm-1-5h2v3h-2V2zm0 17h2v3h-2v-3zM2 11h3v2H2v-2zm17 0h3v2h-3v-2zM4.2 5.6l1.4-1.4 2.1 2.1-1.4 1.4-2.1-2.1zm12.1 12.1l1.4-1.4 2.1 2.1-1.4 1.4-2.1-2.1zM18.4 4.2l1.4 1.4-2.1 2.1-1.4-1.4 2.1-2.1zM6.3 16.3l1.4 1.4-2.1 2.1-1.4-1.4 2.1-2.1z',
  },
  {
    name: 'droplet',
    category: 'nature',
    label: 'Water Droplet',
    keywords: 'clean water liquid climate',
    path: 'M12 2.5C12 2.5 5 10 5 14.5a7 7 0 0 0 14 0C19 10 12 2.5 12 2.5z',
  },
]

/** Filter icons by query terms matching label, name, keywords, or category name. */
export function searchSlideIcons(
  icons: readonly SlideLibraryIcon[],
  query: string,
): SlideLibraryIcon[] {
  const terms = query.toLowerCase().trim().split(/\s+/).filter(Boolean)
  if (terms.length === 0) return [...icons]
  return icons.filter((icon) => {
    const words = `${icon.label} ${icon.name.replace(/_/g, ' ')} ${icon.keywords}`
      .toLowerCase()
      .split(/[\s-]+/)
    const cat = SLIDE_ICON_CATEGORY_NAMES[icon.category].toLowerCase()
    return terms.every((term) => words.some((word) => word.startsWith(term)) || cat.includes(term))
  })
}

/** Serialize a library icon into a standalone SVG string for insertion onto a slide. */
export function buildSlideIconSvg(
  icon: SlideLibraryIcon,
  sizePx = SLIDE_ICON_INSERT_PX,
  color = '#242424',
): string {
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${sizePx}" height="${sizePx}" ` +
    `viewBox="0 0 ${SLIDE_ICON_VIEW_BOX} ${SLIDE_ICON_VIEW_BOX}" fill="${color}">` +
    `<path d="${icon.path}"/></svg>`
  )
}

export interface SelectedSlideIconPayload {
  name: string
  label: string
  svg: string
}

export interface IconsDialogProps {
  /** Single-select mode (e.g. replacing an existing icon) */
  single?: boolean
  /** Called with the selected icon payloads (including standalone SVG strings) */
  onInsert: (icons: SelectedSlideIconPayload[]) => Promise<void> | void
  onClose: () => void
}

export function IconsDialog({ single, onInsert, onClose }: IconsDialogProps) {
  const { titleId, dialogProps } = useModalDialog(onClose)
  const { t } = useI18n()
  const [category, setCategory] = useState<SlideIconCategory>(SLIDE_ICON_CATEGORIES[0])
  const [query, setQuery] = useState('')
  const [picked, setPicked] = useState<string[]>([])
  const [inserting, setInserting] = useState(false)

  const searching = query.trim() !== ''
  const shown = useMemo(() => {
    return searching
      ? searchSlideIcons(SLIDE_ICONS, query)
      : SLIDE_ICONS.filter((icon) => icon.category === category)
  }, [searching, query, category])

  const toggle = (name: string) => {
    setPicked((cur) =>
      cur.includes(name) ? cur.filter((n) => n !== name) : single ? [name] : [...cur, name],
    )
  }

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault()
    if (picked.length === 0 || inserting) return
    const payloads: SelectedSlideIconPayload[] = picked
      .map((name) => SLIDE_ICONS.find((ic) => ic.name === name))
      .filter((ic): ic is SlideLibraryIcon => !!ic)
      .map((ic) => ({
        name: ic.name,
        label: ic.label,
        svg: buildSlideIconSvg(ic),
      }))
    if (payloads.length === 0) return
    setInserting(true)
    try {
      await onInsert(payloads)
    } finally {
      setInserting(false)
    }
  }

  return (
    <div className="modal-backdrop" onClick={() => !inserting && onClose()}>
      <div
        className="modal slides-icons-dialog"
        data-testid="slides-icons-dialog"
        {...dialogProps}
        onClick={(e) => e.stopPropagation()}
      >
        <form noValidate onSubmit={(e) => void handleSubmit(e)}>
          <h2 id={titleId}>Icons</h2>
          <input
            type="search"
            className="slides-icons-search"
            data-testid="slides-icons-search"
            value={query}
            autoFocus
            spellCheck={false}
            placeholder="Search icons…"
            aria-label="Search icons"
            onChange={(e) => setQuery(e.target.value)}
          />
          <div className="slides-icons-body">
            <SpringTrack
              className="slides-icons-categories"
              role="tablist"
              aria-orientation="vertical"
              activeKey={searching ? null : category}
              axis="y"
              preset="treeActive"
              hoverPreset="treeHover"
              keyAttr="data-category"
              itemSelector="button[role='tab']"
              skipSelector=".active"
              indicatorClassName="spring-active-cat"
              hoverClassName="spring-hover-cat"
              accentClassName="spring-accent-bar spring-accent-cat"
              accentInsetPx={5}
            >
              {SLIDE_ICON_CATEGORIES.map((id) => (
                <button
                  key={id}
                  type="button"
                  role="tab"
                  data-category={id}
                  aria-selected={!searching && id === category}
                  className={!searching && id === category ? 'active' : ''}
                  onClick={() => {
                    setCategory(id)
                    setQuery('')
                  }}
                >
                  {SLIDE_ICON_CATEGORY_NAMES[id]}
                </button>
              ))}
            </SpringTrack>
            <div
              className="slides-icons-grid"
              role="listbox"
              aria-multiselectable={!single}
              aria-label="Icons"
            >
              {shown.map((icon) => {
                const active = picked.includes(icon.name)
                return (
                  <button
                    key={icon.name}
                    type="button"
                    role="option"
                    data-icon={icon.name}
                    aria-selected={active}
                    aria-label={icon.label}
                    title={icon.label}
                    className={`slides-icons-cell${active ? ' active' : ''}`}
                    onClick={() => toggle(icon.name)}
                  >
                    <svg
                      viewBox={`0 0 ${SLIDE_ICON_VIEW_BOX} ${SLIDE_ICON_VIEW_BOX}`}
                      fill="currentColor"
                      aria-hidden="true"
                    >
                      <path d={icon.path} />
                    </svg>
                  </button>
                )
              })}
              {shown.length === 0 && (
                <div className="slides-icons-empty">No matching icons found</div>
              )}
            </div>
          </div>
          <div className="modal-actions">
            <span className="slides-icons-count">
              {picked.length > 0 ? `${picked.length} selected` : ''}
            </span>
            <button type="button" disabled={inserting} onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button
              type="submit"
              className="primary"
              data-testid="slides-icons-insert-btn"
              disabled={picked.length === 0 || inserting}
            >
              Insert
            </button>
          </div>
        </form>
      </div>
    </div>
  )
}
