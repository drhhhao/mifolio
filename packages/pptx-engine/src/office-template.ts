/**
 * The parts of a new presentation: the current Office theme, a slide master with its five
 * placeholders and text styles, and the eleven standard layouts, so a deck made here behaves
 * in PowerPoint like one made there. Written from the structure PowerPoint itself produces
 * (16:9, 12192000 x 6858000 EMU); no Microsoft template file is shipped.
 */
const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PML = 'application/vnd.openxmlformats-officedocument.presentationml'

interface LocaleText {
  /** BCP 47 tag of text typed in this language */
  lang: string
  themeName: string
  layouts: readonly string[]
  title: string
  subtitle: string
  body: readonly [string, string, string, string, string]
  /** shape name stems, numbered as PowerPoint numbers them */
  names: {
    title: string
    subtitle: string
    text: string
    content: string
    picture: string
    vertTitle: string
    vertText: string
    date: string
    footer: string
    slideNumber: string
  }
}

const EN: LocaleText = {
  lang: 'en-US',
  themeName: 'Office Theme',
  layouts: [
    'Title Slide',
    'Title and Content',
    'Section Header',
    'Two Content',
    'Comparison',
    'Title Only',
    'Blank',
    'Content with Caption',
    'Picture with Caption',
    'Title and Vertical Text',
    'Vertical Title and Text',
  ],
  title: 'Click to edit Master title style',
  subtitle: 'Click to edit Master subtitle style',
  body: [
    'Click to edit Master text styles',
    'Second level',
    'Third level',
    'Fourth level',
    'Fifth level',
  ],
  names: {
    title: 'Title',
    subtitle: 'Subtitle',
    text: 'Text Placeholder',
    content: 'Content Placeholder',
    picture: 'Picture Placeholder',
    vertTitle: 'Vertical Title',
    vertText: 'Vertical Text Placeholder',
    date: 'Date Placeholder',
    footer: 'Footer Placeholder',
    slideNumber: 'Slide Number Placeholder',
  },
}

const ZH_CN: LocaleText = {
  lang: 'zh-CN',
  themeName: 'Office 主题',
  layouts: [
    '标题幻灯片',
    '标题和内容',
    '节标题',
    '两栏内容',
    '比较',
    '仅标题',
    '空白',
    '内容与标题',
    '图片与标题',
    '标题和竖排文字',
    '竖排标题与文本',
  ],
  title: '单击此处编辑母版标题样式',
  subtitle: '单击此处编辑母版副标题样式',
  body: ['单击此处编辑母版文本样式', '二级', '三级', '四级', '五级'],
  names: {
    title: '标题',
    subtitle: '副标题',
    text: '文本占位符',
    content: '内容占位符',
    picture: '图片占位符',
    vertTitle: '竖排标题',
    vertText: '竖排文字占位符',
    date: '日期占位符',
    footer: '页脚占位符',
    slideNumber: '灯片编号占位符',
  },
}

const ZH_TW: LocaleText = {
  lang: 'zh-TW',
  themeName: 'Office 佈景主題',
  layouts: [
    '標題投影片',
    '標題及內容',
    '章節標題',
    '兩項物件',
    '比對',
    '只有標題',
    '空白',
    '含標題的內容',
    '含標題的圖片',
    '標題及直排文字',
    '直排標題及文字',
  ],
  title: '按一下以編輯母片標題樣式',
  subtitle: '按一下以編輯母片副標題樣式',
  body: ['按一下以編輯母片文字樣式', '第二層', '第三層', '第四層', '第五層'],
  names: {
    title: '標題',
    subtitle: '副標題',
    text: '文字版面配置區',
    content: '內容版面配置區',
    picture: '圖片版面配置區',
    vertTitle: '直排標題',
    vertText: '直排文字版面配置區',
    date: '日期版面配置區',
    footer: '頁尾版面配置區',
    slideNumber: '投影片編號版面配置區',
  },
}

/** UI language code to the proofing tag of text typed in it */
const LANG_TAGS: Record<string, string> = {
  ar: 'ar-SA',
  cs: 'cs-CZ',
  de: 'de-DE',
  es: 'es-ES',
  fr: 'fr-FR',
  he: 'he-IL',
  hi: 'hi-IN',
  hu: 'hu-HU',
  id: 'id-ID',
  it: 'it-IT',
  ja: 'ja-JP',
  ko: 'ko-KR',
  ms: 'ms-MY',
  nl: 'nl-NL',
  pl: 'pl-PL',
  pt: 'pt-BR',
  ru: 'ru-RU',
  th: 'th-TH',
  tr: 'tr-TR',
  vi: 'vi-VN',
}

function localeText(lang: string): LocaleText {
  if (/^zh[-_](tw|hk|mo|hant)/i.test(lang)) return ZH_TW
  if (/^zh/i.test(lang)) return ZH_CN
  const code = lang.split(/[-_]/)[0]!.toLowerCase()
  return { ...EN, lang: LANG_TAGS[code] ?? EN.lang }
}

const langAttrs = (t: LocaleText): string =>
  t.lang === 'en-US' ? ' lang="en-US"' : ` lang="${t.lang}" altLang="en-US"`

// ── theme ──────────────────────────────────────────────────────────────

/** East Asian and complex-script faces of the theme fonts (major, minor) */
const SCRIPT_FONTS: ReadonlyArray<[string, string, string]> = [
  ['Jpan', '游ゴシック Light', '游ゴシック'],
  ['Hang', '맑은 고딕', '맑은 고딕'],
  ['Hans', '等线 Light', '等线'],
  ['Hant', '新細明體', '新細明體'],
  ['Arab', 'Times New Roman', 'Arial'],
  ['Hebr', 'Times New Roman', 'Arial'],
  ['Thai', 'Angsana New', 'Cordia New'],
  ['Deva', 'Mangal', 'Mangal'],
  ['Beng', 'Vrinda', 'Vrinda'],
  ['Taml', 'Latha', 'Latha'],
  ['Telu', 'Gautami', 'Gautami'],
  ['Viet', 'Times New Roman', 'Arial'],
]

function fontXml(tag: 'majorFont' | 'minorFont', latin: string): string {
  const at = tag === 'majorFont' ? 1 : 2
  const scripts = SCRIPT_FONTS.map((f) => `<a:font script="${f[0]}" typeface="${f[at]}"/>`).join('')
  // An empty <a:ea/> with per-script entries: a pinned East Asian family is unresolvable off
  // Windows and unreachable for the life of the file
  return `<a:${tag}><a:latin typeface="${latin}"/><a:ea typeface=""/><a:cs typeface=""/>${scripts}</a:${tag}>`
}

const PH_CLR = '<a:schemeClr val="phClr"/>'
const clr = (mods: Array<[string, number]>): string =>
  `<a:schemeClr val="phClr">${mods.map(([m, v]) => `<a:${m} val="${v}"/>`).join('')}</a:schemeClr>`
const grad = (stops: Array<[number, Array<[string, number]>]>): string =>
  '<a:gradFill rotWithShape="1"><a:gsLst>' +
  stops.map(([pos, mods]) => `<a:gs pos="${pos}">${clr(mods)}</a:gs>`).join('') +
  '</a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'

function formatSchemeXml(): string {
  const fills =
    `<a:solidFill>${PH_CLR}</a:solidFill>` +
    grad([
      [
        0,
        [
          ['lumMod', 110000],
          ['satMod', 105000],
          ['tint', 67000],
        ],
      ],
      [
        50000,
        [
          ['lumMod', 105000],
          ['satMod', 103000],
          ['tint', 73000],
        ],
      ],
      [
        100000,
        [
          ['lumMod', 105000],
          ['satMod', 109000],
          ['tint', 81000],
        ],
      ],
    ]) +
    grad([
      [
        0,
        [
          ['satMod', 103000],
          ['lumMod', 102000],
          ['tint', 94000],
        ],
      ],
      [
        50000,
        [
          ['satMod', 110000],
          ['lumMod', 100000],
          ['shade', 100000],
        ],
      ],
      [
        100000,
        [
          ['lumMod', 99000],
          ['satMod', 120000],
          ['shade', 78000],
        ],
      ],
    ])
  const lines = [12700, 19050, 25400]
    .map(
      (w) =>
        `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill>${PH_CLR}</a:solidFill>` +
        '<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>',
    )
    .join('')
  const flat = '<a:effectStyle><a:effectLst/></a:effectStyle>'
  const effects =
    flat +
    flat +
    '<a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0">' +
    '<a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle>'
  const backgrounds =
    `<a:solidFill>${PH_CLR}</a:solidFill>` +
    `<a:solidFill>${clr([
      ['tint', 95000],
      ['satMod', 170000],
    ])}</a:solidFill>` +
    grad([
      [
        0,
        [
          ['tint', 93000],
          ['satMod', 150000],
          ['shade', 98000],
          ['lumMod', 102000],
        ],
      ],
      [
        50000,
        [
          ['tint', 98000],
          ['satMod', 130000],
          ['shade', 90000],
          ['lumMod', 103000],
        ],
      ],
      [
        100000,
        [
          ['shade', 63000],
          ['satMod', 120000],
        ],
      ],
    ])
  return (
    '<a:fmtScheme name="Office">' +
    `<a:fillStyleLst>${fills}</a:fillStyleLst><a:lnStyleLst>${lines}</a:lnStyleLst>` +
    `<a:effectStyleLst>${effects}</a:effectStyleLst><a:bgFillStyleLst>${backgrounds}</a:bgFillStyleLst>` +
    '</a:fmtScheme>'
  )
}

/** The current Office colors */
const COLORS: ReadonlyArray<[string, string]> = [
  ['dk2', '0E2841'],
  ['lt2', 'E8E8E8'],
  ['accent1', '156082'],
  ['accent2', 'E97132'],
  ['accent3', '196B24'],
  ['accent4', '0F9ED5'],
  ['accent5', 'A02B93'],
  ['accent6', '4EA72E'],
  ['hlink', '467886'],
  ['folHlink', '96607D'],
]

function themeXml(t: LocaleText): string {
  // Chinese Office themes its Latin text with DengXian; the others use Aptos
  const chinese = t === ZH_CN
  const colors = COLORS.map(([slot, v]) => `<a:${slot}><a:srgbClr val="${v}"/></a:${slot}>`).join(
    '',
  )
  return (
    XMLDECL +
    `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${t.themeName}">` +
    '<a:themeElements><a:clrScheme name="Office">' +
    '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>' +
    '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>' +
    colors +
    '</a:clrScheme><a:fontScheme name="Office">' +
    fontXml('majorFont', chinese ? '等线 Light' : 'Aptos Display') +
    fontXml('minorFont', chinese ? '等线' : 'Aptos') +
    '</a:fontScheme>' +
    formatSchemeXml() +
    '</a:themeElements></a:theme>'
  )
}

// ── shapes ─────────────────────────────────────────────────────────────

type Rect = [number, number, number, number]

const SPTREE_HEAD =
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'

const xfrm = ([x, y, cx, cy]: Rect): string =>
  `<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`

interface Ph {
  name: keyof LocaleText['names']
  /** attributes of <p:ph> */
  ph: string
  /** own geometry; absent = the master's */
  at?: Rect
  bodyPr?: string
  lstStyle?: string
  /** the paragraphs shown on the master or layout */
  text: 'title' | 'subtitle' | 'body' | 'first' | 'empty' | 'date' | 'slideNumber'
}

function paragraphs(t: LocaleText, kind: Ph['text']): string {
  const rPr = `<a:rPr${langAttrs(t)}/>`
  const end = `<a:endParaRPr${langAttrs(t)}/>`
  const run = (text: string) => `<a:r>${rPr}<a:t>${text}</a:t></a:r>`
  switch (kind) {
    case 'title':
      return `<a:p>${run(t.title)}</a:p>`
    case 'subtitle':
      return `<a:p>${run(t.subtitle)}</a:p>`
    case 'first':
      return `<a:p><a:pPr lvl="0"/>${run(t.body[0])}</a:p>`
    case 'body':
      return t.body.map((s, i) => `<a:p><a:pPr lvl="${i}"/>${run(s)}</a:p>`).join('')
    case 'date':
      return `<a:p><a:fld id="{4A4F1E52-7C0B-4B7A-9D61-6A1B1E0E2F11}" type="datetimeFigureOut">${rPr}<a:t>${new Date().toISOString().slice(0, 10)}</a:t></a:fld>${end}</a:p>`
    case 'slideNumber':
      return `<a:p><a:fld id="{9C2D7B3A-52E4-4F0E-8E7A-3B0B6C5D4A22}" type="slidenum">${rPr}<a:t>‹#›</a:t></a:fld>${end}</a:p>`
    default:
      return `<a:p>${end}</a:p>`
  }
}

function phSp(t: LocaleText, ph: Ph, id: number, geometry = ''): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${t.names[ph.name]} ${id - 1}"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph.ph}/></p:nvPr></p:nvSpPr>` +
    `<p:spPr>${ph.at ? xfrm(ph.at) : ''}${geometry}</p:spPr>` +
    `<p:txBody>${ph.bodyPr ?? '<a:bodyPr/>'}${ph.lstStyle ?? '<a:lstStyle/>'}` +
    `${paragraphs(t, ph.text)}</p:txBody></p:sp>`
  )
}

// ── master ─────────────────────────────────────────────────────────────

const INSETS = 'vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"'
const TINTED =
  '<a:solidFill><a:schemeClr val="tx1"><a:tint val="82000"/></a:schemeClr></a:solidFill>'
const smallStyle = (algn: string): string =>
  `<a:lstStyle><a:lvl1pPr algn="${algn}"><a:defRPr sz="1200">${TINTED}</a:defRPr></a:lvl1pPr></a:lstStyle>`

const MASTER_PHS: readonly Ph[] = [
  {
    name: 'title',
    ph: 'type="title"',
    at: [838200, 365125, 10515600, 1325563],
    bodyPr: `<a:bodyPr ${INSETS} anchor="ctr"><a:normAutofit/></a:bodyPr>`,
    text: 'title',
  },
  {
    name: 'text',
    ph: 'type="body" idx="1"',
    at: [838200, 1825625, 10515600, 4351338],
    bodyPr: `<a:bodyPr ${INSETS}><a:normAutofit/></a:bodyPr>`,
    text: 'body',
  },
  {
    name: 'date',
    ph: 'type="dt" sz="half" idx="2"',
    at: [838200, 6356350, 2743200, 365125],
    bodyPr: `<a:bodyPr ${INSETS} anchor="ctr"/>`,
    lstStyle: smallStyle('l'),
    text: 'date',
  },
  {
    name: 'footer',
    ph: 'type="ftr" sz="quarter" idx="3"',
    at: [4038600, 6356350, 4114800, 365125],
    bodyPr: `<a:bodyPr ${INSETS} anchor="ctr"/>`,
    lstStyle: smallStyle('ctr'),
    text: 'empty',
  },
  {
    name: 'slideNumber',
    ph: 'type="sldNum" sz="quarter" idx="4"',
    at: [8610600, 6356350, 2743200, 365125],
    bodyPr: `<a:bodyPr ${INSETS} anchor="ctr"/>`,
    lstStyle: smallStyle('r'),
    text: 'slideNumber',
  },
]

const LEVEL_COMMON =
  'algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"'
const faces = (kind: 'mj' | 'mn'): string =>
  `<a:latin typeface="+${kind}-lt"/><a:ea typeface="+${kind}-ea"/><a:cs typeface="+${kind}-cs"/>`
const defRPr = (sz: number, kind: 'mj' | 'mn'): string =>
  `<a:defRPr sz="${sz}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>${faces(kind)}</a:defRPr>`

/** The nine plain levels of text outside placeholders */
function plainLevels(t: LocaleText): string {
  let out = `<a:defPPr><a:defRPr lang="${t.lang}"/></a:defPPr>`
  for (let i = 0; i < 9; i++) {
    out += `<a:lvl${i + 1}pPr marL="${i * 457200}" ${LEVEL_COMMON}>${defRPr(1800, 'mn')}</a:lvl${i + 1}pPr>`
  }
  return out
}

function textStylesXml(t: LocaleText): string {
  const title =
    `<a:lvl1pPr ${LEVEL_COMMON}><a:lnSpc><a:spcPct val="90000"/></a:lnSpc>` +
    `<a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/>${defRPr(4400, 'mj')}</a:lvl1pPr>`
  const sizes = [2800, 2400, 2000, 1800, 1800, 1800, 1800, 1800, 1800]
  const body = sizes
    .map(
      (sz, i) =>
        `<a:lvl${i + 1}pPr marL="${228600 + i * 457200}" indent="-228600" ${LEVEL_COMMON}>` +
        `<a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="${i ? 500 : 1000}"/></a:spcBef>` +
        '<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>' +
        `<a:buChar char="•"/>${defRPr(sz, 'mn')}</a:lvl${i + 1}pPr>`,
    )
    .join('')
  return (
    `<p:txStyles><p:titleStyle>${title}</p:titleStyle><p:bodyStyle>${body}</p:bodyStyle>` +
    `<p:otherStyle>${plainLevels(t)}</p:otherStyle></p:txStyles>`
  )
}

function masterXml(t: LocaleText): string {
  const shapes = MASTER_PHS.map((ph, i) =>
    phSp(t, ph, i + 2, '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'),
  ).join('')
  const layoutIds = LAYOUTS.map(
    (_l, i) => `<p:sldLayoutId id="${2147483649 + i}" r:id="rId${i + 1}"/>`,
  ).join('')
  return (
    XMLDECL +
    `<p:sldMaster ${NS}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>` +
    `<p:spTree>${SPTREE_HEAD}${shapes}</p:spTree></p:cSld>` +
    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
    `<p:sldLayoutIdLst>${layoutIds}</p:sldLayoutIdLst>${textStylesXml(t)}</p:sldMaster>`
  )
}

// ── layouts ────────────────────────────────────────────────────────────

interface Layout {
  type: string
  phs: readonly Ph[]
}

/** Levels without bullet or hang (subtitles, captions), sized per level */
function bareLevels(sizes: number[], algn = '', extra = '', fill = ''): string {
  const levels = Array.from({ length: 9 }, (_, i) => {
    const sz = sizes[Math.min(i, sizes.length - 1)]!
    return (
      `<a:lvl${i + 1}pPr marL="${i * 457200}" indent="0"${algn}><a:buNone/>` +
      `<a:defRPr sz="${sz}"${extra}>${fill}</a:defRPr></a:lvl${i + 1}pPr>`
    )
  })
  return `<a:lstStyle>${levels.join('')}</a:lstStyle>`
}

const oneLevel = (sz: number, algn = ''): string =>
  `<a:lstStyle><a:lvl1pPr${algn}><a:defRPr sz="${sz}"/></a:lvl1pPr></a:lstStyle>`
const BOTTOM = '<a:bodyPr anchor="b"/>'
const VERTICAL = '<a:bodyPr vert="eaVert"/>'
const TITLE: Ph = { name: 'title', ph: 'type="title"', text: 'title' }

const captionTitle: Ph = {
  name: 'title',
  ph: 'type="title"',
  at: [839788, 457200, 3932237, 1600200],
  bodyPr: BOTTOM,
  lstStyle: oneLevel(3200),
  text: 'title',
}
const captionText: Ph = {
  name: 'text',
  ph: 'type="body" sz="half" idx="2"',
  at: [839788, 2057400, 3932237, 3811588],
  lstStyle: bareLevels([1600, 1400, 1200, 1000]),
  text: 'first',
}
const comparisonHeading = (idx: string, at: Rect): Ph => ({
  name: 'text',
  ph: idx,
  at,
  bodyPr: BOTTOM,
  lstStyle: bareLevels([2400, 2000, 1800, 1600], '', ' b="1"'),
  text: 'first',
})

/** In PowerPoint's order; the date, footer and slide number placeholders are added to each */
const LAYOUTS: readonly Layout[] = [
  {
    type: 'title',
    phs: [
      {
        name: 'title',
        ph: 'type="ctrTitle"',
        at: [1524000, 1122363, 9144000, 2387600],
        bodyPr: BOTTOM,
        lstStyle: oneLevel(6000, ' algn="ctr"'),
        text: 'title',
      },
      {
        name: 'subtitle',
        ph: 'type="subTitle" idx="1"',
        at: [1524000, 3602038, 9144000, 1655762],
        lstStyle: bareLevels([2400, 2000, 1800, 1600], ' algn="ctr"'),
        text: 'subtitle',
      },
    ],
  },
  { type: 'obj', phs: [TITLE, { name: 'content', ph: 'idx="1"', text: 'body' }] },
  {
    type: 'secHead',
    phs: [
      {
        name: 'title',
        ph: 'type="title"',
        at: [831850, 1709738, 10515600, 2852737],
        bodyPr: BOTTOM,
        lstStyle: oneLevel(6000),
        text: 'title',
      },
      {
        name: 'text',
        ph: 'type="body" idx="1"',
        at: [831850, 4589463, 10515600, 1500187],
        lstStyle: bareLevels([2400, 2000, 1800, 1600], '', '', TINTED),
        text: 'first',
      },
    ],
  },
  {
    type: 'twoObj',
    phs: [
      TITLE,
      {
        name: 'content',
        ph: 'sz="half" idx="1"',
        at: [838200, 1825625, 5181600, 4351338],
        text: 'body',
      },
      {
        name: 'content',
        ph: 'sz="half" idx="2"',
        at: [6172200, 1825625, 5181600, 4351338],
        text: 'body',
      },
    ],
  },
  {
    type: 'twoTxTwoObj',
    phs: [
      { ...TITLE, at: [839788, 365125, 10515600, 1325563] },
      comparisonHeading('type="body" idx="1"', [839788, 1681163, 5157787, 823912]),
      {
        name: 'content',
        ph: 'sz="half" idx="2"',
        at: [839788, 2505075, 5157787, 3684588],
        text: 'body',
      },
      comparisonHeading('type="body" sz="quarter" idx="3"', [6172200, 1681163, 5183188, 823912]),
      {
        name: 'content',
        ph: 'sz="quarter" idx="4"',
        at: [6172200, 2505075, 5183188, 3684588],
        text: 'body',
      },
    ],
  },
  { type: 'titleOnly', phs: [TITLE] },
  { type: 'blank', phs: [] },
  {
    type: 'objTx',
    phs: [
      captionTitle,
      {
        name: 'content',
        ph: 'idx="1"',
        at: [5183188, 987425, 6172200, 4873625],
        lstStyle:
          '<a:lstStyle>' +
          [3200, 2800, 2400, 2000, 2000, 2000, 2000, 2000, 2000]
            .map((sz, i) => `<a:lvl${i + 1}pPr><a:defRPr sz="${sz}"/></a:lvl${i + 1}pPr>`)
            .join('') +
          '</a:lstStyle>',
        text: 'body',
      },
      captionText,
    ],
  },
  {
    type: 'picTx',
    phs: [
      captionTitle,
      {
        name: 'picture',
        ph: 'type="pic" idx="1"',
        at: [5183188, 987425, 6172200, 4873625],
        lstStyle: bareLevels([3200, 2800, 2400, 2000]),
        text: 'empty',
      },
      captionText,
    ],
  },
  {
    type: 'vertTx',
    phs: [
      TITLE,
      { name: 'vertText', ph: 'type="body" orient="vert" idx="1"', bodyPr: VERTICAL, text: 'body' },
    ],
  },
  {
    type: 'vertTitleAndTx',
    phs: [
      {
        name: 'vertTitle',
        ph: 'type="title" orient="vert"',
        at: [8724900, 365125, 2628900, 5811838],
        bodyPr: VERTICAL,
        text: 'title',
      },
      {
        name: 'vertText',
        ph: 'type="body" orient="vert" idx="1"',
        at: [838200, 365125, 7734300, 5811838],
        bodyPr: VERTICAL,
        text: 'body',
      },
    ],
  },
]

const FOOTER_PHS: readonly Ph[] = [
  { name: 'date', ph: 'type="dt" sz="half" idx="10"', text: 'date' },
  { name: 'footer', ph: 'type="ftr" sz="quarter" idx="11"', text: 'empty' },
  { name: 'slideNumber', ph: 'type="sldNum" sz="quarter" idx="12"', text: 'slideNumber' },
]

function layoutXml(t: LocaleText, index: number): string {
  const layout = LAYOUTS[index]!
  const shapes = [...layout.phs, ...FOOTER_PHS].map((ph, i) => phSp(t, ph, i + 2)).join('')
  return (
    XMLDECL +
    `<p:sldLayout ${NS} type="${layout.type}" preserve="1">` +
    `<p:cSld name="${t.layouts[index]}"><p:spTree>${SPTREE_HEAD}${shapes}</p:spTree></p:cSld>` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>'
  )
}

// ── package ────────────────────────────────────────────────────────────

/** An empty placeholder of a new slide: everything is inherited from the layout */
function emptySlidePh(name: string, ph: string, id: number, t: LocaleText): string {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name} ${id - 1}"/>` +
    `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr>` +
    `<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr${langAttrs(t)}/></a:p></p:txBody></p:sp>`
  )
}

function firstSlideXml(t: LocaleText, title: boolean): string {
  const shapes = title
    ? emptySlidePh(t.names.title, 'type="ctrTitle"', 2, t) +
      emptySlidePh(t.names.subtitle, 'type="subTitle" idx="1"', 3, t)
    : ''
  return (
    XMLDECL +
    `<p:sld ${NS}><p:cSld><p:spTree>${SPTREE_HEAD}${shapes}</p:spTree></p:cSld>` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
  )
}

const rels = (list: Array<[string, string]>): string =>
  XMLDECL +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
  list
    .map(
      ([type, target], i) =>
        `<Relationship Id="rId${i + 1}" Type="${REL}/${type}" Target="${target}"/>`,
    )
    .join('') +
  '</Relationships>'

/** Every part of a new 16:9 presentation, by zip path */
export function officeTemplateParts(
  lang: string,
  firstSlide: 'title' | 'blank',
): Array<[string, string]> {
  const t = localeText(lang)
  const override = (part: string, type: string) =>
    `<Override PartName="/${part}" ContentType="${type}"/>`
  const layoutPaths = LAYOUTS.map((_l, i) => `ppt/slideLayouts/slideLayout${i + 1}.xml`)
  const contentTypes =
    XMLDECL +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    override('ppt/presentation.xml', `${PML}.presentation.main+xml`) +
    override('ppt/slideMasters/slideMaster1.xml', `${PML}.slideMaster+xml`) +
    layoutPaths.map((p) => override(p, `${PML}.slideLayout+xml`)).join('') +
    override('ppt/slides/slide1.xml', `${PML}.slide+xml`) +
    override('ppt/theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml') +
    '</Types>'
  const presentation =
    XMLDECL +
    `<p:presentation ${NS} saveSubsetFonts="1">` +
    '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
    '<p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>' +
    '<p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/>' +
    `<p:defaultTextStyle>${plainLevels(t)}</p:defaultTextStyle>` +
    '</p:presentation>'
  const parts: Array<[string, string]> = [
    ['[Content_Types].xml', contentTypes],
    ['_rels/.rels', rels([['officeDocument', 'ppt/presentation.xml']])],
    ['ppt/presentation.xml', presentation],
    [
      'ppt/_rels/presentation.xml.rels',
      rels([
        ['slideMaster', 'slideMasters/slideMaster1.xml'],
        ['slide', 'slides/slide1.xml'],
        ['theme', 'theme/theme1.xml'],
      ]),
    ],
    ['ppt/slides/slide1.xml', firstSlideXml(t, firstSlide === 'title')],
    [
      'ppt/slides/_rels/slide1.xml.rels',
      rels([['slideLayout', `../slideLayouts/slideLayout${firstSlide === 'title' ? 1 : 7}.xml`]]),
    ],
    ['ppt/slideMasters/slideMaster1.xml', masterXml(t)],
    [
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      rels([
        ...LAYOUTS.map((_l, i): [string, string] => [
          'slideLayout',
          `../slideLayouts/slideLayout${i + 1}.xml`,
        ]),
        ['theme', '../theme/theme1.xml'],
      ]),
    ],
    ['ppt/theme/theme1.xml', themeXml(t)],
  ]
  layoutPaths.forEach((path, i) => {
    parts.push([path, layoutXml(t, i)])
    parts.push([
      `ppt/slideLayouts/_rels/slideLayout${i + 1}.xml.rels`,
      rels([['slideMaster', '../slideMasters/slideMaster1.xml']]),
    ])
  })
  return parts
}
