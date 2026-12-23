/**
 * Blank presentation template — starting point for the start screen's
 * "AI generate / New blank" actions. The parts themselves (current Office theme, master and
 * the eleven standard layouts) are in office-template.ts; once parsed by openPptx the deck
 * goes through exactly the same edit/save pipeline as opening a real file.
 */
import JSZip from 'jszip'
import { officeTemplateParts } from './office-template'

const XMLDECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

const EMPTY_SPTREE =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree>'

/** Minimal blank slide XML (empty spTree); insertBlankSlide also uses it as new slide content. */
export const BLANK_SLIDE_XML =
  XMLDECL +
  `<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">` +
  `<p:cSld>${EMPTY_SPTREE}</p:cSld>` +
  '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'

export interface BlankPptxOptions {
  /** UI language: theme fonts, layout names, prompt texts and proofing tags follow it */
  lang?: string
  /**
   * 'title' opens on a Title Slide with its placeholders, as File > New does in PowerPoint;
   * 'blank' (the default) on an empty slide, for callers that build the content themselves
   */
  firstSlide?: 'title' | 'blank'
}

/** Generate the bytes of a new presentation (16:9, one slide). */
export async function createBlankPptx(options: BlankPptxOptions = {}): Promise<Uint8Array> {
  const zip = new JSZip()
  for (const [path, xml] of officeTemplateParts(
    options.lang ?? 'en',
    options.firstSlide ?? 'blank',
  ))
    zip.file(path, xml)
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
