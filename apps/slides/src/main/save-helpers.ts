import { join } from 'node:path'

/** Save As file-type filters supported by Slides (matching PowerPoint extensions). */
export const SLIDES_SAVE_AS_FILTERS: ReadonlyArray<{ name: string; extensions: string[] }> = [
  { name: 'PowerPoint Presentation', extensions: ['pptx'] },
  { name: 'PDF', extensions: ['pdf'] },
  { name: 'PowerPoint Template', extensions: ['potx'] },
  { name: 'PowerPoint Show', extensions: ['ppsx'] },
]

/** Localized numbered default title for a new untitled presentation (Office convention). */
export function numberedPresentationName(lang: string, index = 1): string {
  const n = Math.max(1, Math.floor(index))
  if (lang === 'zh-TW') return `\u7c21\u5831${n}`
  if (lang === 'zh' || lang.startsWith('zh-')) return `\u6f14\u793a\u6587\u7a3f${n}`
  return `Presentation${n}`
}

/**
 * Pick the first unused numbered presentation path in `dir`
 * (e.g. `Presentation1.pptx`, `Presentation2.pptx`, ...).
 */
export function pickNumberedUntitledPath(
  dir: string,
  lang: string,
  exists: (candidate: string) => boolean,
): string {
  for (let i = 1; i < 1000; i++) {
    const candidate = join(dir, `${numberedPresentationName(lang, i)}.pptx`)
    if (!exists(candidate)) return candidate
  }
  return join(dir, `${numberedPresentationName(lang, 1)}-${Date.now()}.pptx`)
}

/** Localized unsaved close confirmation message naming the presentation file. */
export function buildCloseUnsavedMessage(lang: string, displayName: string): string {
  if (lang === 'zh-TW') {
    return `\u662f\u5426\u5132\u5b58\u5c0d\u300c${displayName}\u300d\u7684\u8b8a\u66f4\uff1f`
  }
  if (lang === 'zh' || lang.startsWith('zh-')) {
    return `\u662f\u5426\u4fdd\u5b58\u5bf9\u201c${displayName}\u201d\u7684\u66f4\u6539\uff1f`
  }
  return `Do you want to save changes to \u201c${displayName}\u201d?`
}
