/**
 * Audio/video layer during a show: DOM players stacked over video/audio nodes, those
 * inside groups included, each where its groups put it.
 * In the editor media only has poster frames; a show must be able to play, or decks
 * with video are crippled. Playback is driven two ways, like PowerPoint:
 * - media animations (Play / Pause / Stop in the click sequence) arrive as `commands`
 *   from the animation player and are applied in order as the cursor reaches them;
 * - a click on the media itself toggles play/pause ("When Clicked On"); inside a group a
 *   click only ever starts it.
 * Also honors PowerPoint media playback options: Trim (start/end), Fade In/Out volume
 * ramps, Volume, Loop Until Stopped, Hide During Show, Play Full Screen (video),
 * Rewind After Playing, and Play Across Slides (persistent element surviving slide changes).
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { PictureRenderNode, RenderSlide } from '@genoffice/pptx-render'
import type { MediaCommand, MediaCommandKind } from '../animation-play'
import { mediaOnSlide } from '../group-members'
import type { MediaStartMode, MediaVolumeLevel } from './RibbonMediaTab'

export interface MediaPlaybackOptions {
  start?: MediaStartMode
  playAcrossSlides?: boolean
  loop?: boolean
  hideDuringShow?: boolean
  fullScreen?: boolean
  rewindAfterPlaying?: boolean
  volume?: MediaVolumeLevel | number
  trimStartMs?: number
  trimEndMs?: number | null
  fadeInMs?: number
  fadeOutMs?: number
}

const clamp01 = (v: number): number => Math.min(1, Math.max(0, Number.isFinite(v) ? v : 0))

/** Convert a named volume level or numeric gain into [0, 1]. */
export function volumeGainOf(volume: MediaPlaybackOptions['volume']): number {
  if (typeof volume === 'number') return clamp01(volume)
  switch (volume) {
    case 'mute':
      return 0
    case 'low':
      return 0.25
    case 'medium':
      return 0.6
    case 'high':
    default:
      return 1
  }
}

/**
 * Compute effective playback volume [0, 1] at `currentTimeSec` honoring base volume,
 * trim bounds (`trimStartMs` / `trimEndMs`), and linear Fade In / Fade Out ramps.
 */
export function computeMediaVolumeAtTime(
  currentTimeSec: number,
  durationSec: number,
  opts?: MediaPlaybackOptions,
): number {
  const base = volumeGainOf(opts?.volume)
  if (base <= 0) return 0
  const startSec = Math.max(0, (opts?.trimStartMs ?? 0) / 1000)
  const rawEndSec =
    opts?.trimEndMs != null
      ? Math.max(startSec, opts.trimEndMs / 1000)
      : Number.isFinite(durationSec) && durationSec > 0
        ? durationSec
        : Number.POSITIVE_INFINITY
  const fadeInSec = Math.max(0, (opts?.fadeInMs ?? 0) / 1000)
  const fadeOutSec = Math.max(0, (opts?.fadeOutMs ?? 0) / 1000)

  let env = 1
  if (fadeInSec > 0 && currentTimeSec < startSec + fadeInSec) {
    env = Math.min(env, clamp01((currentTimeSec - startSec) / fadeInSec))
  }
  if (fadeOutSec > 0 && Number.isFinite(rawEndSec) && currentTimeSec > rawEndSec - fadeOutSec) {
    env = Math.min(env, clamp01((rawEndSec - currentTimeSec) / fadeOutSec))
  }
  return clamp01(base * env)
}

export function isPlayAcrossSlides(opts?: MediaPlaybackOptions): boolean {
  return !!opts && (opts.playAcrossSlides === true || opts.start === 'acrossSlides')
}

interface PersistentMediaEntry {
  el: HTMLMediaElement
  kind: 'audio' | 'video'
  opts: MediaPlaybackOptions
  detachController: () => void
}

/** Persistent media instances kept alive across slide transitions when Play Across Slides is enabled. */
const acrossSlidesRegistry = new Map<string, PersistentMediaEntry>()

/** Stop and release every persistent cross-slide media player (called when the show ends or exits). */
export function stopAllAcrossSlidesMedia(): void {
  for (const entry of acrossSlidesRegistry.values()) {
    entry.detachController()
    try {
      entry.el.pause()
      entry.el.currentTime = 0
    } catch {
      // ignore detached element errors
    }
  }
  acrossSlidesRegistry.clear()
}

/** Snapshot keys currently active in the cross-slide media registry (useful for diagnostics/tests). */
export function activeAcrossSlidesKeys(): string[] {
  return [...acrossSlidesRegistry.keys()]
}

/** Attach trim, fade in/out, volume, loop, and rewind enforcement to an HTMLMediaElement. */
function attachPlaybackController(
  el: HTMLMediaElement,
  opts: MediaPlaybackOptions,
  muted: boolean,
): () => void {
  let rafId = 0
  let disposed = false
  const trimStartSec = Math.max(0, (opts.trimStartMs ?? 0) / 1000)
  const trimEndSec = opts.trimEndMs != null ? Math.max(trimStartSec, opts.trimEndMs / 1000) : null

  const applyVolume = () => {
    if (muted || opts.volume === 'mute') {
      el.muted = true
      el.volume = 0
      return
    }
    el.muted = false
    const dur = Number.isFinite(el.duration) ? el.duration : Number.POSITIVE_INFINITY
    el.volume = computeMediaVolumeAtTime(el.currentTime, dur, opts)
  }

  const checkBounds = () => {
    if (disposed) return
    if (trimStartSec > 0 && el.currentTime < trimStartSec - 0.05) {
      el.currentTime = trimStartSec
    }
    if (trimEndSec != null && el.currentTime >= trimEndSec) {
      if (opts.loop) {
        el.currentTime = trimStartSec
        if (el.paused) void el.play().catch(() => {})
      } else {
        el.pause()
        if (opts.rewindAfterPlaying) el.currentTime = trimStartSec
      }
    }
    applyVolume()
  }

  const tick = () => {
    if (disposed || el.paused) {
      rafId = 0
      return
    }
    checkBounds()
    rafId = requestAnimationFrame(tick)
  }

  const onPlay = () => {
    if (trimStartSec > 0 && el.currentTime < trimStartSec) {
      el.currentTime = trimStartSec
    }
    if (trimEndSec != null && el.currentTime >= trimEndSec) {
      el.currentTime = trimStartSec
    }
    applyVolume()
    if (!rafId) rafId = requestAnimationFrame(tick)
  }

  const onPause = () => {
    if (rafId) {
      cancelAnimationFrame(rafId)
      rafId = 0
    }
  }

  const onEnded = () => {
    onPause()
    if (opts.loop) {
      el.currentTime = trimStartSec
      void el.play().catch(() => {})
    } else if (opts.rewindAfterPlaying) {
      el.currentTime = trimStartSec
    }
  }

  const onLoadedMeta = () => {
    if (trimStartSec > 0 && el.currentTime < trimStartSec) {
      try {
        el.currentTime = trimStartSec
      } catch {
        // ignore seek errors before buffered
      }
    }
    applyVolume()
  }

  // Native loop only when no custom trim bounds need to be honored
  el.loop = !!opts.loop && trimStartSec === 0 && trimEndSec == null
  applyVolume()

  el.addEventListener('play', onPlay)
  el.addEventListener('pause', onPause)
  el.addEventListener('timeupdate', checkBounds)
  el.addEventListener('ended', onEnded)
  el.addEventListener('loadedmetadata', onLoadedMeta)
  if (!el.paused) rafId = requestAnimationFrame(tick)

  return () => {
    disposed = true
    if (rafId) cancelAnimationFrame(rafId)
    el.removeEventListener('play', onPlay)
    el.removeEventListener('pause', onPause)
    el.removeEventListener('timeupdate', checkBounds)
    el.removeEventListener('ended', onEnded)
    el.removeEventListener('loadedmetadata', onLoadedMeta)
  }
}

function playbackForNode(
  node: PictureRenderNode,
  playbackById?: Readonly<Record<string, MediaPlaybackOptions>>,
): MediaPlaybackOptions {
  const fromProp = playbackById?.[node.sourceId]
  const fromNode = (node.media as { playback?: MediaPlaybackOptions } | undefined)?.playback
  return fromProp ? { ...fromNode, ...fromProp } : { ...fromNode }
}

export function ShowMediaLayer({
  slide,
  slideIndex,
  width,
  commands,
  triggerSounds,
  epoch,
  mediaBase,
  muted = false,
  interactive = true,
  hiddenIds,
  calledIds,
  playbackById,
}: {
  slide: RenderSlide
  slideIndex: number
  width: number
  commands: MediaCommand[]
  /** The sounds effects on a trigger have started, in order (see AnimPlayer.triggerSounds) */
  triggerSounds?: string[]
  /** Player load/seek generation: the applied cursor is re-based on mediaBase when it changes */
  epoch: number
  /** Commands the player's load/seek already counts as fired (see AnimPlayer.mediaBase) */
  mediaBase: number
  /** Presenter's own preview: plays in sync but silent (the audience window carries the sound) */
  muted?: boolean
  /** false = clicks fall through (presenter stage keeps its ink tools) */
  interactive?: boolean
  /** Media that play without anything on screen (a recorded narration) */
  hiddenIds?: ReadonlySet<string>
  /**
   * Media the slide's timing has a Play, Pause or Stop for. Inside a group only these take
   * a click, as in PowerPoint, where grouping a video takes its effects away.
   */
  calledIds?: ReadonlySet<string>
  /** Optional per-element media playback configuration (trim, fade, volume, loop, fullScreen, playAcrossSlides) */
  playbackById?: Readonly<Record<string, MediaPlaybackOptions>>
}) {
  const k = width / slide.widthPx
  const nodes = useMemo(() => mediaOnSlide(slide.nodes), [slide.nodes])
  const topLevel = useMemo(() => new Set(slide.nodes.map((n) => n.sourceId)), [slide.nodes])
  const [urls, setUrls] = useState<Record<string, { kind: 'video' | 'audio'; dataUrl: string }>>({})
  const [fetchedPlayback, setFetchedPlayback] = useState<Record<string, MediaPlaybackOptions>>({})
  const effectivePlaybackById = playbackById ?? fetchedPlayback
  const [playing, setPlaying] = useState<Record<string, boolean>>({})
  const els = useRef(new Map<string, HTMLMediaElement>())
  const controllers = useRef(new Map<string, () => void>())
  const autoStarted = useRef(new Set<string>())

  useEffect(() => {
    let cancelled = false
    setUrls({})
    setFetchedPlayback({})
    setPlaying({})
    autoStarted.current.clear()
    for (const n of nodes) {
      void window.slidesApi.getMediaData(slideIndex, n.sourceId).then((d) => {
        if (!cancelled && d) setUrls((u) => ({ ...u, [n.sourceId]: d }))
      })
      if (playbackById === undefined && typeof window.slidesApi?.getMediaPlayback === 'function') {
        void window.slidesApi
          .getMediaPlayback(slideIndex, n.sourceId)
          .then((pb) => {
            if (!cancelled && pb) setFetchedPlayback((p) => ({ ...p, [n.sourceId]: pb }))
          })
          .catch(() => {})
      }
    }
    return () => {
      cancelled = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [slideIndex])

  // Manage persistent across-slides media elements & auto-start media once URLs arrive
  useEffect(() => {
    for (const n of nodes) {
      const media = urls[n.sourceId]
      if (!media) continue
      const opts = playbackForNode(n, effectivePlaybackById)
      const across = isPlayAcrossSlides(opts)
      const persistKey = `${slideIndex}:${n.sourceId}`

      if (across) {
        let entry = acrossSlidesRegistry.get(persistKey)
        if (!entry) {
          const el =
            media.kind === 'video'
              ? document.createElement('video')
              : document.createElement('audio')
          el.src = media.dataUrl
          el.muted = muted
          if (media.kind === 'video') (el as HTMLVideoElement).playsInline = true
          const detachController = attachPlaybackController(el, opts, muted)
          entry = { el, kind: media.kind, opts, detachController }
          acrossSlidesRegistry.set(persistKey, entry)
        } else {
          // Re-sync controller when options or muted state update
          entry.detachController()
          entry.opts = opts
          entry.detachController = attachPlaybackController(entry.el, opts, muted)
        }
        els.current.set(n.sourceId, entry.el)
        setPlaying((p) => ({ ...p, [n.sourceId]: !entry!.el.paused }))
        if (!autoStarted.current.has(n.sourceId)) {
          autoStarted.current.add(n.sourceId)
          if (entry.el.paused) {
            runMediaCommand(entry.el, 'mediaPlay', opts)
            setPlaying((p) => ({ ...p, [n.sourceId]: true }))
          }
        }
        continue
      }

      const domEl = els.current.get(n.sourceId)
      if (!domEl) continue
      controllers.current.get(n.sourceId)?.()
      controllers.current.set(n.sourceId, attachPlaybackController(domEl, opts, muted))

      if (opts.start === 'auto' && !autoStarted.current.has(n.sourceId)) {
        autoStarted.current.add(n.sourceId)
        runMediaCommand(domEl, 'mediaPlay', opts)
      }
    }
    return () => {
      for (const detach of controllers.current.values()) detach()
      controllers.current.clear()
    }
  }, [nodes, urls, effectivePlaybackById, muted, slideIndex])

  // Apply the commands not seen yet, in order; a command whose element has not mounted
  // (media bytes still loading) blocks the tail until the URL arrives. A load/seek re-bases
  // the cursor on what the player counts as already fired (never below it, so a page landed
  // on in its played state stays silent; never above what was applied, so the audience's
  // per-cursor seeks keep firing the steps reached since). Callers key the layer per slide.
  const applied = useRef(0)
  const seenEpoch = useRef<number | null>(null)
  const sounds = useRef({
    urls: new Map<string, Promise<string | null>>(),
    live: new Set<HTMLAudioElement>(),
    gone: false,
  })
  useEffect(() => {
    const s = sounds.current
    s.gone = false
    return () => {
      s.gone = true
      for (const a of s.live) a.pause()
      s.live.clear()
    }
  }, [])
  const playSound = useCallback(
    (rId: string): void => {
      const s = sounds.current
      const url = s.urls.get(rId) ?? window.slidesApi.getEffectSoundUrl(slideIndex, rId)
      s.urls.set(rId, url)
      void url.then((src) => {
        if (!src || s.gone) return
        const audio = new Audio(src)
        s.live.add(audio)
        audio.onended = () => s.live.delete(audio)
        void audio.play().catch(() => s.live.delete(audio))
      })
    },
    [slideIndex],
  )
  useEffect(() => {
    if (seenEpoch.current !== epoch) {
      seenEpoch.current = epoch
      applied.current = Math.max(Math.min(applied.current, commands.length), mediaBase)
    }
    while (applied.current < commands.length) {
      const c = commands[applied.current]!
      if (c.effect === 'sound') {
        // the presenter's own preview is silent, as its media are
        if (!muted) playSound(c.sound)
        applied.current++
        continue
      }
      const el = els.current.get(c.sourceId)
      if (!el) {
        if (!nodes.some((n) => n.sourceId === c.sourceId)) {
          applied.current++
          continue
        }
        return
      }
      const node = nodes.find((n) => n.sourceId === c.sourceId)
      const opts = node ? playbackForNode(node, effectivePlaybackById) : undefined
      runMediaCommand(el, c.effect, opts)
      applied.current++
    }
  }, [commands, epoch, mediaBase, urls, nodes, muted, playSound, effectivePlaybackById])

  // what the list held before this slide's layer was there belongs to the slide before
  const heard = useRef<number | null>(null)
  useEffect(() => {
    const list = triggerSounds ?? []
    heard.current = heard.current == null ? list.length : Math.min(heard.current, list.length)
    while (heard.current < list.length) {
      if (!muted) playSound(list[heard.current]!)
      heard.current++
    }
  }, [triggerSounds, muted, playSound])

  if (!nodes.length) return null
  const toggle = (el: HTMLMediaElement | null, grouped: boolean, opts?: MediaPlaybackOptions) => {
    if (!el) return
    if (el.paused) {
      const trimStartSec = Math.max(0, (opts?.trimStartMs ?? 0) / 1000)
      if (trimStartSec > 0 && el.currentTime < trimStartSec) el.currentTime = trimStartSec
      void el.play().catch(() => {})
    } else if (!grouped) {
      el.pause()
    }
  }
  const ref = (id: string) => (el: HTMLMediaElement | null) => {
    if (el) els.current.set(id, el)
    else els.current.delete(id)
  }
  return (
    <>
      {nodes.map((n) => {
        const media = urls[n.sourceId]
        if (!media) return null
        const opts = playbackForNode(n, effectivePlaybackById)
        const across = isPlayAcrossSlides(opts)
        const { box } = n
        const grouped = !topLevel.has(n.sourceId)
        const clickable = interactive && (!grouped || !!calledIds?.has(n.sourceId))
        const turn = box.rotationDeg ? `rotate(${box.rotationDeg}deg)` : ''
        const flip =
          box.flipH || box.flipV ? `scale(${box.flipH ? -1 : 1}, ${box.flipV ? -1 : 1})` : ''
        const isPlaying = !!playing[n.sourceId]
        const fullScreenActive = media.kind === 'video' && !!opts.fullScreen && isPlaying
        const style: React.CSSProperties = fullScreenActive
          ? {
              position: 'absolute',
              left: 0,
              top: 0,
              width: '100%',
              height: '100%',
              zIndex: 5,
              objectFit: 'contain',
              cursor: clickable ? 'pointer' : undefined,
              pointerEvents: clickable ? undefined : 'none',
            }
          : {
              position: 'absolute',
              left: box.x * k,
              top: box.y * k,
              width: box.w * k,
              height: box.h * k,
              transform: turn || undefined,
              cursor: clickable ? 'pointer' : undefined,
              pointerEvents: clickable ? undefined : 'none',
            }
        const onPlay = () => setPlaying((p) => ({ ...p, [n.sourceId]: true }))
        const onPause = () => setPlaying((p) => ({ ...p, [n.sourceId]: false }))

        if (across) {
          // Persistent across-slides player lives in acrossSlidesRegistry so slide transitions never unmount it
          if (hiddenIds?.has(n.sourceId) || opts.hideDuringShow) return null
          return (
            <div
              key={n.sourceId}
              style={{ ...style, display: 'flex', alignItems: 'center', justifyContent: 'center' }}
              onClick={(e) => {
                e.stopPropagation()
                const live = els.current.get(n.sourceId) ?? null
                toggle(live, grouped, opts)
                if (live) setPlaying((p) => ({ ...p, [n.sourceId]: !live.paused }))
              }}
            >
              {!grouped && (
                <span
                  style={{
                    fontSize: Math.min(box.w, box.h) * k * 0.4,
                    lineHeight: 1,
                    opacity: 0.85,
                  }}
                >
                  {isPlaying ? '\u23F8' : '\u25B6'}
                </span>
              )}
            </div>
          )
        }

        if (media.kind === 'video') {
          if (opts.hideDuringShow && !isPlaying) {
            return (
              <video
                key={n.sourceId}
                ref={ref(n.sourceId)}
                src={media.dataUrl}
                style={{ ...style, opacity: 0, pointerEvents: 'none' }}
                playsInline
                muted={muted || opts.volume === 'mute'}
                onPlay={onPlay}
                onPause={onPause}
              />
            )
          }
          return (
            <video
              key={n.sourceId}
              ref={ref(n.sourceId)}
              src={media.dataUrl}
              style={
                fullScreenActive
                  ? style
                  : { ...style, transform: `${turn} ${flip}`.trim() || undefined }
              }
              playsInline
              muted={muted || opts.volume === 'mute'}
              onClick={(e) => {
                e.stopPropagation()
                toggle(e.currentTarget, grouped, opts)
              }}
              onPlay={onPlay}
              onPause={onPause}
            />
          )
        }
        if (hiddenIds?.has(n.sourceId) || opts.hideDuringShow) {
          return (
            <audio
              key={n.sourceId}
              ref={ref(n.sourceId)}
              src={media.dataUrl}
              muted={muted || opts.volume === 'mute'}
              onPlay={onPlay}
              onPause={onPause}
            />
          )
        }
        // Audio: the poster frame is drawn by the canvas; overlay a transparent click layer + play badge
        return (
          <div
            key={n.sourceId}
            style={{ ...style, display: 'flex', alignItems: 'center', justifyContent: 'center' }}
            onClick={(e) => {
              e.stopPropagation()
              toggle(els.current.get(n.sourceId) ?? null, grouped, opts)
            }}
          >
            <audio
              ref={ref(n.sourceId)}
              src={media.dataUrl}
              muted={muted || opts.volume === 'mute'}
              onPlay={onPlay}
              onPause={onPause}
            />
            {/* PowerPoint shows no playback control on media inside a group */}
            {!grouped && (
              <span
                style={{
                  fontSize: Math.min(box.w, box.h) * k * 0.4,
                  lineHeight: 1,
                  opacity: 0.85,
                }}
              >
                {isPlaying ? '\u23F8' : '\u25B6'}
              </span>
            )}
          </div>
        )
      })}
    </>
  )
}

/** OOXML media call semantics: playFrom(trimStart) restarts, togglePause flips, stop rewinds. */
export function runMediaCommand(
  el: HTMLMediaElement,
  effect: MediaCommandKind,
  opts?: MediaPlaybackOptions,
): void {
  const startSec = Math.max(0, (opts?.trimStartMs ?? 0) / 1000)
  switch (effect) {
    case 'mediaPlay':
      el.currentTime = startSec
      void el.play().catch(() => {})
      break
    case 'mediaPause':
      if (el.paused) void el.play().catch(() => {})
      else el.pause()
      break
    case 'mediaStop':
      el.pause()
      el.currentTime = startSec
      break
  }
}
