/**
 * Export as Video: plays the show offline — every visible slide for its time, transitions,
 * animation steps run back to back, embedded videos playing live frames, and slide narration,
 * embedded audio/video tracks, and transition sounds mixed into stereo 48 kHz AAC — and
 * encodes the frames into an MP4 next to the deck. Progress and cancellation flow through
 * the dialog.
 */
import type { PictureRenderNode, RenderSlide } from '@genoffice/pptx-render'
import { buildSteps, computeNodeStates } from '../animation-play'
import { mediaOnSlide } from '../group-members'
import type { FrameRenderer } from './frames'
import { AUDIO_SAMPLE_RATE, EncoderUnsupportedError, Mp4Writer, type StereoPcm } from './encoder'
import {
  animCursorAt,
  buildTimeline,
  segmentAt,
  totalDurationMs,
  type SlideInput,
  type SlideSegment,
} from './timeline'
import { drawTransition, WHOLE_PAGE } from './transitions'

export const VIDEO_FPS = 30

export type VideoExportHeight = 2160 | 1080 | 720

export interface VideoExportOptions {
  /** Output height (4K 2160p, Full HD 1080p, or HD 720p); the width follows the slide aspect */
  height: VideoExportHeight
  defaultSlideMs: number
  useTimings: boolean
}

export type VideoExportResult =
  | { ok: true; path: string }
  | { ok: false; cancelled: true }
  | { ok: false; cancelled?: false; unsupported?: boolean; error: string }

export interface AudioMixTrack {
  pcm: StereoPcm
  /** Sample offset relative to the start of the output buffer (may be negative for carry-over tracks) */
  offsetSamples: number
  gain?: number
  loop?: boolean
}

interface AudioBufferLike {
  numberOfChannels: number
  length: number
  getChannelData(channel: number): Float32Array
}

interface EmbeddedVideoPlayer {
  node: PictureRenderNode
  video: HTMLVideoElement
  durationSec: number
}

interface TransitionSoundClip {
  kind: 'play' | 'stop'
  pcm?: StereoPcm
  loop: boolean
}

/** Convert a decoded AudioBuffer (mono or stereo+) into a stereo StereoPcm pair. */
export function toStereoPcm(audio: AudioBufferLike): StereoPcm {
  const len = audio.length
  const left = new Float32Array(len)
  const right = new Float32Array(len)
  if (audio.numberOfChannels <= 0 || len === 0) return { left, right }
  const ch0 = audio.getChannelData(0)
  left.set(ch0.subarray(0, len))
  if (audio.numberOfChannels >= 2) {
    const ch1 = audio.getChannelData(1)
    right.set(ch1.subarray(0, len))
  } else {
    right.set(ch0.subarray(0, len))
  }
  return { left, right }
}

/** Mix multiple stereo tracks (narration, embedded audio/video, transition sounds) into one stereo buffer. */
export function mixStereoTracks(length: number, tracks: readonly AudioMixTrack[]): StereoPcm {
  const safeLen = Math.max(0, Math.round(length))
  const left = new Float32Array(safeLen)
  const right = new Float32Array(safeLen)
  if (safeLen === 0 || tracks.length === 0) return { left, right }

  for (const track of tracks) {
    const srcLen = Math.min(track.pcm.left.length, track.pcm.right.length)
    if (srcLen === 0) continue
    const gain = track.gain ?? 1
    if (gain === 0) continue

    const startOut = Math.max(0, track.offsetSamples)
    if (startOut >= safeLen) continue

    if (track.loop) {
      for (let outIdx = startOut; outIdx < safeLen; outIdx++) {
        const rel = outIdx - track.offsetSamples
        const srcIdx = ((rel % srcLen) + srcLen) % srcLen
        left[outIdx] = left[outIdx]! + track.pcm.left[srcIdx]! * gain
        right[outIdx] = right[outIdx]! + track.pcm.right[srcIdx]! * gain
      }
    } else {
      const srcStart = Math.max(0, -track.offsetSamples)
      const count = Math.min(srcLen - srcStart, safeLen - startOut)
      for (let k = 0; k < count; k++) {
        left[startOut + k] = left[startOut + k]! + track.pcm.left[srcStart + k]! * gain
        right[startOut + k] = right[startOut + k]! + track.pcm.right[srcStart + k]! * gain
      }
    }
  }

  // Clamp summed stereo samples to [-1, 1] to prevent hard wrap distortion
  for (let i = 0; i < safeLen; i++) {
    if (left[i]! > 1) left[i] = 1
    else if (left[i]! < -1) left[i] = -1
    if (right[i]! > 1) right[i] = 1
    else if (right[i]! < -1) right[i] = -1
  }
  return { left, right }
}

function concatStereo(parts: readonly StereoPcm[]): StereoPcm | null {
  if (!parts.length) return null
  const total = parts.reduce((n, p) => n + Math.min(p.left.length, p.right.length), 0)
  const left = new Float32Array(total)
  const right = new Float32Array(total)
  let at = 0
  for (const p of parts) {
    const len = Math.min(p.left.length, p.right.length)
    left.set(p.left.subarray(0, len), at)
    right.set(p.right.subarray(0, len), at)
    at += len
  }
  return { left, right }
}

/** Decode a data: URL (audio or video-with-audio) into stereo 48 kHz PCM. */
async function decodeDataUrlAudio(dataUrl: string): Promise<StereoPcm | null> {
  // The CSP keeps fetch() off data: URLs; an external link has no bytes to decode
  const b64 = dataUrl.startsWith('data:') ? dataUrl.split(',', 2)[1] : undefined
  if (!b64) return null
  try {
    const bytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))
    const probe = new OfflineAudioContext(2, 1, AUDIO_SAMPLE_RATE)
    const decoded = await probe.decodeAudioData(bytes.buffer)
    return toStereoPcm(decoded)
  } catch {
    // An undecodable clip or video without an audio stream exports as silence
    return null
  }
}

/** A slide's recorded narration clips, decoded and resampled to stereo 48 kHz, laid end to end. */
async function loadNarration(slideIndex: number, ids: string[]): Promise<StereoPcm | null> {
  const parts: StereoPcm[] = []
  for (const id of ids) {
    const media = await window.slidesApi.getMediaData(slideIndex, id).catch(() => null)
    if (!media || media.kind !== 'audio') continue
    const pcm = await decodeDataUrlAudio(media.dataUrl)
    if (pcm) parts.push(pcm)
  }
  return concatStereo(parts)
}

/** Load an offscreen `<video>` element ready for deterministic frame seeking. */
async function loadVideoElement(
  dataUrl: string,
): Promise<{ video: HTMLVideoElement; durationSec: number } | null> {
  if (typeof document === 'undefined' || !dataUrl) return null
  const video = document.createElement('video')
  video.muted = true
  video.playsInline = true
  video.preload = 'auto'
  video.src = dataUrl

  const loaded = await new Promise<boolean>((resolve) => {
    const timer = window.setTimeout(() => resolve(false), 5000)
    const done = (ok: boolean) => {
      window.clearTimeout(timer)
      video.removeEventListener('loadeddata', onReady)
      video.removeEventListener('error', onErr)
      resolve(ok)
    }
    const onReady = () => done(true)
    const onErr = () => done(false)
    if (video.readyState >= 2) {
      done(true)
      return
    }
    video.addEventListener('loadeddata', onReady, { once: true })
    video.addEventListener('error', onErr, { once: true })
    video.load()
  })

  if (!loaded || video.videoWidth <= 0 || video.videoHeight <= 0) {
    video.removeAttribute('src')
    video.load()
    return null
  }
  const durationSec = Number.isFinite(video.duration) && video.duration > 0 ? video.duration : 0
  return { video, durationSec }
}

/** Seek an offscreen `<video>` to `targetSec` and wait for its decoded frame. */
async function seekVideoElement(video: HTMLVideoElement, targetSec: number): Promise<void> {
  const clamped =
    Number.isFinite(video.duration) && video.duration > 0
      ? Math.min(Math.max(0, targetSec), Math.max(0, video.duration - 0.001))
      : Math.max(0, targetSec)
  if (Math.abs(video.currentTime - clamped) <= 0.005) return
  await new Promise<void>((resolve) => {
    const timer = window.setTimeout(() => {
      video.removeEventListener('seeked', onSeeked)
      resolve()
    }, 500)
    const onSeeked = () => {
      window.clearTimeout(timer)
      resolve()
    }
    video.addEventListener('seeked', onSeeked, { once: true })
    video.currentTime = clamped
  })
}

/** Composite live embedded `<video>` frames on top of the rendered slide frame. */
function drawEmbeddedVideoFrame(
  ctx: CanvasRenderingContext2D,
  video: HTMLVideoElement,
  node: PictureRenderNode,
  scaleX: number,
  scaleY: number,
): void {
  const { box } = node
  const x = box.x * scaleX
  const y = box.y * scaleY
  const w = box.w * scaleX
  const h = box.h * scaleY
  const cx = x + w / 2
  const cy = y + h / 2
  ctx.save()
  ctx.translate(cx, cy)
  if (box.rotationDeg) ctx.rotate((box.rotationDeg * Math.PI) / 180)
  if (box.flipH || box.flipV) ctx.scale(box.flipH ? -1 : 1, box.flipV ? -1 : 1)
  ctx.drawImage(video, -w / 2, -h / 2, w, h)
  ctx.restore()
}

/** Even output size at the requested height (720p / 1080p / 4K 2160p), keeping the slide aspect. */
export function outputSize(
  slide: Pick<RenderSlide, 'widthPx' | 'heightPx'>,
  height: number,
): { width: number; height: number } {
  const width = Math.round(((slide.widthPx / slide.heightPx) * height) / 2) * 2
  return { width, height }
}

export async function exportVideo(
  input: {
    slides: RenderSlide[]
    images: Map<string, HTMLImageElement>
    path: string
  },
  opts: VideoExportOptions,
  onProgress: (fraction: number) => void,
  signal: AbortSignal,
): Promise<VideoExportResult> {
  const visible = input.slides.map((s, i) => ({ slide: s, i })).filter((e) => !e.slide.hidden)
  if (!visible.length) return { ok: false, error: 'no slides' }
  const cancelled = (): VideoExportResult => ({ ok: false, cancelled: true })

  let writer: Mp4Writer | undefined
  let frames: FrameRenderer | undefined
  const liveVideos: HTMLVideoElement[] = []
  try {
    const prefetch = await Promise.all(
      visible.map(async ({ slide, i }) => {
        const [transition, anims, timing, keys] = await Promise.all([
          window.slidesApi.getTransition(i),
          window.slidesApi.getAnimations(i),
          window.slidesApi.getShowTiming(i),
          window.slidesApi.getShapeKeys(i),
        ])
        const narration =
          opts.useTimings && timing.narrationIds.length
            ? await loadNarration(i, timing.narrationIds)
            : null

        // Decode embedded audio & video media tracks (excluding recorded narration clips already loaded)
        const narrationSet = new Set(timing.narrationIds)
        const mediaNodes = mediaOnSlide(slide.nodes).filter((n) => !narrationSet.has(n.sourceId))
        const embeddedAudios: StereoPcm[] = []
        const embeddedVideos: EmbeddedVideoPlayer[] = []
        for (const node of mediaNodes) {
          const media = await window.slidesApi.getMediaData(i, node.sourceId).catch(() => null)
          if (!media) continue
          const decoded = await decodeDataUrlAudio(media.dataUrl)
          if (decoded) embeddedAudios.push(decoded)
          if (media.kind === 'video') {
            const loaded = await loadVideoElement(media.dataUrl)
            if (loaded) {
              liveVideos.push(loaded.video)
              embeddedVideos.push({ node, video: loaded.video, durationSec: loaded.durationSec })
            }
          }
        }

        // Decode slide transition sound (if configured on this slide)
        let transitionSound: TransitionSoundClip | null = null
        if (timing.sound?.kind === 'stop') {
          transitionSound = { kind: 'stop', loop: false }
        } else if (timing.sound?.kind === 'file') {
          const url = await window.slidesApi.getTransitionSoundUrl(i).catch(() => null)
          const pcm = url ? await decodeDataUrlAudio(url) : null
          if (pcm) {
            transitionSound = { kind: 'play', pcm, loop: !!timing.sound.loop }
          }
        }

        return {
          transition,
          anims,
          timing,
          keys,
          narration,
          embeddedAudios,
          embeddedVideos,
          transitionSound,
        }
      }),
    )
    if (signal.aborted) return cancelled()

    const shown: RenderSlide[] = visible.map(({ slide }, k) => {
      const hide = new Set(prefetch[k]!.timing.narrationIds)
      return hide.size
        ? { ...slide, nodes: slide.nodes.filter((n) => !hide.has(n.sourceId)) }
        : slide
    })
    const inputs: SlideInput[] = visible.map((_, k) => {
      const p = prefetch[k]!
      const narrationMs = p.narration ? (p.narration.left.length / AUDIO_SAMPLE_RATE) * 1000 : 0
      return {
        index: k,
        transition: p.transition,
        ...(p.timing.transition ? { transitionOptions: p.timing.transition } : {}),
        advanceMs: p.timing.advanceMs,
        narrationMs,
        steps: buildSteps(p.anims.filter((a) => a.effect !== 'motionPath' || !!a.motionPath)),
      }
    })
    const segments = buildTimeline(inputs, opts)
    const totalMs = totalDurationMs(segments)
    const totalFrames = Math.max(1, Math.round((totalMs / 1000) * VIDEO_FPS))
    const hasAudio = prefetch.some(
      (p) =>
        p.narration != null ||
        p.embeddedAudios.length > 0 ||
        (p.transitionSound?.kind === 'play' && p.transitionSound.pcm != null),
    )

    const first = shown[0]!
    const size = outputSize(first, opts.height)
    const scaleX = size.width / first.widthPx
    const scaleY = size.height / first.heightPx
    const mp4 = await Mp4Writer.create({
      path: input.path,
      ...size,
      fps: VIDEO_FPS,
      audio: hasAudio,
      audioChannels: 2,
    })
    writer = mp4
    // Loaded on demand: the Konva stages pull react-konva into every importer of file-actions otherwise
    const { FrameRenderer } = await import('./frames')
    const renderer = new FrameRenderer(size.width, size.height, input.images)
    frames = renderer
    const compose = document.createElement('canvas')
    compose.width = size.width
    compose.height = size.height
    const cctx = compose.getContext('2d')!
    const black = document.createElement('canvas')
    black.width = size.width
    black.height = size.height
    black.getContext('2d')!.fillRect(0, 0, size.width, size.height)

    /** Resting frames of each slide by animation cursor, so a static hold renders once. */
    const restCache = new Map<string, HTMLCanvasElement>()
    const restFrame = (seg: SlideSegment, played: number): HTMLCanvasElement => {
      const key = `${seg.index}:${played}`
      let c = restCache.get(key)
      if (!c) {
        const states = computeNodeStates(seg.steps, played, null, first.heightPx, first.widthPx)
        c = renderer.slideFrame(shown[seg.index]!, states)
        // Only the entering and the fully played frames are revisited (transitions, holds)
        if (restCache.size > 8) restCache.delete(restCache.keys().next().value!)
        restCache.set(key, c)
      }
      return c
    }
    /** Last frame of the previous segment: the page the transition leaves. */
    type Parts = ReturnType<FrameRenderer['slideParts']>
    let heldFor: { index: number; from: Parts; to: Parts } | null = null
    /** Both pages of a Dynamic Content transition with background and content apart; made once per transition. */
    const heldParts = (prev: SlideSegment, seg: SlideSegment): { from: Parts; to: Parts } => {
      if (heldFor?.index !== seg.index) {
        const parts = (s: SlideSegment, played: number): Parts =>
          renderer.slideParts(
            shown[s.index]!,
            computeNodeStates(s.steps, played, null, first.heightPx, first.widthPx),
          )
        heldFor = { index: seg.index, from: parts(prev, prev.steps.length), to: parts(seg, 0) }
      }
      return heldFor
    }

    const leavingFrame = (seg: SlideSegment): HTMLCanvasElement => {
      const prev = segments[seg.index - 1]
      if (!prev) return black
      return restFrame(prev, prev.steps.length)
    }

    // Active transition sound persists across slides until another sound or Stop Previous Sound
    let activeTransSound: { pcm: StereoPcm; loop: boolean; startSample: number } | null = null
    const audioFed = new Set<number>()
    const feedAudio = async (seg: SlideSegment) => {
      if (!mp4.hasAudio || audioFed.has(seg.index)) return
      audioFed.add(seg.index)
      // Each segment contributes exactly its length so the tracks never drift apart
      const segStartSample = Math.round(mp4.audioSeconds * AUDIO_SAMPLE_RATE)
      const want = Math.round(((seg.startMs + seg.durationMs) / 1000) * AUDIO_SAMPLE_RATE)
      const segSamples = Math.max(0, want - segStartSample)
      const p = prefetch[seg.index]!
      const tracks: AudioMixTrack[] = []
      const postTransitionOffset = Math.round((seg.transitionMs / 1000) * AUDIO_SAMPLE_RATE)

      if (p.narration) {
        tracks.push({ pcm: p.narration, offsetSamples: postTransitionOffset })
      }
      for (const embedded of p.embeddedAudios) {
        tracks.push({ pcm: embedded, offsetSamples: postTransitionOffset })
      }
      if (p.transitionSound?.kind === 'stop') {
        activeTransSound = null
      } else if (p.transitionSound?.kind === 'play' && p.transitionSound.pcm) {
        activeTransSound = {
          pcm: p.transitionSound.pcm,
          loop: p.transitionSound.loop,
          startSample: segStartSample,
        }
      }
      if (activeTransSound) {
        const relOffset = activeTransSound.startSample - segStartSample
        tracks.push({
          pcm: activeTransSound.pcm,
          offsetSamples: relOffset,
          loop: activeTransSound.loop,
        })
      }

      const mixed = mixStereoTracks(segSamples, tracks)
      await mp4.addAudio(mixed)
    }

    for (let f = 0; f < totalFrames; f++) {
      if (signal.aborted) {
        await mp4.abort()
        return cancelled()
      }
      const tMs = (f * 1000) / VIDEO_FPS
      const seg = segmentAt(segments, tMs)!
      await feedAudio(seg)
      const tRel = tMs - seg.startMs
      let frame: HTMLCanvasElement
      if (seg.transition && tRel < seg.transitionMs) {
        const u = tRel / seg.transitionMs
        const prevSeg = segments[seg.index - 1]
        if (seg.transition === 'morph' && prevSeg) {
          const from = prefetch[prevSeg.index]!
          const to = prefetch[seg.index]!
          frame = renderer.morphFrame(
            shown[prevSeg.index]!,
            shown[seg.index]!,
            from.keys,
            to.keys,
            u,
            seg.variant,
          )
        } else {
          const kind = seg.transition === 'morph' ? 'fade' : seg.transition
          const held = prevSeg && WHOLE_PAGE.includes(kind) ? heldParts(prevSeg, seg) : null
          if (held) {
            drawTransition(
              cctx,
              held.from.content,
              held.to.content,
              kind,
              u,
              size.width,
              size.height,
              seg.variant,
              { prev: held.from.backdrop, next: held.to.backdrop },
            )
          } else {
            drawTransition(
              cctx,
              leavingFrame(seg),
              restFrame(seg, 0),
              kind,
              u,
              size.width,
              size.height,
              seg.variant,
            )
          }
          frame = compose
        }
      } else {
        const cursor = animCursorAt(seg, tRel)
        const baseFrame =
          cursor.activeMs == null
            ? restFrame(seg, cursor.played)
            : renderer.slideFrame(
                shown[seg.index]!,
                computeNodeStates(
                  seg.steps,
                  cursor.played,
                  cursor.activeMs,
                  first.heightPx,
                  first.widthPx,
                ),
              )
        const slideVideos = prefetch[seg.index]!.embeddedVideos
        if (slideVideos.length > 0) {
          cctx.clearRect(0, 0, size.width, size.height)
          cctx.drawImage(baseFrame, 0, 0)
          const playSec = Math.max(0, (tRel - seg.transitionMs) / 1000)
          for (const entry of slideVideos) {
            await seekVideoElement(entry.video, playSec)
            drawEmbeddedVideoFrame(cctx, entry.video, entry.node, scaleX, scaleY)
          }
          frame = compose
        } else {
          frame = baseFrame
        }
      }
      await mp4.addFrame(frame)
      if (f % 5 === 0) {
        onProgress(f / totalFrames)
        // Let the dialog repaint between frames
        await new Promise((r) => setTimeout(r, 0))
      }
    }
    await mp4.finish()
    onProgress(1)
    return { ok: true, path: input.path }
  } catch (e) {
    await writer?.abort()
    if (e instanceof EncoderUnsupportedError)
      return { ok: false, unsupported: true, error: e.message }
    return { ok: false, error: String(e) }
  } finally {
    for (const v of liveVideos) {
      v.pause()
      v.removeAttribute('src')
      v.load()
    }
    frames?.dispose()
  }
}
