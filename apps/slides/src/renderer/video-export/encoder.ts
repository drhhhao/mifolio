/**
 * MP4 writer on WebCodecs: H.264 (platform encoder, up to 4K 2160p) + stereo 48 kHz AAC
 * (with mono fallback), muxed by mp4-muxer with fastStart enabled and streamed to the
 * file the main process holds open.
 */
import { Muxer, StreamTarget } from 'mp4-muxer'

export const AUDIO_SAMPLE_RATE = 48000
const KEYFRAME_EVERY = 60
const MAX_QUEUE = 8

export interface StereoPcm {
  left: Float32Array<ArrayBuffer>
  right: Float32Array<ArrayBuffer>
}

export interface Mp4WriterOptions {
  path: string
  width: number
  height: number
  fps: number
  /** Add a stereo 48 kHz AAC track (falls back to mono if stereo encoding is unsupported) */
  audio: boolean
  /** Preferred number of audio channels (default 2 = stereo) */
  audioChannels?: 1 | 2
}

export class EncoderUnsupportedError extends Error {}

/** Candidates from most to least capable; Level 5.1/5.2 first for 4K (2160p). */
const H264_CODECS_HD = ['avc1.64002A', 'avc1.4D402A', 'avc1.42E02A']
const H264_CODECS_4K = ['avc1.640034', 'avc1.640033', 'avc1.4D4033', ...H264_CODECS_HD]

/** Target H.264 bitrate by output height (720p / 1080p / 4K 2160p). */
export function videoBitrateForHeight(height: number): number {
  if (height >= 2160) return 24_000_000
  if (height >= 1080) return 8_000_000
  return 5_000_000
}

async function pickVideoConfig(
  width: number,
  height: number,
  fps: number,
): Promise<VideoEncoderConfig> {
  const bitrate = videoBitrateForHeight(height)
  const codecs = width > 1920 || height > 1080 ? H264_CODECS_4K : H264_CODECS_HD
  for (const codec of codecs) {
    const config: VideoEncoderConfig = {
      codec,
      width,
      height,
      bitrate,
      framerate: fps,
      latencyMode: 'quality',
      avc: { format: 'avc' },
    }
    const r = await VideoEncoder.isConfigSupported(config).catch(() => null)
    if (r?.supported) return config
  }
  throw new EncoderUnsupportedError('no H.264 encoder')
}

async function pickAudioConfig(preferredChannels: 1 | 2): Promise<AudioEncoderConfig | null> {
  const candidates: AudioEncoderConfig[] =
    preferredChannels === 2
      ? [
          {
            codec: 'mp4a.40.2',
            sampleRate: AUDIO_SAMPLE_RATE,
            numberOfChannels: 2,
            bitrate: 192_000,
          },
          {
            codec: 'mp4a.40.2',
            sampleRate: AUDIO_SAMPLE_RATE,
            numberOfChannels: 1,
            bitrate: 96_000,
          },
        ]
      : [
          {
            codec: 'mp4a.40.2',
            sampleRate: AUDIO_SAMPLE_RATE,
            numberOfChannels: 1,
            bitrate: 96_000,
          },
        ]
  for (const config of candidates) {
    const r = await AudioEncoder.isConfigSupported(config).catch(() => null)
    if (r?.supported) return config
  }
  return null
}

/** Pack stereo or mono PCM into a contiguous f32-planar buffer for `channels` output channels. */
export function packPlanarAudio(
  pcm: StereoPcm | Float32Array<ArrayBuffer>,
  channels: 1 | 2,
): { data: Float32Array<ArrayBuffer>; numberOfFrames: number } {
  if (pcm instanceof Float32Array) {
    const frames = pcm.length
    if (channels === 1) return { data: pcm, numberOfFrames: frames }
    const out = new Float32Array(frames * 2)
    out.set(pcm, 0)
    out.set(pcm, frames)
    return { data: out, numberOfFrames: frames }
  }
  const frames = Math.min(pcm.left.length, pcm.right.length)
  if (channels === 2) {
    const out = new Float32Array(frames * 2)
    out.set(pcm.left.subarray(0, frames), 0)
    out.set(pcm.right.subarray(0, frames), frames)
    return { data: out, numberOfFrames: frames }
  }
  const mono = new Float32Array(frames)
  for (let i = 0; i < frames; i++) mono[i] = (pcm.left[i]! + pcm.right[i]!) * 0.5
  return { data: mono, numberOfFrames: frames }
}

export class Mp4Writer {
  private muxer!: Muxer<StreamTarget>
  private video!: VideoEncoder
  private audio: AudioEncoder | null = null
  private audioChannels: 1 | 2 = 2
  private fileId = 0
  private writes: Promise<void> = Promise.resolve()
  private failure: unknown = null
  private frames = 0
  private audioSamples = 0
  private readonly frameUs: number

  private constructor(private readonly opts: Mp4WriterOptions) {
    this.frameUs = Math.round(1_000_000 / opts.fps)
  }

  static async create(opts: Mp4WriterOptions): Promise<Mp4Writer> {
    const w = new Mp4Writer(opts)
    const videoConfig = await pickVideoConfig(opts.width, opts.height, opts.fps)
    const audioConfig = opts.audio ? await pickAudioConfig(opts.audioChannels ?? 2) : null
    if (audioConfig) {
      w.audioChannels = audioConfig.numberOfChannels === 2 ? 2 : 1
    }
    w.fileId = await window.slidesApi.videoFileOpen(opts.path)
    try {
      w.openPipeline(videoConfig, audioConfig)
    } catch (e) {
      await w.abort()
      throw e
    }
    return w
  }

  private openPipeline(videoConfig: VideoEncoderConfig, audioConfig: AudioEncoderConfig | null) {
    this.muxer = new Muxer({
      target: new StreamTarget({
        chunked: true,
        chunkSize: 1 << 20,
        onData: (data, position) => this.enqueueWrite(data, position),
      }),
      video: {
        codec: 'avc',
        width: this.opts.width,
        height: this.opts.height,
        frameRate: this.opts.fps,
      },
      audio: audioConfig
        ? {
            codec: 'aac',
            sampleRate: AUDIO_SAMPLE_RATE,
            numberOfChannels: this.audioChannels,
          }
        : undefined,
      fastStart: 'in-memory',
    })
    this.video = new VideoEncoder({
      output: (chunk, meta) => this.muxer.addVideoChunk(chunk, meta),
      error: (e) => (this.failure ??= e),
    })
    this.video.configure(videoConfig)
    if (audioConfig) {
      this.audio = new AudioEncoder({
        output: (chunk, meta) => this.muxer.addAudioChunk(chunk, meta),
        error: (e) => (this.failure ??= e),
      })
      this.audio.configure(audioConfig)
    }
  }

  get hasAudio(): boolean {
    return this.audio != null
  }

  get audioChannelCount(): 1 | 2 {
    return this.audioChannels
  }

  private enqueueWrite(data: Uint8Array, position: number) {
    // The muxer reuses its buffer: copy before the IPC call is scheduled
    const copy = data.slice()
    this.writes = this.writes
      .then(() => window.slidesApi.videoFileWrite({ id: this.fileId, data: copy, position }))
      .catch((e) => {
        this.failure ??= e
      })
  }

  private throwIfFailed() {
    if (this.failure)
      throw this.failure instanceof Error ? this.failure : new Error(String(this.failure))
  }

  /** Append one frame; `canvas` must be the output size. */
  async addFrame(canvas: HTMLCanvasElement): Promise<void> {
    this.throwIfFailed()
    if (this.video.encodeQueueSize > MAX_QUEUE) {
      await new Promise<void>((r) =>
        this.video.addEventListener('dequeue', () => r(), { once: true }),
      )
    }
    const frame = new VideoFrame(canvas, {
      timestamp: this.frames * this.frameUs,
      duration: this.frameUs,
    })
    try {
      this.video.encode(frame, { keyFrame: this.frames % KEYFRAME_EVERY === 0 })
    } finally {
      frame.close()
    }
    this.frames++
  }

  /** Append stereo (or mono) PCM at AUDIO_SAMPLE_RATE; consecutive calls are laid end to end. */
  async addAudio(pcm: StereoPcm | Float32Array<ArrayBuffer>): Promise<void> {
    if (!this.audio) return
    const { data: packed, numberOfFrames } = packPlanarAudio(pcm, this.audioChannels)
    if (numberOfFrames === 0) return
    this.throwIfFailed()
    if (this.audio.encodeQueueSize > MAX_QUEUE) {
      await new Promise<void>((r) =>
        this.audio!.addEventListener('dequeue', () => r(), { once: true }),
      )
    }
    const data = new AudioData({
      format: 'f32-planar',
      sampleRate: AUDIO_SAMPLE_RATE,
      numberOfFrames,
      numberOfChannels: this.audioChannels,
      timestamp: Math.round((this.audioSamples * 1_000_000) / AUDIO_SAMPLE_RATE),
      data: packed,
    })
    try {
      this.audio.encode(data)
    } finally {
      data.close()
    }
    this.audioSamples += numberOfFrames
  }

  /** Seconds of audio appended so far. */
  get audioSeconds(): number {
    return this.audioSamples / AUDIO_SAMPLE_RATE
  }

  async finish(): Promise<void> {
    await this.video.flush()
    if (this.audio) await this.audio.flush()
    this.throwIfFailed()
    this.muxer.finalize()
    this.video.close()
    this.audio?.close()
    await this.writes
    this.throwIfFailed()
    await window.slidesApi.videoFileClose(this.fileId, false)
  }

  /** Stop and delete the partial file. */
  async abort(): Promise<void> {
    try {
      if (this.video && this.video.state !== 'closed') this.video.close()
      if (this.audio && this.audio.state !== 'closed') this.audio.close()
    } catch {
      // already closed by a failure
    }
    await this.writes.catch(() => undefined)
    await window.slidesApi.videoFileClose(this.fileId, true).catch(() => undefined)
  }
}
