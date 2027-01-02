import type { ImageAsset, Notice } from '../docx/model'
import type { Page } from '../layout/types'

export type WorkerFont = {
  family: string
  bold?: boolean
  italic?: boolean
  bytes: ArrayBuffer
}

export type LayoutRequest = {
  type: 'layout'
  id: number
  bytes: ArrayBuffer
  fonts: WorkerFont[]
}

export type LayoutResponse =
  | {
      type: 'result'
      id: number
      ok: true
      pages: Page[]
      notices: Notice[]
      assets: ImageAsset[]
    }
  | { type: 'result'; id: number; ok: false; message: string }
