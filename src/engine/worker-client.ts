import { DocumentError } from '../limits'
import LayoutWorker from './worker?worker&inline'
import type { EngineClient } from './client'
import type { LayoutRequest, LayoutResponse } from './protocol'
import type { EngineFont, LayoutResult } from './run'

let nextRequestId = 1

function toArrayBuffer(bytes: ArrayBuffer | Uint8Array): ArrayBuffer {
  if (bytes instanceof Uint8Array) {
    const copy = new Uint8Array(bytes.length)
    copy.set(bytes)
    return copy.buffer
  }
  return bytes.slice(0)
}

/** Client that runs the engine in the inline Web Worker. One per document read. */
export function createWorkerClient(): EngineClient {
  const worker = new LayoutWorker()
  let cancelled = false
  let pending:
    | { id: number; resolve: (result: LayoutResult) => void; reject: (error: Error) => void }
    | undefined

  worker.onmessage = (event: MessageEvent<LayoutResponse>) => {
    const response = event.data
    if (!pending || response.id !== pending.id) return
    const current = pending
    pending = undefined
    if (response.ok) {
      current.resolve({
        pages: response.pages,
        notices: response.notices,
        assets: response.assets,
      })
    } else current.reject(new DocumentError(response.message))
  }
  worker.onerror = () => {
    if (!pending) return
    const current = pending
    pending = undefined
    current.reject(
      new DocumentError('The document could not be laid out because the worker stopped.'),
    )
  }

  return {
    layout({ bytes, fonts }) {
      return new Promise<LayoutResult>((resolve, reject) => {
        if (cancelled) {
          reject(new DocumentError('The document read was cancelled.'))
          return
        }
        const id = nextRequestId
        nextRequestId += 1
        pending = { id, resolve, reject }
        const fileBytes = toArrayBuffer(bytes)
        const request: LayoutRequest = {
          type: 'layout',
          id,
          bytes: fileBytes,
          fonts: fonts.map((font: EngineFont) => ({
            family: font.family,
            bold: font.bold ?? false,
            italic: font.italic ?? false,
            bytes: toArrayBuffer(font.bytes),
          })),
        }
        worker.postMessage(request, [fileBytes])
      })
    },
    cancel() {
      cancelled = true
      if (pending) {
        const current = pending
        pending = undefined
        current.reject(new DocumentError('The document read was cancelled.'))
      }
      worker.terminate()
    },
  }
}
