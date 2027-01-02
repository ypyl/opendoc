import { DocumentError } from '../limits'
import { layoutDocument, type EngineFont, type LayoutResult } from './run'

export type EngineClient = {
  layout(input: { bytes: Uint8Array; fonts: EngineFont[] }): Promise<LayoutResult>
  cancel(): void
}

/** Client that runs the engine directly. Used by Node tests and simple hosts. */
export function createDirectClient(): EngineClient {
  let cancelled = false
  return {
    async layout({ bytes, fonts }) {
      if (cancelled) throw new DocumentError('The document read was cancelled.')
      const result = await layoutDocument(bytes, fonts)
      if (cancelled) throw new DocumentError('The document read was cancelled.')
      return result
    },
    cancel() {
      cancelled = true
    },
  }
}
