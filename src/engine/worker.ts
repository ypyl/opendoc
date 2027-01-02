import { layoutDocument } from './run'
import type { LayoutRequest, LayoutResponse } from './protocol'

const scope = self as unknown as {
  onmessage: ((event: MessageEvent<LayoutRequest>) => void) | null
  postMessage: (message: LayoutResponse) => void
}

scope.onmessage = async (event: MessageEvent<LayoutRequest>) => {
  const request = event.data
  if (!request || request.type !== 'layout') return
  try {
    const result = await layoutDocument(
      new Uint8Array(request.bytes),
      request.fonts.map((font) => ({
        family: font.family,
        bold: font.bold ?? false,
        italic: font.italic ?? false,
        bytes: new Uint8Array(font.bytes),
      })),
    )
    const response: LayoutResponse = {
      type: 'result',
      id: request.id,
      ok: true,
      pages: result.pages,
      notices: result.notices,
      assets: result.assets,
    }
    scope.postMessage(response)
  } catch (error) {
    const response: LayoutResponse = {
      type: 'result',
      id: request.id,
      ok: false,
      message: error instanceof Error ? error.message : 'This document could not be opened.',
    }
    scope.postMessage(response)
  }
}
