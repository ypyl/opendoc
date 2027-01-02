import { Alert, Loader, MantineContext, MantineProvider, Stack, Text } from '@mantine/core'
import { useContext, useEffect, useState } from 'react'
import type { ImageAsset, Notice } from '../docx/model'
import { createWorkerClient } from '../engine/worker-client'
import type { ImagePlacement, Page } from '../layout/types'

export type FontWeightName = 'normal' | 'bold'
export type FontStyleName = 'normal' | 'italic'

export type FontFile = {
  /** Family name the document uses, for example Calibri. */
  family: string
  weight?: FontWeightName
  style?: FontStyleName
  bytes: ArrayBuffer | Uint8Array
}

export type OpendocViewerProps = {
  /** The document the host chose, or null for the empty state. */
  file: File | null
  /** Font files keyed by the family name the document asks for. */
  fonts?: FontFile[]
}

type SettledState =
  | { status: 'idle' }
  | {
      status: 'ready'
      file: File
      pages: Page[]
      notices: Notice[]
      imageUrls: Record<string, string>
    }
  | { status: 'refused'; file: File; message: string }

function assetUrl(asset: ImageAsset): { url: string; revoke: boolean } {
  if (typeof URL !== 'undefined' && typeof URL.createObjectURL === 'function') {
    const blob = new Blob([asset.bytes as BlobPart], { type: asset.mediaType })
    return { url: URL.createObjectURL(blob), revoke: true }
  }
  let binary = ''
  for (let index = 0; index < asset.bytes.length; index += 1) {
    binary += String.fromCharCode(asset.bytes[index])
  }
  return { url: `data:${asset.mediaType};base64,${btoa(binary)}`, revoke: false }
}

function bytesOf(data: ArrayBuffer | Uint8Array): Uint8Array {
  return data instanceof Uint8Array ? data : new Uint8Array(data)
}

function registerFonts(fonts: FontFile[]): void {
  if (typeof FontFace === 'undefined' || typeof document === 'undefined' || !document.fonts) return
  for (const font of fonts) {
    const weight = font.weight === 'bold' ? '700' : '400'
    const style = font.style ?? 'normal'
    void Promise.resolve()
      .then(() => {
        const face = new FontFace(font.family, bytesOf(font.bytes).slice(), { weight, style })
        return face.load().then((loaded) => {
          document.fonts.add(loaded)
        })
      })
      .catch(() => {
        // The engine already has the bytes; a face that fails to register only changes the glyph shapes.
      })
  }
}

function ViewerBody({ file, fonts }: OpendocViewerProps) {
  const [settled, setSettled] = useState<SettledState>({ status: 'idle' })

  useEffect(() => {
    if (!file) return
    let cancelled = false
    const createdUrls: string[] = []
    const client = createWorkerClient()
    const run = async () => {
      try {
        const bytes = new Uint8Array(await file.arrayBuffer())
        const engineFonts = (fonts ?? []).map((font) => ({
          family: font.family,
          bold: font.weight === 'bold',
          italic: font.style === 'italic',
          bytes: bytesOf(font.bytes),
        }))
        const result = await client.layout({ bytes, fonts: engineFonts })
        if (cancelled) return
        const imageUrls: Record<string, string> = {}
        for (const asset of result.assets) {
          const made = assetUrl(asset)
          imageUrls[asset.id] = made.url
          if (made.revoke) createdUrls.push(made.url)
        }
        if (cancelled) {
          for (const url of createdUrls) URL.revokeObjectURL(url)
          return
        }
        registerFonts(fonts ?? [])
        setSettled({
          status: 'ready',
          file,
          pages: result.pages,
          notices: result.notices,
          imageUrls,
        })
      } catch (error) {
        if (cancelled) return
        setSettled({
          status: 'refused',
          file,
          message: error instanceof Error ? error.message : 'This document could not be opened.',
        })
      }
    }
    void run()
    return () => {
      cancelled = true
      client.cancel()
      for (const url of createdUrls) URL.revokeObjectURL(url)
    }
  }, [file, fonts])

  const renderImage = (image: ImagePlacement, key: string) => {
    if (settled.status !== 'ready') return null
    const src = settled.imageUrls[image.assetId]
    if (!src) return null
    const crop = image.crop
    const clipPath = crop
      ? `inset(${crop.top * 100}% ${crop.right * 100}% ${crop.bottom * 100}% ${crop.left * 100}%)`
      : undefined
    // Legacy .doc rotated pictures draw the stored image across the computed
    // placement box with only the crop clip; LibreOffice does not pivot the
    // bitmap in that reference output.
    const rotated =
      image.rotation !== undefined &&
      image.legacyRotation !== true &&
      image.sourceWidthPt !== undefined &&
      image.sourceHeightPt !== undefined
    let width = image.widthPt
    let height = image.heightPt
    let left = image.xPt
    let top = image.topPt
    let transformOrigin: string | undefined
    if (rotated) {
      const sourceWidth = image.sourceWidthPt!
      const sourceHeight = image.sourceHeightPt!
      const cropWidth = crop ? 1 - crop.left - crop.right : 1
      const cropHeight = crop ? 1 - crop.top - crop.bottom : 1
      const visibleWidth = image.widthPt * cropWidth
      const visibleHeight = image.heightPt * cropHeight
      const visibleLeft = image.xPt + image.widthPt * (crop?.left ?? 0)
      const visibleTop = image.topPt + image.heightPt * (crop?.top ?? 0)
      const centerX = visibleLeft + visibleWidth / 2
      const centerY = visibleTop + visibleHeight / 2
      width = sourceWidth / cropWidth
      height = sourceHeight / cropHeight
      const cropLeft = crop ? width * crop.left : 0
      const cropTop = crop ? height * crop.top : 0
      left = centerX - sourceWidth / 2 - cropLeft
      top = centerY - sourceHeight / 2 - cropTop
      if (crop) {
        transformOrigin = `${cropLeft + sourceWidth / 2}pt ${cropTop + sourceHeight / 2}pt`
      }
    }
    const transformParts: string[] = []
    if (rotated) transformParts.push(`rotate(${image.rotation}deg)`)
    if (image.flipH) transformParts.push('scaleX(-1)')
    if (image.flipV) transformParts.push('scaleY(-1)')
    const transform = transformParts.length > 0 ? transformParts.join(' ') : undefined
    return (
      <img
        key={key}
        src={src}
        alt={image.alt ?? ''}
        draggable={false}
        style={{
          position: 'absolute',
          left: `${left}pt`,
          top: `${top}pt`,
          width: `${width}pt`,
          height: `${height}pt`,
          ...(transform ? { transform } : {}),
          ...(transformOrigin ? { transformOrigin } : {}),
          ...(clipPath ? { clipPath } : {}),
          pointerEvents: 'none',
          userSelect: 'none',
        }}
      />
    )
  }

  const status: 'empty' | 'opening' | 'ready' | 'refused' = !file
    ? 'empty'
    : settled.status === 'ready' && settled.file === file
      ? 'ready'
      : settled.status === 'refused' && settled.file === file
        ? 'refused'
        : 'opening'

  return (
    <div
      style={{
        display: 'flex',
        flexDirection: 'column',
        width: '100%',
        height: '100%',
        minHeight: 0,
        overflow: 'auto',
        padding: 16,
        boxSizing: 'border-box',
        gap: 12,
      }}
    >
      {status === 'empty' && (
        <Stack align="center" justify="center" gap={4} style={{ flex: 1 }} px="md">
          <Text fw={500} size="sm">
            No document open.
          </Text>
          <Text c="dimmed" size="xs">
            Choose a document to read its pages here.
          </Text>
        </Stack>
      )}
      {status === 'opening' && (
        <Stack align="center" justify="center" gap="xs" style={{ flex: 1 }}>
          <Loader size="sm" />
          <Text c="dimmed" size="sm">
            Opening document...
          </Text>
        </Stack>
      )}
      {status === 'refused' && settled.status === 'refused' && (
        <Alert color="red" role="alert" title="This document could not be opened" mt="md">
          <Text>{settled.message}</Text>
        </Alert>
      )}
      {status === 'ready' && settled.status === 'ready' && (
        <>
          {settled.notices.length > 0 && (
            <Alert
              color="yellow"
              role="status"
              title="Some content was not drawn"
              mx="auto"
              maw={600}
              w="100%"
            >
              {settled.notices.map((notice) => (
                <Text key={notice.kind} size="sm">
                  {notice.text}
                </Text>
              ))}
            </Alert>
          )}
          <div role="document" aria-label={file?.name ?? 'Document'}>
            {settled.pages.map((page, pageIndex) => (
              <div
                key={pageIndex}
                data-page={pageIndex + 1}
                style={{
                  position: 'relative',
                  width: `${page.widthPt}pt`,
                  height: `${page.heightPt}pt`,
                  background: 'white',
                  boxShadow: '0 1px 4px rgba(0, 0, 0, 0.2)',
                  margin: '0 auto 12px',
                  flex: 'none',
                  overflow: 'hidden',
                }}
              >
                {page.shapes.length > 0 && (
                  <svg
                    viewBox={`0 0 ${page.widthPt} ${page.heightPt}`}
                    aria-hidden="true"
                    style={{
                      position: 'absolute',
                      left: 0,
                      top: 0,
                      width: `${page.widthPt}pt`,
                      height: `${page.heightPt}pt`,
                      pointerEvents: 'none',
                    }}
                  >
                    {page.shapes.map((shape, shapeIndex) =>
                      shape.kind === 'rect' ? (
                        <rect
                          key={shapeIndex}
                          x={shape.xPt}
                          y={shape.yPt}
                          width={shape.widthPt}
                          height={shape.heightPt}
                          fill={shape.color}
                        />
                      ) : shape.kind === 'polygon' ? (
                        <polygon
                          key={shapeIndex}
                          points={shape.points
                            .map((point) => `${point.xPt},${point.yPt}`)
                            .join(' ')}
                          fill={shape.color}
                        />
                      ) : (
                        <line
                          key={shapeIndex}
                          x1={shape.x1Pt}
                          y1={shape.y1Pt}
                          x2={shape.x2Pt}
                          y2={shape.y2Pt}
                          stroke={shape.color}
                          strokeWidth={shape.widthPt}
                          strokeDasharray={
                            shape.dash === 'dashed'
                              ? '8 2.5'
                              : shape.dash === 'dotted'
                                ? '0.5 1'
                                : undefined
                          }
                        />
                      ),
                    )}
                  </svg>
                )}
                {page.images
                  .filter((image) => !image.front && !image.inline)
                  .map((image, imageIndex) => renderImage(image, `behind-${imageIndex}`))}
                {page.images
                  .filter((image) => !image.front && image.inline)
                  .map((image, imageIndex) => renderImage(image, `inline-${imageIndex}`))}
                {page.fragments.map((fragment, fragmentIndex) => {
                  const wordOnlyUnderline = fragment.underline && fragment.underlineWords
                  const splitDecoration =
                    fragment.underline &&
                    fragment.strike &&
                    fragment.underlineColor !== undefined &&
                    fragment.underlineColor !== (fragment.color ?? '#000000')
                  const decoration = splitDecoration
                    ? 'line-through'
                    : [
                        fragment.underline && !wordOnlyUnderline ? 'underline' : null,
                        fragment.strike ? 'line-through' : null,
                      ]
                        .filter(Boolean)
                        .join(' ')
                  const decorationStyle = splitDecoration
                    ? fragment.strikeStyle === 'double'
                      ? 'double'
                      : undefined
                    : wordOnlyUnderline
                      ? fragment.strikeStyle === 'double'
                        ? 'double'
                        : undefined
                      : (fragment.underlineStyle ??
                        (fragment.strikeStyle === 'double' ? 'double' : undefined))
                  const heavyUnderline =
                    fragment.underline && fragment.underlineThickness === 'heavy'
                      ? `${(fragment.fontSizePt * 0.14).toFixed(2)}pt`
                      : undefined
                  const underlineSpanStyle = {
                    textDecoration: 'underline',
                    ...(fragment.underlineStyle
                      ? { textDecorationStyle: fragment.underlineStyle }
                      : {}),
                    ...(heavyUnderline ? { textDecorationThickness: heavyUnderline } : {}),
                    ...(fragment.underlineColor
                      ? { textDecorationColor: fragment.underlineColor }
                      : {}),
                  }
                  const baseline = fragment.baselinePt + (fragment.baselineShiftPt ?? 0)
                  const textTop =
                    baseline -
                    ((fragment.lineHeightPt - fragment.normalLineHeightPt) / 2 +
                      fragment.fontAscentPt)
                  return (
                    <span
                      key={fragmentIndex}
                      style={{
                        position: 'absolute',
                        left: `${fragment.xPt}pt`,
                        top: `${textTop}pt`,
                        height: `${fragment.lineHeightPt}pt`,
                        lineHeight: `${fragment.lineHeightPt}pt`,
                        whiteSpace: 'pre',
                        fontFamily: `'${fragment.fontFamily}', sans-serif`,
                        fontSize: `${fragment.fontSizePt}pt`,
                        fontWeight: fragment.bold ? 700 : 400,
                        fontStyle: fragment.italic ? 'italic' : 'normal',
                        textDecoration: decoration || undefined,
                        ...(decorationStyle ? { textDecorationStyle: decorationStyle } : {}),
                        ...(heavyUnderline && !splitDecoration
                          ? { textDecorationThickness: heavyUnderline }
                          : {}),
                        ...(fragment.underlineColor && !splitDecoration
                          ? { textDecorationColor: fragment.underlineColor }
                          : {}),
                        color: fragment.color ?? 'black',
                        backgroundColor: fragment.highlight,
                        ...(fragment.letterSpacingPt !== undefined
                          ? { letterSpacing: `${fragment.letterSpacingPt}pt` }
                          : {}),
                        ...(fragment.characterScale !== undefined
                          ? {
                              transform: `scaleX(${fragment.characterScale})`,
                              transformOrigin: 'left center',
                            }
                          : {}),
                        wordSpacing: fragment.wordSpacingPt
                          ? `${fragment.wordSpacingPt}pt`
                          : undefined,
                      }}
                    >
                      {splitDecoration ? (
                        wordOnlyUnderline ? (
                          fragment.text.split(/(\s+)/).map((part, partIndex) =>
                            !part || /^\s+$/.test(part) ? (
                              <span key={partIndex}>{part}</span>
                            ) : (
                              <span key={partIndex} style={underlineSpanStyle}>
                                {part}
                              </span>
                            ),
                          )
                        ) : (
                          <span style={underlineSpanStyle}>{fragment.text}</span>
                        )
                      ) : wordOnlyUnderline ? (
                        fragment.text.split(/(\s+)/).map((part, partIndex) =>
                          !part || /^\s+$/.test(part) ? (
                            <span key={partIndex}>{part}</span>
                          ) : (
                            <span
                              key={partIndex}
                              style={{
                                textDecoration: 'underline',
                                ...(fragment.underlineStyle
                                  ? { textDecorationStyle: fragment.underlineStyle }
                                  : {}),
                                ...(fragment.underlineColor
                                  ? { textDecorationColor: fragment.underlineColor }
                                  : {}),
                              }}
                            >
                              {part}
                            </span>
                          ),
                        )
                      ) : (
                        fragment.text
                      )}
                    </span>
                  )
                })}
                {page.images
                  .filter((image) => image.front)
                  .map((image, imageIndex) => renderImage(image, `front-${imageIndex}`))}
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  )
}

/** The embeddable Word document viewer: reads the chosen .docx or legacy .doc in the browser and draws its pages. */
export function OpendocViewer(props: OpendocViewerProps) {
  const outerTheme = useContext(MantineContext)
  if (outerTheme) return <ViewerBody {...props} />
  return (
    <MantineProvider defaultColorScheme="auto">
      <ViewerBody {...props} />
    </MantineProvider>
  )
}
