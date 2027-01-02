import { AppShell, Button, FileButton, Group, MantineProvider, Text } from '@mantine/core'
import { useEffect, useState } from 'react'
import boldItalicUrl from '../fixtures/fonts/carlito/Carlito-BoldItalic.ttf?url'
import boldUrl from '../fixtures/fonts/carlito/Carlito-Bold.ttf?url'
import italicUrl from '../fixtures/fonts/carlito/Carlito-Italic.ttf?url'
import regularUrl from '../fixtures/fonts/carlito/Carlito-Regular.ttf?url'
import caladeaBoldItalicUrl from '../fixtures/fonts/caladea/Caladea-BoldItalic.ttf?url'
import caladeaBoldUrl from '../fixtures/fonts/caladea/Caladea-Bold.ttf?url'
import caladeaItalicUrl from '../fixtures/fonts/caladea/Caladea-Italic.ttf?url'
import caladeaRegularUrl from '../fixtures/fonts/caladea/Caladea-Regular.ttf?url'
import liberationSansBoldItalicUrl from '../fixtures/fonts/liberation/LiberationSans-BoldItalic.ttf?url'
import liberationSansBoldUrl from '../fixtures/fonts/liberation/LiberationSans-Bold.ttf?url'
import liberationSansItalicUrl from '../fixtures/fonts/liberation/LiberationSans-Italic.ttf?url'
import liberationSansRegularUrl from '../fixtures/fonts/liberation/LiberationSans-Regular.ttf?url'
import liberationSerifBoldItalicUrl from '../fixtures/fonts/liberation/LiberationSerif-BoldItalic.ttf?url'
import liberationSerifBoldUrl from '../fixtures/fonts/liberation/LiberationSerif-Bold.ttf?url'
import liberationSerifItalicUrl from '../fixtures/fonts/liberation/LiberationSerif-Italic.ttf?url'
import liberationSerifRegularUrl from '../fixtures/fonts/liberation/LiberationSerif-Regular.ttf?url'
import liberationMonoBoldItalicUrl from '../fixtures/fonts/liberation/LiberationMono-BoldItalic.ttf?url'
import liberationMonoBoldUrl from '../fixtures/fonts/liberation/LiberationMono-Bold.ttf?url'
import liberationMonoItalicUrl from '../fixtures/fonts/liberation/LiberationMono-Italic.ttf?url'
import liberationMonoRegularUrl from '../fixtures/fonts/liberation/LiberationMono-Regular.ttf?url'
import liberationSansNarrowBoldItalicUrl from '../fixtures/fonts/liberation/LiberationSansNarrow-BoldItalic.ttf?url'
import liberationSansNarrowBoldUrl from '../fixtures/fonts/liberation/LiberationSansNarrow-Bold.ttf?url'
import liberationSansNarrowItalicUrl from '../fixtures/fonts/liberation/LiberationSansNarrow-Italic.ttf?url'
import liberationSansNarrowRegularUrl from '../fixtures/fonts/liberation/LiberationSansNarrow-Regular.ttf?url'
import dejavuBoldItalicUrl from '../fixtures/fonts/dejavu/DejaVuSans-BoldOblique.ttf?url'
import dejavuBoldUrl from '../fixtures/fonts/dejavu/DejaVuSans-Bold.ttf?url'
import dejavuItalicUrl from '../fixtures/fonts/dejavu/DejaVuSans-Oblique.ttf?url'
import dejavuRegularUrl from '../fixtures/fonts/dejavu/DejaVuSans.ttf?url'
import { OpendocViewer, type FontFile } from './ui/OpendocViewer'

type FontFileEntry = {
  file: string
  url: string
  weight: 'normal' | 'bold'
  style: 'normal' | 'italic'
  families: string[]
}

function fontSet(
  name: string,
  urls: [string, string, string, string],
  families: string[],
): FontFileEntry[] {
  return [
    {
      file: `${name}-Regular.ttf`,
      url: urls[0],
      weight: 'normal',
      style: 'normal',
      families,
    },
    { file: `${name}-Bold.ttf`, url: urls[1], weight: 'bold', style: 'normal', families },
    {
      file: `${name}-Italic.ttf`,
      url: urls[2],
      weight: 'normal',
      style: 'italic',
      families,
    },
    {
      file: `${name}-BoldItalic.ttf`,
      url: urls[3],
      weight: 'bold',
      style: 'italic',
      families,
    },
  ]
}

const FONT_FILES: FontFileEntry[] = [
  ...fontSet(
    'Carlito',
    [regularUrl, boldUrl, italicUrl, boldItalicUrl],
    ['Calibri', 'Carlito', 'Calibri Light', 'Aptos', 'Aptos Display', 'inherit'],
  ),
  ...fontSet(
    'Caladea',
    [caladeaRegularUrl, caladeaBoldUrl, caladeaItalicUrl, caladeaBoldItalicUrl],
    ['Cambria', 'Caladea', 'Georgia'],
  ),
  ...fontSet(
    'LiberationSans',
    [
      liberationSansRegularUrl,
      liberationSansBoldUrl,
      liberationSansItalicUrl,
      liberationSansBoldItalicUrl,
    ],
    ['Arial', 'Liberation Sans', 'Tahoma', 'Verdana', 'Segoe UI', 'Helvetica', 'Trebuchet MS'],
  ),
  ...fontSet(
    'LiberationSerif',
    [
      liberationSerifRegularUrl,
      liberationSerifBoldUrl,
      liberationSerifItalicUrl,
      liberationSerifBoldItalicUrl,
    ],
    ['Times New Roman', 'Liberation Serif', 'Times'],
  ),
  ...fontSet(
    'LiberationMono',
    [
      liberationMonoRegularUrl,
      liberationMonoBoldUrl,
      liberationMonoItalicUrl,
      liberationMonoBoldItalicUrl,
    ],
    ['Courier New', 'Liberation Mono', 'Consolas'],
  ),
  ...fontSet(
    'LiberationSansNarrow',
    [
      liberationSansNarrowRegularUrl,
      liberationSansNarrowBoldUrl,
      liberationSansNarrowItalicUrl,
      liberationSansNarrowBoldItalicUrl,
    ],
    ['Arial Narrow', 'Liberation Sans Narrow'],
  ),
  ...fontSet(
    'DejaVuSans',
    [dejavuRegularUrl, dejavuBoldUrl, dejavuItalicUrl, dejavuBoldItalicUrl],
    ['Symbol', 'Wingdings', 'DejaVu Sans'],
  ),
]

/**
 * The demo host. It owns the header and the document picker, and renders the
 * read-only viewer for the file the user chose.
 */
export function App() {
  const [file, setFile] = useState<File | null>(null)
  const [fonts, setFonts] = useState<FontFile[]>([])

  useEffect(() => {
    let active = true
    const load = async () => {
      try {
        const files = await Promise.all(
          FONT_FILES.map(async (entry) => {
            const response = await fetch(entry.url)
            if (!response.ok) throw new Error(`Could not load ${entry.file}`)
            return { entry, bytes: await response.arrayBuffer() }
          }),
        )
        const loaded = files.flatMap(({ entry, bytes }) =>
          entry.families.map(
            (family, index) =>
              ({
                family,
                weight: entry.weight,
                style: entry.style,
                bytes: index === 0 ? bytes : bytes.slice(0),
              }) satisfies FontFile,
          ),
        )
        if (active) setFonts(loaded)
      } catch {
        // Without the font files the viewer still refuses with a clear missing-font message.
        if (active) setFonts([])
      }
    }
    void load()
    return () => {
      active = false
    }
  }, [])

  return (
    <MantineProvider defaultColorScheme="auto">
      <AppShell header={{ height: 44 }} padding={0}>
        <AppShell.Header>
          <Group h="100%" px="md" justify="space-between" wrap="nowrap">
            <Text fw={600} size="sm">
              opendoc
            </Text>
            <Group gap="xs">
              <FileButton onChange={setFile} accept=".doc,.docx">
                {(props) => (
                  <Button {...props} size="xs" variant="light">
                    Open document
                  </Button>
                )}
              </FileButton>
            </Group>
          </Group>
        </AppShell.Header>

        <AppShell.Main>
          <div style={{ display: 'flex', flexDirection: 'column', height: 'calc(100dvh - 44px)' }}>
            <div style={{ flex: 1, minHeight: 0 }}>
              <OpendocViewer file={file} fonts={fonts} />
            </div>
          </div>
        </AppShell.Main>
      </AppShell>
    </MantineProvider>
  )
}
