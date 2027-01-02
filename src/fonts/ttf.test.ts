// @vitest-environment node
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { describe, expect, it } from 'vite-plus/test'
import { ROOT } from '../test/reference'
import { createFontSet, parseFont, type FontSource } from './ttf'

function carlito(file: string, family = 'Calibri', bold = false, italic = false): FontSource {
  return {
    family,
    bold,
    italic,
    bytes: new Uint8Array(readFileSync(resolve(ROOT, 'fixtures/fonts/carlito', file))),
  }
}

describe('font metrics', () => {
  it('reads Carlito advances and vertical metrics', () => {
    const font = parseFont(carlito('Carlito-Regular.ttf').bytes, {
      family: 'Calibri',
      bold: false,
      italic: false,
    })
    expect(font.unitsPerEm).toBe(2048)
    expect(font.ascender).toBe(1536)
    expect(font.descender).toBe(-512)
    expect(font.lineGap).toBe(452)
    expect(font.advanceUnits(32)).toBe(463)
    expect(font.advanceUnits(97)).toBe(981)
    expect(font.widthPt('Centred paragraph on one line.', 11)).toBeCloseTo(139.541, 2)
    expect(font.ascentTwips(11)).toBeCloseTo(213.55, 1)
    expect(font.naturalHeightTwips(11)).toBeCloseTo(268.55, 1)
  })

  it('uses hhea vertical metrics for Times New Roman and Arial substitutes', () => {
    const times = parseFont(
      new Uint8Array(
        readFileSync(resolve(ROOT, 'fixtures/fonts/liberation/LiberationSerif-Regular.ttf')),
      ),
      { family: 'Times New Roman', bold: false, italic: false },
    )
    expect(times.ascender).toBe(1825)
    expect(times.descender).toBe(-443)
    expect(times.lineGap).toBe(87)
    expect(times.naturalHeightTwips(14)).toBeCloseTo(321.97, 1)
    const arial = parseFont(
      new Uint8Array(
        readFileSync(resolve(ROOT, 'fixtures/fonts/liberation/LiberationSans-Regular.ttf')),
      ),
      { family: 'Arial', bold: false, italic: false },
    )
    expect(arial.ascender).toBe(1854)
    expect(arial.descender).toBe(-434)
    expect(arial.lineGap).toBe(67)
    expect(arial.naturalHeightTwips(12)).toBeCloseTo(275.98, 2)
  })

  it('refuses an unknown family by name', () => {
    const fonts = createFontSet([carlito('Carlito-Regular.ttf')])
    expect(() => fonts.require('Arial', false, false)).toThrow(/"Arial".*not supplied/)
  })

  it('refuses a missing bold style by family and style', () => {
    const fonts = createFontSet([carlito('Carlito-Regular.ttf')])
    expect(() => fonts.require('Calibri', true, false)).toThrow(
      /Calibri.*bold style that was not supplied/,
    )
  })

  it('refuses bytes that are not a font', () => {
    expect(() =>
      parseFont(new Uint8Array([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12]), {
        family: 'X',
        bold: false,
        italic: false,
      }),
    ).toThrow(/not a TrueType/)
  })

  it('refuses a damaged font with a readable message', () => {
    const bytes = carlito('Carlito-Regular.ttf').bytes.slice(0, 200)
    expect(() => parseFont(bytes, { family: 'Calibri', bold: false, italic: false })).toThrow(
      /could not be read|missing or damaged/,
    )
  })
})
