export type NumberFormat =
  | 'decimal'
  | 'decimalZero'
  | 'decimalEnclosedCircle'
  | 'upperRoman'
  | 'lowerRoman'
  | 'upperLetter'
  | 'lowerLetter'
  | 'ordinal'
  | 'cardinalText'
  | 'ordinalText'

function numberToRoman(value: number, upper: boolean): string {
  if (!Number.isInteger(value) || value <= 0 || value >= 4000) return ''
  const numerals: Array<[number, string]> = [
    [1000, 'm'],
    [900, 'cm'],
    [500, 'd'],
    [400, 'cd'],
    [100, 'c'],
    [90, 'xc'],
    [50, 'l'],
    [40, 'xl'],
    [10, 'x'],
    [9, 'ix'],
    [5, 'v'],
    [4, 'iv'],
    [1, 'i'],
  ]
  let remaining = value
  let result = ''
  for (const [amount, numeral] of numerals) {
    while (remaining >= amount) {
      result += numeral
      remaining -= amount
    }
  }
  return upper ? result.toUpperCase() : result
}

function numberToLetters(value: number, upper: boolean): string {
  if (!Number.isInteger(value) || value <= 0) return ''
  let remaining = value
  let result = ''
  while (remaining > 0) {
    remaining -= 1
    result = String.fromCharCode(0x61 + (remaining % 26)) + result
    remaining = Math.floor(remaining / 26)
  }
  return upper ? result.toUpperCase() : result
}

const CARDINAL_ONES = [
  'zero',
  'one',
  'two',
  'three',
  'four',
  'five',
  'six',
  'seven',
  'eight',
  'nine',
  'ten',
  'eleven',
  'twelve',
  'thirteen',
  'fourteen',
  'fifteen',
  'sixteen',
  'seventeen',
  'eighteen',
  'nineteen',
]
const CARDINAL_TENS = [
  '',
  '',
  'twenty',
  'thirty',
  'forty',
  'fifty',
  'sixty',
  'seventy',
  'eighty',
  'ninety',
]
const CARDINAL_SCALES = ['', 'thousand', 'million']
const ORDINAL_WORDS: Record<string, string> = {
  zero: 'zeroth',
  one: 'first',
  two: 'second',
  three: 'third',
  four: 'fourth',
  five: 'fifth',
  six: 'sixth',
  seven: 'seventh',
  eight: 'eighth',
  nine: 'ninth',
  ten: 'tenth',
  eleven: 'eleventh',
  twelve: 'twelfth',
  thirteen: 'thirteenth',
  fourteen: 'fourteenth',
  fifteen: 'fifteenth',
  sixteen: 'sixteenth',
  seventeen: 'seventeenth',
  eighteen: 'eighteenth',
  nineteen: 'nineteenth',
  twenty: 'twentieth',
  thirty: 'thirtieth',
  forty: 'fortieth',
  fifty: 'fiftieth',
  sixty: 'sixtieth',
  seventy: 'seventieth',
  eighty: 'eightieth',
  ninety: 'ninetieth',
  hundred: 'hundredth',
  thousand: 'thousandth',
  million: 'millionth',
}

function cardinalBelowThousand(value: number): string {
  if (value < 20) return CARDINAL_ONES[value]!
  if (value < 100) {
    const tens = CARDINAL_TENS[Math.floor(value / 10)]!
    const ones = value % 10
    return ones === 0 ? tens : `${tens}-${CARDINAL_ONES[ones]!}`
  }
  const hundreds = CARDINAL_ONES[Math.floor(value / 100)]!
  const rest = value % 100
  return rest === 0 ? `${hundreds} hundred` : `${hundreds} hundred ${cardinalBelowThousand(rest)}`
}

function cardinalWords(value: number): string | undefined {
  if (!Number.isInteger(value) || value < 0 || value > 999_999_999) return undefined
  if (value === 0) return 'zero'
  let remaining = value
  let scale = 0
  const parts: string[] = []
  while (remaining > 0) {
    const chunk = remaining % 1000
    if (chunk > 0) {
      const words = cardinalBelowThousand(chunk)
      const scaleName = CARDINAL_SCALES[scale]!
      parts.unshift(scaleName ? `${words} ${scaleName}` : words)
    }
    remaining = Math.floor(remaining / 1000)
    scale += 1
  }
  return parts.join(' ')
}

function capitalizeWords(words: string): string {
  return `${words.charAt(0).toUpperCase()}${words.slice(1)}`
}

function ordinalSuffix(value: number): string | undefined {
  if (!Number.isInteger(value) || value < 0) return undefined
  const mod100 = value % 100
  const suffix =
    mod100 >= 11 && mod100 <= 13
      ? 'th'
      : value % 10 === 1
        ? 'st'
        : value % 10 === 2
          ? 'nd'
          : value % 10 === 3
            ? 'rd'
            : 'th'
  return `${value}${suffix}`
}

function ordinalTextWords(value: number): string | undefined {
  const words = cardinalWords(value)
  if (!words) return undefined
  const lastStart = words.lastIndexOf(' ') + 1
  const lastHyphen = words.lastIndexOf('-') + 1
  const wordStart = Math.max(lastStart, lastHyphen)
  const last = words.slice(wordStart)
  const ordinal = ORDINAL_WORDS[last]
  if (!ordinal) return undefined
  return capitalizeWords(`${words.slice(0, wordStart)}${ordinal}`)
}

export function formatNumber(value: number, format: NumberFormat): string | undefined {
  if (format === 'decimal') return String(value)
  if (format === 'decimalZero') return String(value).padStart(2, '0')
  if (format === 'decimalEnclosedCircle') {
    const integer = Math.trunc(value)
    if (integer >= 1 && integer <= 20) return String.fromCodePoint(0x2460 + integer - 1)
    if (integer >= 21 && integer <= 35) return String.fromCodePoint(0x3251 + integer - 21)
    if (integer >= 36 && integer <= 50) return String.fromCodePoint(0x32b1 + integer - 36)
    return String(value)
  }
  if (format === 'upperRoman') return numberToRoman(value, true) || undefined
  if (format === 'lowerRoman') return numberToRoman(value, false) || undefined
  if (format === 'upperLetter') return numberToLetters(value, true) || undefined
  if (format === 'lowerLetter') return numberToLetters(value, false) || undefined
  if (format === 'ordinal') return ordinalSuffix(value)
  if (format === 'cardinalText') {
    const words = cardinalWords(value)
    return words === undefined ? undefined : capitalizeWords(words)
  }
  if (format === 'ordinalText') return ordinalTextWords(value)
  return undefined
}
