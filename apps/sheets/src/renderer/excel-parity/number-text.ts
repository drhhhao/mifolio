/**
 * How Excel turns a number into text ("a"&x, LEN, LEFT, ...): at most 15
 * significant digits, written out while that takes no more than 20 characters,
 * scientific notation otherwise.
 */
export function excelNumberText(value: number): string {
  if (!Number.isFinite(value)) return String(value)
  if (value === 0) return '0'
  const sign = value < 0 ? '-' : ''
  const [mantissa, exponentText] = Math.abs(value).toExponential(14).split('e')
  const exponent = Number(exponentText)
  const digits = mantissa!.replace('.', '').replace(/0+$/, '')
  let plain: string
  if (exponent < 0) plain = `0.${'0'.repeat(-exponent - 1)}${digits}`
  else if (digits.length <= exponent + 1) plain = digits + '0'.repeat(exponent + 1 - digits.length)
  else plain = `${digits.slice(0, exponent + 1)}.${digits.slice(exponent + 1)}`
  if (plain.length <= 20) return sign + plain
  const fraction = digits.length > 1 ? `.${digits.slice(1)}` : ''
  const magnitude = String(Math.abs(exponent)).padStart(2, '0')
  return `${sign}${digits[0]}${fraction}E${exponent < 0 ? '-' : '+'}${magnitude}`
}

/// A numeric literal keeps only 15 digits, the rest become zeros (Excel
/// truncates at entry, so 12345678901234567890 is 12345678901234500000).
export function excelNumberLiteral(token: string): number {
  const match = /^(\d*)(?:\.(\d*))?([eE][+-]?\d+)?$/.exec(token)
  if (!match) return Number(token)
  const [, whole = '', fraction = '', exponent = ''] = match
  if (whole.length + fraction.length <= 15) return Number(token)
  let seen = 0
  const truncate = (digits: string) =>
    Array.from(digits, (digit) => {
      if (seen === 0 && digit === '0') return digit
      seen += 1
      return seen > 15 ? '0' : digit
    }).join('')
  return Number(`${truncate(whole) || '0'}.${truncate(fraction) || '0'}${exponent}`)
}
