const stripTrailingDecimalZeros = (text: string): string =>
  text.includes('.') ? text.replace(/(?:\.0*|(\.\d*[1-9])0+)$/, '$1') : text;

const normalizeExponent = (text: string): string =>
  text.includes('E')
    ? text.replace(/(?:\.0*|(\.\d*[1-9])0+)E/, '$1E').replace(/(E[+-])(\d)$/, '$10$2')
    : text;

const fitsGeneralWidth = (text: string, value: number): boolean =>
  text.length <= (value < 0 ? 12 : 11);

const smallMagnitude = (value: number): string => {
  const fixed = stripTrailingDecimalZeros(value.toFixed(12));
  if (fitsGeneralWidth(fixed, value)) return fixed;
  const precise = value.toPrecision(10);
  return fitsGeneralWidth(precise, value) ? precise : value.toExponential(5);
};

const largeMagnitude = (value: number): string => {
  const fixed = stripTrailingDecimalZeros(value.toFixed(11));
  return !fitsGeneralWidth(fixed, value) || fixed === '0' || fixed === '-0'
    ? value.toPrecision(6)
    : fixed;
};

export const generalNumber = (value: number): string => {
  if (Number.isNaN(value)) return '#NUM!';
  if (!Number.isFinite(value)) return '#DIV/0!';
  if (Number.isInteger(value) && Math.abs(value) < 2 ** 31) return String(value);
  const magnitude = Math.floor(Math.log10(Math.abs(value)));
  const text =
    magnitude >= -4 && magnitude <= -1
      ? value.toPrecision(10 + magnitude)
      : Math.abs(magnitude) <= 9
        ? smallMagnitude(value)
        : magnitude === 10
          ? value.toFixed(10).slice(0, 12)
          : largeMagnitude(value);
  return stripTrailingDecimalZeros(normalizeExponent(text.toUpperCase()));
};
