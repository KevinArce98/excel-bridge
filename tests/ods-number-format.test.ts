import { describe, expect, it } from 'vitest';
import { parseXmlElement } from '../src/reader/xml';
import type { XmlElement } from '../src/reader/xml';
import { dataStyleFormat, formatToDataStyle, isDateDataStyle } from '../src/ods/number-format';

const NS =
  'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0"';

const stylesOf = (xml: string): Map<string, XmlElement> => {
  const root = parseXmlElement(`<root ${NS}>${xml}</root>`);
  const styles = new Map<string, XmlElement>();
  for (const child of root.children) {
    if (typeof child !== 'string') styles.set(child.attributes['style:name'], child);
  }
  return styles;
};

const formatOf = (xml: string, name = 'N1'): string | undefined => {
  const styles = stylesOf(xml);
  return dataStyleFormat(styles.get(name) as XmlElement, mapped => styles.get(mapped));
};

describe('dataStyleFormat', () => {
  it.each([
    [
      '<number:number-style style:name="N1"><number:number number:min-integer-digits="1"/></number:number-style>',
      undefined,
    ],
    [
      '<number:number-style style:name="N1"><number:number/><number:text> units</number:text></number:number-style>',
      'General" units"',
    ],
    [
      '<number:number-style style:name="N1"><number:number number:grouping="true"/></number:number-style>',
      '#,##0',
    ],
    [
      '<number:number-style style:name="N1"><number:number number:decimal-places="3" loext:min-decimal-places="1" number:min-integer-digits="0"/></number:number-style>',
      '#.0##',
    ],
    [
      '<number:number-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="5" number:grouping="true"/></number:number-style>',
      '00,000',
    ],
    [
      '<number:number-style style:name="N1"><number:number number:decimal-places="1" number:min-integer-digits="1" number:display-factor="1000000"/><number:text>M</number:text></number:number-style>',
      '0.0,,"M"',
    ],
    [
      '<number:number-style style:name="N1"><number:number number:decimal-places="x" number:min-integer-digits="-1" number:display-factor="7"/></number:number-style>',
      '0',
    ],
    [
      '<number:number-style style:name="N1"><number:scientific-number number:decimal-places="2" number:min-integer-digits="1" number:min-exponent-digits="3"/></number:number-style>',
      '0.00E+000',
    ],
    [
      '<number:number-style style:name="N1"><number:fraction number:min-integer-digits="0" number:min-numerator-digits="2" number:min-denominator-digits="2"/></number:number-style>',
      '# ??/??',
    ],
    [
      '<number:number-style style:name="N1"><number:fraction number:min-numerator-digits="1" number:denominator-value="8"/></number:number-style>',
      '?/8',
    ],
    [
      '<number:percentage-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text> % off</number:text></number:percentage-style>',
      '0 %" off"',
    ],
    [
      '<number:text-style style:name="N1"><number:text>Code </number:text><number:text-content/></number:text-style>',
      '"Code "@',
    ],
    ['<number:boolean-style style:name="N1"><number:boolean/></number:boolean-style>', undefined],
    [
      '<number:date-style style:name="N1"><number:day-of-week number:style="long"/><number:text>, </number:text><number:month number:textual="true" number:style="long"/><number:text> </number:text><number:day/><number:text>, </number:text><number:year number:style="long"/></number:date-style>',
      'dddd, mmmm d, yyyy',
    ],
    [
      '<number:date-style style:name="N1"><number:day-of-week/><number:text> </number:text><number:month number:textual="true"/><number:quarter/><number:era/></number:date-style>',
      'ddd mmm',
    ],
    [
      '<number:time-style style:name="N1"><number:hours/><number:text>:</number:text><number:minutes/><number:text> </number:text><number:am-pm/></number:time-style>',
      'h:m AM/PM',
    ],
    [
      '<number:time-style style:name="N1" number:truncate-on-overflow="false"><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long" number:decimal-places="2"/></number:time-style>',
      '[mm]:ss.00',
    ],
    ['<number:time-style style:name="N1"><number:seconds/></number:time-style>', 's'],
    [
      '<number:date-style style:name="N1"><number:day number:style="long"/><number:text>.</number:text><number:month number:style="long"/><number:text>."at" </number:text><number:year/></number:date-style>',
      'dd.mm\\.\\"\\a\\t\\"\\ yy',
    ],
    [
      '<number:number-style style:name="N1"><style:text-properties fo:color="#123456"/><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>',
      '0.00',
    ],
    [
      '<number:number-style style:name="N1"><style:text-properties fo:color="#0000FF"/><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>',
      '[Blue]0.00',
    ],
    [
      '<number:number-style style:name="N1"><number:text></number:text></number:number-style>',
      undefined,
    ],
  ])('reads %s', (xml, expected) => {
    expect(formatOf(xml)).toBe(expected);
  });

  it('builds sections from style:map conditions', () => {
    const sections =
      '<number:number-style style:name="P"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>' +
      '<number:number-style style:name="M"><number:text>(</number:text><number:number number:decimal-places="2" number:min-integer-digits="1"/><number:text>)</number:text></number:number-style>';
    expect(
      formatOf(
        `${sections}<number:number-style style:name="N1"><number:text>zero</number:text><style:map style:condition="value()&gt;0" style:apply-style-name="P"/><style:map style:condition="value() &lt; 0" style:apply-style-name="M"/></number:number-style>`
      )
    ).toBe('0.00;(0.00);"zero"');
    expect(
      formatOf(
        `${sections}<number:number-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/><style:map style:condition="value()&lt;=0" style:apply-style-name="M"/></number:number-style>`
      )
    ).toBe('0;(0.00)');
    expect(
      formatOf(
        `${sections}<number:number-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/><style:map style:condition="value()=0" style:apply-style-name="P"/><style:map style:condition="value()&gt;=0" style:apply-style-name="Missing"/><style:map style:condition="value()&gt;=0" style:apply-style-name="N1"/><style:map/></number:number-style>`
      )
    ).toBe('0');
  });

  it('tells date and time styles from the others', () => {
    const styles = stylesOf(
      '<number:date-style style:name="D"/><number:time-style style:name="T"/><number:number-style style:name="N"/>'
    );
    expect(['D', 'T', 'N'].map(name => isDateDataStyle(styles.get(name)))).toEqual([
      true,
      true,
      false,
    ]);
    expect(isDateDataStyle(undefined)).toBe(false);
  });
});

describe('formatToDataStyle', () => {
  it.each([
    [
      '0.00',
      '<number:number-style style:name="N1"><number:number number:decimal-places="2" number:min-integer-digits="1"/></number:number-style>',
    ],
    [
      '#,##0',
      '<number:number-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1" number:grouping="true"/></number:number-style>',
    ],
    [
      '0.0#',
      '<number:number-style style:name="N1"><number:number number:decimal-places="2" loext:min-decimal-places="1" number:min-integer-digits="1"/></number:number-style>',
    ],
    [
      '#,##0,,',
      '<number:number-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1" number:grouping="true" number:display-factor="1000000"/></number:number-style>',
    ],
    [
      '0.00E+00',
      '<number:number-style style:name="N1"><number:scientific-number number:decimal-places="2" number:min-integer-digits="1" number:min-exponent-digits="2"/></number:number-style>',
    ],
    [
      '?/?',
      '<number:number-style style:name="N1"><number:fraction number:min-numerator-digits="1" number:min-denominator-digits="1"/></number:number-style>',
    ],
    [
      '0 %',
      '<number:percentage-style style:name="N1"><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text> %</number:text></number:percentage-style>',
    ],
    [
      '[Green]"<"0">"',
      '<number:number-style style:name="N1"><style:text-properties fo:color="#00ff00"/><number:text>&lt;</number:text><number:number number:decimal-places="0" number:min-integer-digits="1"/><number:text>&gt;</number:text></number:number-style>',
    ],
    [
      '[mm]:ss',
      '<number:time-style style:name="N1" number:truncate-on-overflow="false"><number:minutes number:style="long"/><number:text>:</number:text><number:seconds number:style="long"/></number:time-style>',
    ],
    [
      'm/d/yy h:mm',
      '<number:date-style style:name="N1"><number:month/><number:text>/</number:text><number:day/><number:text>/</number:text><number:year/><number:text> </number:text><number:hours/><number:text>:</number:text><number:minutes number:style="long"/></number:date-style>',
    ],
    [
      'ss.0 A/P',
      '<number:time-style style:name="N1"><number:seconds number:style="long" number:decimal-places="1"/><number:text> </number:text><number:am-pm/></number:time-style>',
    ],
    [
      'yyyy 0',
      '<number:date-style style:name="N1"><number:year number:style="long"/><number:text> </number:text></number:date-style>',
    ],
    ['General', undefined],
    [
      '[Red]General',
      '<number:number-style style:name="N1"><style:text-properties fo:color="#ff0000"/><number:number/></number:number-style>',
    ],
  ])('writes %s', (code, expected) => {
    expect(formatToDataStyle(code, 'N1')).toBe(expected);
  });
});
