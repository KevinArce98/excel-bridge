const MAX_RECORD_DATA = 8224;
const CONTINUE = 0x003c;

export const isWideText = (text: string): boolean => {
  for (let index = 0; index < text.length; index++) {
    if (text.charCodeAt(index) > 0xff) return true;
  }
  return false;
};

export class RecordWriter {
  private buffer = new Uint8Array(4096);
  private view = new DataView(this.buffer.buffer);
  private recordStart = -1;
  length = 0;

  private reserve(count: number) {
    if (this.length + count <= this.buffer.length) return;
    let size = this.buffer.length * 2;
    while (size < this.length + count) size *= 2;
    const grown = new Uint8Array(size);
    grown.set(this.buffer.subarray(0, this.length));
    this.buffer = grown;
    this.view = new DataView(grown.buffer);
  }

  u8(value: number): this {
    this.reserve(1);
    this.buffer[this.length++] = value;
    return this;
  }

  u16(value: number): this {
    this.reserve(2);
    this.view.setUint16(this.length, value, true);
    this.length += 2;
    return this;
  }

  u32(value: number): this {
    this.reserve(4);
    this.view.setUint32(this.length, value >>> 0, true);
    this.length += 4;
    return this;
  }

  f64(value: number): this {
    this.reserve(8);
    this.view.setFloat64(this.length, value, true);
    this.length += 8;
    return this;
  }

  bytes(data: ArrayLike<number>): this {
    this.reserve(data.length);
    this.buffer.set(data, this.length);
    this.length += data.length;
    return this;
  }

  zeros(count: number): this {
    this.reserve(count);
    this.buffer.fill(0, this.length, this.length + count);
    this.length += count;
    return this;
  }

  characters(text: string, wide: boolean, from = 0, to = text.length): this {
    this.reserve((to - from) * 2);
    for (let index = from; index < to; index++) {
      const code = text.charCodeAt(index);
      if (wide) {
        this.view.setUint16(this.length, code, true);
        this.length += 2;
      } else {
        this.buffer[this.length++] = code;
      }
    }
    return this;
  }

  shortString(text: string): this {
    const wide = isWideText(text);
    return this.u8(text.length)
      .u8(wide ? 1 : 0)
      .characters(text, wide);
  }

  longString(text: string): this {
    const wide = isWideText(text);
    return this.u16(text.length)
      .u8(wide ? 1 : 0)
      .characters(text, wide);
  }

  begin(type: number): this {
    this.end();
    this.u16(type).u16(0);
    this.recordStart = this.length;
    return this;
  }

  end(): this {
    if (this.recordStart < 0) return this;
    this.view.setUint16(this.recordStart - 2, this.length - this.recordStart, true);
    this.recordStart = -1;
    return this;
  }

  record(type: number, write?: (writer: this) => void): this {
    this.begin(type);
    write?.(this);
    return this.end();
  }

  get room(): number {
    return MAX_RECORD_DATA - (this.length - this.recordStart);
  }

  get offsetInRecord(): number {
    return this.length - this.recordStart + 4;
  }

  continueRecord(): this {
    return this.begin(CONTINUE);
  }

  continuedCharacters(text: string): this {
    const wide = isWideText(text);
    const width = wide ? 2 : 1;
    let position = 0;
    while (position < text.length) {
      let fits = Math.floor(this.room / width);
      if (fits === 0) {
        this.continueRecord().u8(wide ? 1 : 0);
        fits = Math.floor(this.room / width);
      }
      const next = Math.min(text.length, position + fits);
      this.characters(text, wide, position, next);
      position = next;
    }
    return this;
  }

  patchU32(offset: number, value: number): void {
    this.view.setUint32(offset, value >>> 0, true);
  }

  output(): Uint8Array {
    this.end();
    return this.buffer.subarray(0, this.length);
  }
}
