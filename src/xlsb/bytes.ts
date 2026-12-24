const LONGEST_HEADER = 6;
const AUTOMATIC_COLOR = [0, 0, 0, 0, 0, 0, 0, 0];
const RGB_COLOR_TYPE = 0x05;
const OPAQUE = 0xff;

export const stringSize = (text: string): number => 4 + text.length * 2;

export class ByteWriter {
  length = 0;
  private buffer = new Uint8Array(1 << 12);
  private view = new DataView(this.buffer.buffer);

  record(type: number, size = 0): this {
    this.reserve(size + LONGEST_HEADER);
    if (type < 0x80) {
      this.u8(type);
    } else {
      this.u8((type & 0x7f) | 0x80);
      this.u8(type >> 7);
    }
    let remaining = size;
    do {
      const low = remaining & 0x7f;
      remaining >>>= 7;
      this.u8(remaining ? low | 0x80 : low);
    } while (remaining);
    return this;
  }

  u8(value: number): this {
    this.buffer[this.length++] = value;
    return this;
  }

  u16(value: number): this {
    this.view.setUint16(this.length, value, true);
    this.length += 2;
    return this;
  }

  u32(value: number): this {
    this.view.setUint32(this.length, value >>> 0, true);
    this.length += 4;
    return this;
  }

  f64(value: number): this {
    this.view.setFloat64(this.length, value, true);
    this.length += 8;
    return this;
  }

  string(text: string): this {
    this.u32(text.length);
    for (let index = 0; index < text.length; index++) {
      this.view.setUint16(this.length, text.charCodeAt(index), true);
      this.length += 2;
    }
    return this;
  }

  color(argb?: string): this {
    if (!argb) {
      for (const byte of AUTOMATIC_COLOR) this.u8(byte);
      return this;
    }
    this.u8(RGB_COLOR_TYPE).u8(0).u16(0);
    for (const offset of [2, 4, 6]) this.u8(parseInt(argb.slice(offset, offset + 2), 16));
    return this.u8(OPAQUE);
  }

  zeros(count: number): this {
    this.buffer.fill(0, this.length, this.length + count);
    this.length += count;
    return this;
  }

  bytes(): Uint8Array {
    return this.buffer.slice(0, this.length);
  }

  private reserve(size: number): void {
    if (this.length + size <= this.buffer.length) return;
    let capacity = this.buffer.length * 2;
    while (capacity < this.length + size) capacity *= 2;
    const grown = new Uint8Array(capacity);
    grown.set(this.buffer.subarray(0, this.length));
    this.buffer = grown;
    this.view = new DataView(grown.buffer);
  }
}
