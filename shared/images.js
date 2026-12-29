// Only inert raster formats are accepted. SVG can contain script and external
// references, so images are embedded as PNG, JPEG, or GIF data URLs.
export const MAX_IMAGE_BYTES = 8 * 1024 * 1024;
const IMAGE_TYPES = new Map([
  ['image/png', 'png'],
  ['image/jpeg', 'jpg'],
  ['image/gif', 'gif'],
]);

function validDimensions(mime, base64) {
  if (mime === 'image/gif') {
    let gif;
    try { gif = atob(base64); } catch { return false; }
    const le = (i) => gif.charCodeAt(i) + gif.charCodeAt(i + 1) * 256;
    if (gif.length < 13 || !['GIF87a', 'GIF89a'].includes(gif.slice(0, 6))) return false;
    const width = le(6), height = le(8), flags = gif.charCodeAt(10);
    if (!width || !height || width > 16384 || height > 16384 || width * height > 36000000) return false;
    let i = 13 + (flags & 128 ? 3 * (2 << (flags & 7)) : 0), frames = 0, pixels = 0;
    const skipBlocks = () => {
      while (i < gif.length) {
        const size = gif.charCodeAt(i++);
        if (!size) return true;
        i += size;
      }
      return false;
    };
    while (i < gif.length) {
      const tag = gif.charCodeAt(i++);
      if (tag === 0x3b) return frames > 0;
      if (tag === 0x21) {
        if (i >= gif.length) return false;
        i++;
        if (!skipBlocks()) return false;
      } else if (tag === 0x2c) {
        if (i + 9 > gif.length) return false;
        const x = le(i), y = le(i + 2), w = le(i + 4), h = le(i + 6), local = gif.charCodeAt(i + 8);
        pixels += w * h;
        if (!w || !h || x + w > width || y + h > height || ++frames > 100 || pixels > 72000000) return false;
        i += 9 + (local & 128 ? 3 * (2 << (local & 7)) : 0);
        if (i >= gif.length || gif.charCodeAt(i) < 2 || gif.charCodeAt(i) > 8) return false;
        i++;
        if (!skipBlocks()) return false;
      } else return false;
    }
    return false;
  }
  // Inspect only the header, before a browser or encoder allocates decoded pixels.
  let bytes;
  const headerLength = mime === 'image/jpeg' ? 349524 : 44;
  try { bytes = atob(base64.slice(0, headerLength)); } catch { return false; }
  const u16 = (i) => bytes.charCodeAt(i) * 256 + bytes.charCodeAt(i + 1);
  const u32 = (i) => u16(i) * 65536 + u16(i + 2);
  const valid = (w, h) => w > 0 && h > 0 && w <= 16384 && h <= 16384 && w * h <= 36000000;
  if (mime === 'image/png') return bytes.length >= 24 && bytes.slice(0, 8) === '\x89PNG\r\n\x1a\n' && bytes.slice(12, 16) === 'IHDR' && valid(u32(16), u32(20));
  if (bytes.length < 4 || u16(0) !== 0xffd8) return false;
  for (let i = 2; i + 3 < bytes.length;) {
    if (bytes.charCodeAt(i++) !== 0xff) return false;
    while (i < bytes.length && bytes.charCodeAt(i) === 0xff) i++;
    const marker = bytes.charCodeAt(i++);
    if (marker === 0xda || marker === 0xd9 || i + 1 >= bytes.length) return false;
    const size = u16(i);
    if (size < 2 || i + size > bytes.length) return false;
    if ([0xc0, 0xc1, 0xc2, 0xc3, 0xc5, 0xc6, 0xc7, 0xc9, 0xca, 0xcb, 0xcd, 0xce, 0xcf].includes(marker)) {
      return size >= 8 && valid(u16(i + 5), u16(i + 3));
    }
    i += size;
  }
  return false;
}

export function parseImageDataUrl(value) {
  const match = /^data:(image\/(?:png|jpeg|gif));base64,([A-Za-z0-9+/]*={0,2})$/.exec(String(value || ''));
  if (!match || !IMAGE_TYPES.has(match[1]) || !match[2]) return null;
  const bytes = Math.floor(match[2].length * 3 / 4) - (match[2].endsWith('==') ? 2 : match[2].endsWith('=') ? 1 : 0);
  if (bytes < 1 || bytes > MAX_IMAGE_BYTES) return null;
  if (!validDimensions(match[1], match[2])) return null;
  return { mime: match[1], ext: IMAGE_TYPES.get(match[1]), base64: match[2], bytes };
}

export function imageDataUrl(mime, bytes) {
  const ext = [...IMAGE_TYPES.keys()].includes(mime) ? mime : null;
  if (!ext || !bytes?.length || bytes.length > MAX_IMAGE_BYTES) return '';
  const url = `data:${ext};base64,${Buffer.from(bytes).toString('base64')}`;
  return parseImageDataUrl(url) ? url : '';
}
