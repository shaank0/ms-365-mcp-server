import { describe, expect, it } from 'vitest';
import { decodeUploadBody } from '../lib/binary-body.js';

describe('decodeUploadBody', () => {
  const bytes = Buffer.from('some file content, 27 bytes');
  const body = bytes.toString('base64');

  it('decodes good content, with or without line breaks and a size', () => {
    expect(decodeUploadBody(body)).toEqual({ bytes });
    expect(decodeUploadBody(body.replace(/(.{8})/g, '$1\r\n'), bytes.length)).toEqual({ bytes });
    expect(decodeUploadBody(bytes.toString('base64url'))).toEqual({ bytes });
  });

  it.each([undefined, null, '', '  \n', {}])('refuses an empty body: %j', (empty) => {
    expect(decodeUploadBody(empty)).toEqual({ error: expect.stringContaining('body is empty') });
  });

  it.each(['/tmp/IMG_7012.jpeg', 'data:image/png;base64,AAAA', 'AAAAA', 'AA=A'])(
    'refuses what is not base64: %s',
    (bad) => {
      expect(decodeUploadBody(bad)).toEqual({ error: expect.stringContaining('not valid base64') });
    }
  );

  it('refuses content that was cut off', () => {
    expect(decodeUploadBody(body.slice(0, 16), bytes.length)).toEqual({
      error: expect.stringContaining('decodes to 12 bytes but sizeBytes says 27'),
    });
  });
});
