/** Checks a base64 upload body before it is written, and decodes it. */
export const SIZE_BYTES_PARAM_DESCRIPTION =
  'Exact size of the original file in bytes, before base64 encoding. Always pass it: the upload is refused when the decoded body does not match, instead of saving a cut-off file.';

export function decodeUploadBody(
  body: unknown,
  sizeBytes?: unknown
): { bytes: Buffer } | { error: string } {
  if (typeof body !== 'string' || body.trim() === '') {
    return {
      error:
        'Nothing was uploaded: body is empty. Pass the file content as base64 in body. If the file is too large to pass that way, do not send an empty body.',
    };
  }
  const compact = body.replace(/\s+/g, '');
  if (!/^[A-Za-z0-9+/_-]+={0,2}$/.test(compact) || compact.replace(/=+$/, '').length % 4 === 1) {
    return {
      error:
        'Nothing was uploaded: body is not valid base64. Pass the file content itself, not a path, URL or data: prefix. If it was valid when built, it was cut off on the way.',
    };
  }
  const bytes = Buffer.from(compact, 'base64');
  if (sizeBytes !== undefined && bytes.length !== Number(sizeBytes)) {
    return {
      error: `Nothing was uploaded: body decodes to ${bytes.length} bytes but sizeBytes says ${String(sizeBytes)}. The content was probably cut off on the way.`,
    };
  }
  return { bytes };
}
