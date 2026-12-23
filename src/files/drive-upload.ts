import type GraphClient from '../graph-client.js';
import { backoffDelayMs, parseRetryAfterMs } from '../lib/graph-resilience.js';

/** A multiple of 320 KiB, as Graph requires, in its recommended 5-10 MiB range. */
export const CHUNK_BYTES = 320 * 1024 * 16;
const MAX_ATTEMPTS = 4;
const CHUNK_TIMEOUT_MS = 100_000;
/** A download that delivers nothing for this long has stalled. */
const READ_TIMEOUT_MS = 60_000;

export interface DriveCopy {
  /** Graph path that answers with the raw bytes. */
  source: string;
  sessionPath: string;
  conflictBehavior: string;
  maxBytes: number;
}

export interface DriveItemResult {
  id?: string;
  name?: string;
  sizeBytes: number;
  webUrl?: string;
}

const tooLarge = (maxBytes: number) =>
  new Error(`The file is larger than the ${Math.floor(maxBytes / 1024 / 1024)} MB limit.`);

async function* readStream(body: ReadableStream<Uint8Array>): AsyncGenerator<Uint8Array> {
  const reader = body.getReader();
  let finished = false;
  try {
    while (true) {
      let timer: ReturnType<typeof setTimeout> | undefined;
      const stalled = new Promise<never>((_, reject) => {
        timer = setTimeout(() => reject(new Error('The download stalled.')), READ_TIMEOUT_MS);
      });
      const { done, value } = await Promise.race([reader.read(), stalled]).finally(() =>
        clearTimeout(timer)
      );
      if (done) {
        finished = true;
        return;
      }
      yield value;
    }
  } finally {
    // An abandoned stream would hold its socket open
    if (!finished) await reader.cancel().catch(() => undefined);
  }
}

async function open(graphClient: GraphClient, source: string) {
  const { body, contentLength } = await graphClient.downloadStream(source);
  return { body: body as ReadableStream<Uint8Array>, contentLength };
}

/**
 * Exact byte length of the source. The size Graph lists for an attachment includes
 * overhead, and an upload session needs the real one, so when the download does not
 * declare its length the bytes are counted in a first pass and dropped.
 */
async function measure(graphClient: GraphClient, source: string, maxBytes: number) {
  const first = await open(graphClient, source);
  if (first.contentLength !== null) return { size: first.contentLength, body: first.body };
  let size = 0;
  for await (const piece of readStream(first.body)) {
    size += piece.byteLength;
    if (size > maxBytes) throw tooLarge(maxBytes);
  }
  return { size, body: null };
}

async function putChunk(url: string, chunk: Buffer, start: number, total: number) {
  const range = `bytes ${start}-${start + chunk.length - 1}/${total}`;
  for (let attempt = 1; ; attempt += 1) {
    let response: Response | undefined;
    let failure: string;
    try {
      // No Authorization header: the URL is pre-authenticated and Graph answers 401 to one
      response = await fetch(url, {
        method: 'PUT',
        headers: { 'Content-Range': range, 'Content-Type': 'application/octet-stream' },
        // Not copied: the caller refills the buffer only after this chunk is answered
        body: chunk as unknown as BodyInit,
        signal: AbortSignal.timeout(CHUNK_TIMEOUT_MS),
      });
      if (response.ok) return response;
      failure = `HTTP ${response.status}`;
      const code = await response
        .json()
        .then((b: { error?: { code?: string } }) => b?.error?.code)
        .catch(() => undefined);
      if (code === 'nameAlreadyExists') {
        throw new FinalUploadError('A file with that name already exists.');
      }
      if (response.status !== 429 && response.status < 500) {
        throw new FinalUploadError(`The upload was refused (${code ?? failure}).`);
      }
    } catch (err) {
      if (err instanceof FinalUploadError) throw err;
      // Never the URL: it is a credential
      failure = 'network error';
    }
    if (attempt >= MAX_ATTEMPTS) throw new Error(`The upload failed (${failure}).`);
    const delay =
      parseRetryAfterMs(response?.headers.get('retry-after')) ??
      backoffDelayMs(attempt, 200, 5_000);
    await new Promise((resolve) => setTimeout(resolve, delay));
  }
}

class FinalUploadError extends Error {}

/**
 * Stream a Graph byte resource into a drive through an upload session, holding no more
 * than about two chunks at a time and nothing on disk. The session is cancelled on any
 * failure, so a partial file never appears.
 */
export async function copyStreamToDrive(
  graphClient: GraphClient,
  { source, sessionPath, conflictBehavior, maxBytes }: DriveCopy
): Promise<DriveItemResult> {
  const { size, body: opened } = await measure(graphClient, source, maxBytes);
  if (size === 0 || size > maxBytes) {
    await opened?.cancel().catch(() => undefined);
    throw size === 0 ? new Error('The attachment is empty (0 bytes).') : tooLarge(maxBytes);
  }

  let uploadUrl: string | undefined;
  let body = opened;
  try {
    const session = (await graphClient.makeRequest(sessionPath, {
      method: 'POST',
      body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': conflictBehavior } }),
    })) as { uploadUrl?: string };
    uploadUrl = session?.uploadUrl;
    if (!uploadUrl) throw new Error('Microsoft Graph returned no upload session.');

    body ??= (await open(graphClient, source)).body;
    const stream = readStream(body);
    // From here readStream owns the body and cancels it on failure
    body = null;

    const buffer = Buffer.allocUnsafe(Math.min(CHUNK_BYTES, size));
    let filled = 0;
    let sent = 0;
    let last: Response | undefined;
    for await (const piece of stream) {
      if (sent + filled + piece.byteLength > size) {
        throw new Error('The attachment was longer than expected.');
      }
      for (let at = 0; at < piece.byteLength; ) {
        const take = Math.min(buffer.length - filled, piece.byteLength - at);
        buffer.set(piece.subarray(at, at + take), filled);
        filled += take;
        at += take;
        // The final chunk waits for the end of the stream, so a file is only
        // completed once every byte is known to have arrived
        if (filled === buffer.length && sent + filled < size) {
          last = await putChunk(uploadUrl, buffer, sent, size);
          await last.body?.cancel();
          sent += filled;
          filled = 0;
        }
      }
    }
    if (sent + filled !== size) throw new Error('The attachment ended before all of it arrived.');
    last = await putChunk(uploadUrl, buffer.subarray(0, filled), sent, size);
    const item = (await last.json().catch(() => undefined)) as
      | { id?: string; name?: string; webUrl?: string }
      | undefined;
    if (last.status === 202 || !item?.id) {
      throw new Error('Microsoft Graph did not confirm the finished file.');
    }
    return { id: item.id, name: item.name, sizeBytes: size, webUrl: item.webUrl };
  } catch (err) {
    await body?.cancel().catch(() => undefined);
    if (uploadUrl) {
      await fetch(uploadUrl, { method: 'DELETE', signal: AbortSignal.timeout(10_000) }).catch(
        () => undefined
      );
    }
    throw err;
  }
}
