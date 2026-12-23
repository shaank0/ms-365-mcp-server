import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type GraphClient from '../../graph-client.js';
import { CHUNK_BYTES } from '../drive-upload.js';
import { driveFileName, saveMailAttachmentsTool, uniqueName } from '../save-mail-attachments.js';

type Att = {
  id: string;
  name?: string;
  isInline?: boolean;
  type?: string;
  bytes?: Buffer;
  declare?: boolean;
  /** Bytes the second read delivers, when it differs from the first */
  second?: Buffer;
};
const UPLOAD = 'https://upload.example/session';

function streamOf(bytes: Buffer): ReadableStream<Uint8Array> {
  let at = 0;
  return new ReadableStream({
    pull(controller) {
      if (at >= bytes.length) return controller.close();
      controller.enqueue(new Uint8Array(bytes.subarray(at, at + 700_001)));
      at += 700_001;
    },
  });
}

function setup(attachments: Att[], put?: (n: number) => Response | undefined) {
  const sessions: Array<{ path: string; body: any }> = [];
  const files: Array<{ range: string; auth: boolean; bytes: Buffer }>[] = [];
  const cancelled: string[] = [];
  const reads: Record<string, number> = {};
  let puts = 0;
  const graphClient = {
    makeRequest: vi.fn(async (path: string, options?: any) => {
      if (path.startsWith('/me/messages/')) {
        return {
          value: attachments.map((a) => ({
            '@odata.type': a.type ?? '#microsoft.graph.fileAttachment',
            id: a.id,
            name: a.name,
            isInline: a.isInline ?? false,
          })),
        };
      }
      sessions.push({ path, body: JSON.parse(options.body) });
      files.push([]);
      return { uploadUrl: `${UPLOAD}/${sessions.length - 1}` };
    }),
    downloadStream: vi.fn(async (path: string) => {
      const a = attachments.find((x) => path.includes(`/attachments/${x.id}/`))!;
      reads[a.id] = (reads[a.id] ?? 0) + 1;
      const bytes = (reads[a.id] > 1 && a.second) || a.bytes!;
      return {
        body: streamOf(bytes),
        contentLength: a.declare === false ? null : a.bytes!.length,
      };
    }),
  } as unknown as GraphClient;
  vi.stubGlobal(
    'fetch',
    vi.fn(async (url: string, init: any) => {
      if (init.method === 'DELETE') {
        cancelled.push(url);
        return new Response(null, { status: 204 });
      }
      const custom = put?.(puts++);
      if (custom) return custom;
      const n = Number(url.split('/').pop());
      const range = init.headers['Content-Range'] as string;
      files[n].push({
        range,
        auth: 'Authorization' in init.headers,
        bytes: Buffer.from(init.body),
      });
      const [, end, total] = /-(\d+)\/(\d+)$/.exec(range)!;
      if (Number(end) + 1 < Number(total)) return new Response('{}', { status: 202 });
      return new Response(
        JSON.stringify({ id: `item${n}`, name: `saved${n}`, webUrl: `https://sp/${n}` }),
        { status: 201 }
      );
    })
  );
  const run = async (params: Record<string, unknown> = {}) => {
    const result = await saveMailAttachmentsTool.execute(
      { messageId: 'AAMk=', driveId: 'b!d1', folderId: 'F1', ...params },
      { graphClient }
    );
    return { result, json: JSON.parse(result.content[0].text) };
  };
  return { run, sessions, files, cancelled, graphClient };
}

const noise = (n: number) => Buffer.from(Uint8Array.from({ length: n }, (_, i) => (i * 31) % 251));

describe('save-mail-attachments-to-drive', () => {
  beforeEach(() => {
    delete process.env.MS365_MCP_REQUIRE_CONFIRM;
  });
  afterEach(() => {
    vi.unstubAllGlobals();
    vi.restoreAllMocks();
    delete process.env.MS365_MCP_REQUIRE_CONFIRM;
  });

  it.each([
    ['one byte', 1],
    ['a 2.2 MB photo', 2_200_000],
    ['exactly one chunk', CHUNK_BYTES],
    ['one byte over a chunk', CHUNK_BYTES + 1],
    ['a 12 MB file', 12_000_000],
  ])('copies %s byte for byte', async (_label, size) => {
    const bytes = noise(size);
    const { run, files, sessions } = setup([{ id: 'a1', name: 'Door (1004).jpg', bytes }]);
    const { json, result } = await run();
    expect(result.isError).toBeUndefined();
    expect(json.saved).toEqual([
      { attachmentId: 'a1', id: 'item0', name: 'saved0', sizeBytes: size, webUrl: 'https://sp/0' },
    ]);
    expect(Buffer.concat(files[0].map((c) => c.bytes)).equals(bytes)).toBe(true);
    for (const c of files[0].slice(0, -1)) expect(c.bytes.length % (320 * 1024)).toBe(0);
    expect(files[0].some((c) => c.auth)).toBe(false);
    expect(sessions[0].path).toBe('/drives/b!d1/items/F1:/Door%20(1004).jpg:/createUploadSession');
    expect(sessions[0].body.item['@microsoft.graph.conflictBehavior']).toBe('rename');
  });

  it('measures the file first when the download does not declare its length', async () => {
    const bytes = noise(CHUNK_BYTES + 5);
    const { run, files, graphClient } = setup([{ id: 'a1', name: 'x.pdf', bytes, declare: false }]);
    const { json } = await run();
    expect(json.saved[0].sizeBytes).toBe(bytes.length);
    expect(Buffer.concat(files[0].map((c) => c.bytes)).equals(bytes)).toBe(true);
    expect(graphClient.downloadStream).toHaveBeenCalledTimes(2);
  });

  it('saves several in one call, leaving inline pictures out but reporting them', async () => {
    const { run, sessions } = setup([
      { id: 'a1', name: 'one.jpg', bytes: noise(10) },
      { id: 'a2', name: 'logo.png', isInline: true, bytes: noise(10) },
      { id: 'a3', name: 'two.jpg', bytes: noise(10) },
    ]);
    const { json } = await run();
    expect(json.saved).toHaveLength(2);
    expect(json.skippedInline).toEqual([{ attachmentId: 'a2', name: 'logo.png' }]);
    expect(sessions).toHaveLength(2);
  });

  it('saves an inline picture when it is asked for, and reports unknown ids', async () => {
    const { run } = setup([{ id: 'a2', name: 'p.png', isInline: true, bytes: noise(10) }]);
    const { json } = await run({ attachmentIds: ['a2', 'nope'] });
    expect(json.saved).toHaveLength(1);
    expect(json.failed).toEqual([
      { attachmentId: 'nope', error: expect.stringContaining('no attachment') },
    ]);
  });

  it.each([
    ['shorter', noise(50), 'ended before'],
    ['longer', noise(200), 'longer than expected'],
  ])('cancels the upload when the file turns out %s', async (_l, second, error) => {
    const { run, cancelled, files } = setup([
      { id: 'a1', name: 'x', bytes: noise(100), declare: false, second },
    ]);
    const { json, result } = await run();
    expect(result.isError).toBe(true);
    expect(json.failed[0].error).toContain(error);
    expect(files[0]).toHaveLength(0);
    expect(cancelled).toEqual([`${UPLOAD}/0`]);
  });

  it('never creates an empty file', async () => {
    const { run, sessions } = setup([{ id: 'a1', name: 'x', bytes: Buffer.alloc(0) }]);
    const { json } = await run();
    expect(json.failed[0].error).toContain('empty');
    expect(sessions).toHaveLength(0);
  });

  it('explains attached emails and cloud links, and still saves the rest', async () => {
    const { run } = setup([
      { id: 'a1', name: 'FW', type: '#microsoft.graph.itemAttachment' },
      { id: 'a2', name: 'Link', type: '#microsoft.graph.referenceAttachment' },
      { id: 'a3', name: 'ok.pdf', bytes: noise(10) },
    ]);
    const { json, result } = await run();
    expect(json.saved).toHaveLength(1);
    expect(json.failed).toHaveLength(2);
    expect(result.isError).toBeUndefined();
  });

  it('retries a throttled chunk', async () => {
    const { run } = setup([{ id: 'a1', name: 'x', bytes: noise(10) }], (n) =>
      n === 0 ? new Response('', { status: 429, headers: { 'retry-after': '0' } }) : undefined
    );
    expect((await run()).json.saved).toHaveLength(1);
  });

  it('reports a name conflict without leaking the upload URL', async () => {
    const { run } = setup([{ id: 'a1', name: 'x', bytes: noise(10) }], () =>
      Response.json({ error: { code: 'nameAlreadyExists' } }, { status: 409 })
    );
    const { result } = await run({ conflictBehavior: 'fail' });
    expect(result.content[0].text).toContain('already exists');
    expect(result.content[0].text).not.toContain(UPLOAD);
  });

  it('keeps same-named attachments apart when replacing', async () => {
    const { run, sessions } = setup([
      { id: 'a1', name: 'image.png', bytes: noise(1) },
      { id: 'a2', name: 'Image.png', bytes: noise(2) },
    ]);
    await run({ conflictBehavior: 'replace' });
    expect(sessions[1].path).toContain('Image%20(2).png');
  });

  it('starts no more files once the time budget is spent', async () => {
    let now = 1_000;
    vi.spyOn(Date, 'now').mockImplementation(() => now);
    const { run } = setup(
      [
        { id: 'a1', name: 'a', bytes: noise(1) },
        { id: 'a2', name: 'b', bytes: noise(1) },
      ],
      () => {
        now += 200_000;
        return undefined;
      }
    );
    const { json } = await run();
    expect(json.saved).toHaveLength(1);
    expect(json.notAttempted).toEqual([{ attachmentId: 'a2', name: 'b' }]);
  });

  it('runs at most two copies at once across callers', async () => {
    let active = 0;
    let peak = 0;
    const { run, graphClient } = setup([{ id: 'a1', name: 'a', bytes: noise(5) }]);
    const original = graphClient.downloadStream.bind(graphClient);
    graphClient.downloadStream = (async (p: string) => {
      peak = Math.max(peak, ++active);
      await new Promise((r) => setTimeout(r, 15));
      active -= 1;
      return original(p);
    }) as any;
    const results = await Promise.all(Array.from({ length: 8 }, () => run()));
    expect(results.every((r) => r.json.saved.length === 1)).toBe(true);
    expect(peak).toBe(2);
  });

  it('honours the confirm gate and refuses dot-segment ids', async () => {
    const { run, graphClient } = setup([]);
    expect((await run({ driveId: '..' })).result.isError).toBe(true);
    process.env.MS365_MCP_REQUIRE_CONFIRM = 'true';
    expect((await run()).json.error).toBe('confirmation_required');
    expect(graphClient.makeRequest).not.toHaveBeenCalled();
  });

  it('cleans names SharePoint refuses', () => {
    expect(driveFileName(' a/b:c?.pdf ')).toBe('a_b_c_.pdf');
    expect(driveFileName('report. ')).toBe('report');
    expect(driveFileName(undefined)).toBe('attachment');
    expect(uniqueName('a', new Set(['a', 'a (2)']))).toBe('a (3)');
  });
});
