import { readFileSync } from 'fs';
import express from 'express';
import type { AddressInfo } from 'net';
import { afterEach, describe, expect, it } from 'vitest';
import { MAX_REQUEST_BODY_BYTES, requestTooLarge } from '../src/server.js';

describe('request body limit', () => {
  let close: (() => void) | undefined;
  afterEach(() => close?.());

  async function post(bytes: number) {
    const app = express();
    app.use(express.json({ limit: MAX_REQUEST_BODY_BYTES }));
    app.use(requestTooLarge);
    app.post('/mcp', (_req, res) => void res.json({ ok: true }));
    const server = app.listen(0, '127.0.0.1');
    close = () => server.close();
    await new Promise((resolve) => server.once('listening', resolve));
    return fetch(`http://127.0.0.1:${(server.address() as AddressInfo).port}/mcp`, {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ body: 'A'.repeat(bytes) }),
    });
  }

  it('accepts everything the gateway lets through (1 MiB)', async () => {
    expect((await post(1024 * 1024 - 20)).status).toBe(200);
  });

  it('refuses more, naming the tools that take larger files', async () => {
    const response = await post(1_200_000);
    expect(response.status).toBe(413);
    expect((await response.json()).error_description).toContain('save-mail-attachments-to-drive');
  });

  it('is what the server uses', () => {
    const source = readFileSync(new URL('../src/server.ts', import.meta.url), 'utf8');
    expect(source).toContain('express.json({ limit: MAX_REQUEST_BODY_BYTES })');
    expect(source).toContain('app.use(requestTooLarge)');
  });
});
