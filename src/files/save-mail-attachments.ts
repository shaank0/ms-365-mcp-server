import { z } from 'zod';
import type GraphClient from '../graph-client.js';
import logger from '../logger.js';
import { CONFIRM_PARAM_DESCRIPTION } from '../lib/param-descriptions.js';
import { checkConfirmGate } from '../planner/confirm-gate.js';
import { paginate } from '../planner/graph.js';
import { ok, type McpResult } from '../planner/result.js';
import { copyStreamToDrive, type DriveItemResult } from './drive-upload.js';

/** Exchange Online accepts messages up to 150 MB, so no attachment is larger. */
const MAX_FILE_BYTES = 150 * 1024 * 1024;
const MAX_ATTACHMENTS = 200;
/** Copies running at once, across all callers. Node is slow to release what a copy has read: 3 peaked near 350 MB. */
const MAX_CONCURRENT_COPIES = 2;
/** No new file is started after this long, so the caller gets an answer before it times out. */
const TIME_BUDGET_MS = 120_000;

interface Attachment {
  '@odata.type'?: string;
  id: string;
  name?: string | null;
  isInline?: boolean;
}

let running = 0;
const waiting: Array<() => void> = [];

/** Run `fn` once a copy slot is free. A finishing copy hands its slot to the next in line. */
async function withCopySlot<T>(fn: () => Promise<T>): Promise<T> {
  if (running >= MAX_CONCURRENT_COPIES) await new Promise<void>((next) => waiting.push(next));
  else running += 1;
  try {
    return await fn();
  } finally {
    const next = waiting.shift();
    if (next) next();
    else running -= 1;
  }
}

/** Graph ids are used raw apart from "=", which its base64 ids contain. */
const segment = (id: string) => encodeURIComponent(id).replace(/%3D/g, '=');

/** SharePoint refuses these characters, and leading or trailing spaces and trailing dots. */
export function driveFileName(name: string | null | undefined): string {
  const cleaned = Array.from(name ?? '')
    .map((c) => (c.charCodeAt(0) < 0x20 || '"*:<>?/\\|'.includes(c) ? '_' : c))
    .join('')
    .trim()
    .replace(/[. ]+$/, '');
  return cleaned || 'attachment';
}

/** Two attachments of one email often share a name; "replace" must not make one eat the other. */
export function uniqueName(name: string, used: Set<string>): string {
  const dot = name.lastIndexOf('.');
  const [stem, ext] = dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, ''];
  let candidate = name;
  for (let n = 2; used.has(candidate.toLowerCase()); n += 1) candidate = `${stem} (${n})${ext}`;
  used.add(candidate.toLowerCase());
  return candidate;
}

const message = (err: unknown) => (err instanceof Error ? err.message : String(err));

function errorResult(error: string): McpResult & Record<string, unknown> {
  return { content: [{ type: 'text', text: JSON.stringify({ error }) }], isError: true };
}

export const saveMailAttachmentsTool = {
  name: 'save-mail-attachments-to-drive',
  method: 'POST',
  path: 'tool:save-mail-attachments-to-drive',
  searchKeywords:
    'save copy upload email mail attachments files photos pdf to sharepoint onedrive folder document library',
  description:
    'Copy the attachments of an email straight into a SharePoint or OneDrive folder. The server moves the files from Outlook to the folder: do NOT download them first, and do not upload them yourself. Use this whenever the file is already attached to an email, for one attachment or all of them in a single call, up to 150 MB each. Files keep their names; an existing file of the same name is kept and the new one renamed unless conflictBehavior says otherwise. Returns saved (name, size, link), failed (with the reason), skippedInline (pictures inside the email text, such as signature logos or pasted photos; name them in attachmentIds to save them) and notAttempted (call again with those attachmentIds).',
  readOnlyHint: false,
  openWorldHint: true,
  buildSchema: (): Record<string, z.ZodTypeAny> => ({
    messageId: z.string().min(1).describe('Id of the email in your own mailbox.'),
    driveId: z.string().min(1).describe('Id of the document library or OneDrive to save into.'),
    folderId: z
      .string()
      .min(1)
      .describe('Drive item id of the destination folder, or "root" for the top of the library.'),
    attachmentIds: z
      .array(z.string().min(1))
      .min(1)
      .max(MAX_ATTACHMENTS)
      .optional()
      .describe('Only these attachments. Omit to save every attachment that is not inline.'),
    conflictBehavior: z
      .enum(['rename', 'replace', 'fail'])
      .optional()
      .describe('When a file of that name already exists. Default: rename (keeps both).'),
    confirm: z.boolean().optional().describe(CONFIRM_PARAM_DESCRIPTION),
  }),
  execute: async (
    params: Record<string, unknown>,
    { graphClient }: { graphClient: GraphClient }
  ): Promise<McpResult & Record<string, unknown>> => {
    const refusal = checkConfirmGate('save-mail-attachments-to-drive', params);
    if (refusal) return refusal;

    const { messageId, driveId, folderId } = params as Record<string, string>;
    const wanted = params.attachmentIds as string[] | undefined;
    const conflictBehavior = (params.conflictBehavior as string | undefined) ?? 'rename';
    if ([messageId, driveId, folderId].some((id) => /^\.{1,2}$/.test(id))) {
      return errorResult('messageId, driveId and folderId must be Microsoft Graph ids.');
    }

    const deadline = Date.now() + TIME_BUDGET_MS;
    const attachmentsPath = `/me/messages/${segment(messageId)}/attachments`;
    let all: Attachment[];
    try {
      const page = await paginate<Attachment>(
        graphClient,
        `${attachmentsPath}?$select=id,name,isInline`,
        MAX_ATTACHMENTS
      );
      if (page.truncated) {
        return errorResult(`This email has more than ${MAX_ATTACHMENTS} attachments.`);
      }
      all = page.items;
    } catch (err) {
      return errorResult(`Could not read the email's attachments: ${message(err)}`);
    }

    const saved: Array<Record<string, unknown>> = [];
    const failed: Array<Record<string, unknown>> = [];
    const notAttempted: Array<Record<string, unknown>> = [];
    const brief = (a: Attachment) => ({ attachmentId: a.id, name: a.name ?? undefined });

    const selected = wanted
      ? all.filter((a) => wanted.includes(a.id))
      : all.filter((a) => !a.isInline);
    const skippedInline = wanted ? [] : all.filter((a) => a.isInline).map(brief);
    for (const id of new Set(wanted ?? [])) {
      if (!all.some((a) => a.id === id)) {
        failed.push({ attachmentId: id, error: 'This email has no attachment with that id.' });
      }
    }

    const used = new Set<string>();
    for (const attachment of selected) {
      const type = attachment['@odata.type'] ?? '';
      if (type.endsWith('itemAttachment') || type.endsWith('referenceAttachment')) {
        failed.push({
          ...brief(attachment),
          error: type.endsWith('itemAttachment')
            ? 'This is an attached email, event or contact, not a file.'
            : 'This is a link to a cloud file, not an attached file. Copy the original instead.',
        });
        continue;
      }
      const name = uniqueName(driveFileName(attachment.name), used);
      try {
        const item = await withCopySlot<DriveItemResult | null>(async () => {
          if (Date.now() > deadline) return null;
          return copyStreamToDrive(graphClient, {
            source: `${attachmentsPath}/${segment(attachment.id)}/$value`,
            sessionPath: `/drives/${segment(driveId)}/items/${segment(folderId)}:/${encodeURIComponent(name)}:/createUploadSession`,
            conflictBehavior,
            maxBytes: MAX_FILE_BYTES,
          });
        });
        if (item) saved.push({ attachmentId: attachment.id, ...item });
        else notAttempted.push(brief(attachment));
      } catch (err) {
        logger.warn(`Saving a mail attachment to a drive failed: ${message(err)}`);
        failed.push({ ...brief(attachment), error: message(err) });
      }
    }

    const summary = {
      saved,
      ...(failed.length ? { failed } : {}),
      ...(notAttempted.length ? { notAttempted } : {}),
      ...(skippedInline.length ? { skippedInline } : {}),
      ...(!saved.length && !failed.length && !notAttempted.length
        ? { message: 'There were no attachments to save.' }
        : {}),
    };
    return { ...ok(summary), ...(failed.length && !saved.length ? { isError: true } : {}) };
  },
};
