/**
 * Non-image file delivery for Teams.
 *
 * `@chat-adapter/teams` sends every outbound file as an inline `data:` URI
 * attachment. Teams accepts that only for images; any other file (CSV, JSON,
 * PDF, …) is rejected with a 400. Teams shows a bot's file only when the
 * file lives in SharePoint or OneDrive, and how it gets there depends on the
 * conversation:
 *
 * - Team channel: the bot uploads it to the team's SharePoint site through
 *   Microsoft Graph (application permission `Sites.Selected`, write-granted
 *   per site) and posts a file card. Sites are mapped explicitly in
 *   `TEAMS_FILES_SITES`, because `Sites.Selected` can't discover a team's site.
 * - 1:1 chat: the bot posts a file consent card. When the user accepts, Teams
 *   hands back a OneDrive upload URL for that user, the bot PUTs the bytes and
 *   posts the file card. Needs `supportsFiles: true` in the app manifest; no
 *   Graph permission.
 * - Group chat: no place to upload, so the send fails with a clear reason.
 *
 * Images keep the adapter's inline path. Failures throw out of postMessage,
 * so the delivery loop retries and then tells the agent why.
 */
import { AsyncLocalStorage } from 'async_hooks';
import { randomUUID } from 'crypto';
import fs from 'fs';
import path from 'path';

import { log } from '../log.js';

const FILE_INFO = 'application/vnd.microsoft.teams.card.file.info';
const FILE_CONSENT = 'application/vnd.microsoft.teams.card.file.consent';
const FILE_DOWNLOAD_INFO = 'application/vnd.microsoft.teams.file.download.info';
/** Inbound channel files bigger than this reach the agent by name only (the adapter downloads at most 25 MB). */
const MAX_INBOUND_BYTES = 25 * 1024 * 1024;
/** Graph lookups for one inbound message; past this the message goes on without its files. */
const INBOUND_LOOKUP_TIMEOUT_MS = 10_000;
const GRAPH = 'https://graph.microsoft.com/v1.0';
/** Graph's single-request upload limit. */
const MAX_SIMPLE_UPLOAD_BYTES = 250 * 1024 * 1024;
const PENDING_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const THREAD_SUFFIX = /;messageid=\d+$/;
const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
/** Characters SharePoint refuses in a file name. */
const SHAREPOINT_ILLEGAL = /["*:<>?/\\|#%]/g;

/* eslint-disable @typescript-eslint/no-explicit-any -- raw Teams activity JSON and adapter internals are untyped */

export interface TeamsFilesOptions {
  /** Team AAD group id → Graph site id, for the sites the app was granted. */
  sites: Map<string, string>;
  /** Folder in the site's default library that uploads go to. */
  folder: string;
  /** Where 1:1 files wait for the user's consent. */
  pendingDir: string;
  fetchImpl?: typeof fetch;
}

interface FileUpload {
  data: Buffer | ArrayBuffer | Uint8Array | Blob;
  filename: string;
  mimeType?: string;
}

interface PostContext {
  threadId: string;
  /** SharePoint uploads made for this post, for the link fallback. */
  uploads: Array<{ name: string; webUrl: string }>;
  /** Set on the fallback retry: post links, not file cards. */
  linksOnly: boolean;
}

interface PendingMeta {
  filename: string;
  size: number;
  conversationId: string;
  createdAt: string;
}

/**
 * Parses `TEAMS_FILES_SITES`: `<teamId>=<siteId>` pairs separated by `;` or
 * whitespace. A Graph site id contains commas, so commas never separate pairs.
 */
export function parseSitesConfig(raw: string | undefined): Map<string, string> {
  const sites = new Map<string, string>();
  for (const entry of (raw ?? '').split(/[;\s]+/)) {
    const eq = entry.indexOf('=');
    if (eq <= 0) continue;
    const teamId = entry.slice(0, eq).trim().toLowerCase();
    const siteId = entry.slice(eq + 1).trim();
    if (teamId && siteId) sites.set(teamId, siteId);
  }
  return sites;
}

export function isInlineImage(mimeType: string | undefined): boolean {
  return typeof mimeType === 'string' && mimeType.toLowerCase().startsWith('image/');
}

export function sharePointSafeName(filename: string): string {
  const cleaned = filename.replace(SHAREPOINT_ILLEGAL, '_').replace(/^[\s.]+|[\s.]+$/g, '');
  return cleaned || 'file';
}

function fileType(filename: string): string {
  const dot = filename.lastIndexOf('.');
  return dot > 0 ? filename.slice(dot + 1).toLowerCase() : '';
}

/** The `{GUID}` of a driveItem eTag (`"{6A1C…},1"`), which a file card names as its uniqueId. */
export function uniqueIdFromETag(eTag: unknown): string | null {
  const match = typeof eTag === 'string' ? /\{([0-9a-fA-F-]{36})\}/.exec(eTag) : null;
  return match ? match[1] : null;
}

async function toBuffer(data: FileUpload['data']): Promise<Buffer> {
  if (Buffer.isBuffer(data)) return data;
  if (data instanceof ArrayBuffer) return Buffer.from(data);
  if (data instanceof Uint8Array) return Buffer.from(data.buffer, data.byteOffset, data.byteLength);
  return Buffer.from(await data.arrayBuffer());
}

/**
 * The `<attachment id="…">` placeholders in a channel message's HTML body.
 * Teams sends a bot only these for a file posted in a channel; the file
 * itself is listed on the message in Graph.
 */
export function attachmentPlaceholderIds(activity: any): string[] {
  const ids = new Set<string>();
  for (const att of activity?.attachments ?? []) {
    if (att?.contentType !== 'text/html' || typeof att.content !== 'string') continue;
    for (const match of att.content.matchAll(/<attachment\s+id="([^"]+)"/g)) ids.add(match[1]);
  }
  return [...ids];
}

/**
 * The path of a SharePoint file inside a document library, given the
 * library's web URL; null when the file is not in that library.
 */
export function driveRelativePath(fileUrl: string, driveWebUrl: string): string | null {
  let file: URL;
  let drive: URL;
  try {
    file = new URL(fileUrl);
    drive = new URL(driveWebUrl);
    // eslint-disable-next-line no-catch-all/no-catch-all -- an unparsable URL is simply not in the library
  } catch {
    return null;
  }
  if (file.origin.toLowerCase() !== drive.origin.toLowerCase()) return null;
  const decode = (p: string): string => {
    try {
      return decodeURIComponent(p);
      // eslint-disable-next-line no-catch-all/no-catch-all -- a malformed escape is compared as written
    } catch {
      return p;
    }
  };
  const filePath = decode(file.pathname);
  const drivePath = decode(drive.pathname).replace(/\/+$/, '');
  if (!filePath.toLowerCase().startsWith(drivePath.toLowerCase() + '/')) return null;
  const rest = filePath.slice(drivePath.length + 1);
  return rest && !rest.split('/').includes('..') ? rest : null;
}

function baseConversationId(id: string): string {
  return id.replace(THREAD_SUFFIX, '');
}

async function graphError(res: Response): Promise<string> {
  let detail = '';
  try {
    const body = (await res.json()) as { error?: { code?: string; message?: string } };
    detail = [body.error?.code, body.error?.message].filter(Boolean).join(': ');
    // eslint-disable-next-line no-catch-all/no-catch-all -- a non-JSON error body still leaves the status
  } catch {
    /* status alone */
  }
  return `HTTP ${res.status}${detail ? ` (${detail})` : ''}`;
}

export function installTeamsFiles(teamsAdapter: any, options: TeamsFilesOptions): void {
  const doFetch = options.fetchImpl ?? fetch;
  const postContext = new AsyncLocalStorage<PostContext>();
  fs.mkdirSync(options.pendingDir, { recursive: true });
  sweepPending(options.pendingDir);

  async function graphToken(): Promise<string> {
    const token = await teamsAdapter.app?.getAppGraphToken?.();
    const value = typeof token === 'string' ? token : token?.toString?.();
    if (!value) throw new Error('Teams file upload: no Microsoft Graph token for the bot app');
    return value;
  }

  async function uploadToSite(siteId: string, file: FileUpload, bytes: Buffer): Promise<any> {
    const name = sharePointSafeName(file.filename);
    const itemPath = [...options.folder.split('/').filter(Boolean), name].map(encodeURIComponent).join('/');
    const url =
      `${GRAPH}/sites/${encodeURIComponent(siteId)}/drive/root:/${itemPath}:/content` +
      '?@microsoft.graph.conflictBehavior=rename';
    const res = await doFetch(url, {
      method: 'PUT',
      headers: {
        Authorization: `Bearer ${await graphToken()}`,
        'Content-Type': file.mimeType || 'application/octet-stream',
      },
      body: new Uint8Array(bytes),
    });
    if (!res.ok) {
      const hint =
        res.status === 403 || res.status === 401
          ? ' The bot app needs Sites.Selected with write access to this site.'
          : '';
      throw new Error(`Teams file upload of "${file.filename}" to SharePoint failed: ${await graphError(res)}.${hint}`);
    }
    return res.json();
  }

  async function channelAttachment(threadId: string, file: FileUpload, bytes: Buffer, ctx: PostContext): Promise<any> {
    const { conversationId } = teamsAdapter.decodeThreadId(threadId);
    const graphContext = await teamsAdapter.getGraphContext?.(baseConversationId(conversationId));
    const teamId = typeof graphContext?.teamId === 'string' ? graphContext.teamId.toLowerCase() : null;
    if (!teamId) {
      throw new Error(
        `Teams can't take "${file.filename}" here: only images can be sent inline, and files need a team channel or a 1:1 chat.`,
      );
    }
    const siteId = options.sites.get(teamId);
    if (!siteId) {
      throw new Error(
        `Teams can't take "${file.filename}" here: no SharePoint site is set for team ${teamId} (TEAMS_FILES_SITES).`,
      );
    }
    const item = await uploadToSite(siteId, file, bytes);
    const uniqueId = uniqueIdFromETag(item?.eTag);
    if (typeof item?.webUrl !== 'string' || !uniqueId) {
      throw new Error(`Teams file upload of "${file.filename}": Graph returned no file URL`);
    }
    ctx.uploads.push({ name: item.name ?? file.filename, webUrl: item.webUrl });
    log.info('Teams file uploaded to SharePoint', { teamId, filename: item.name, size: bytes.length });
    if (ctx.linksOnly) return null;
    return {
      contentType: FILE_INFO,
      contentUrl: item.webUrl,
      name: item.name ?? file.filename,
      content: { uniqueId, fileType: fileType(item.name ?? file.filename) },
    };
  }

  function consentAttachment(threadId: string, file: FileUpload, bytes: Buffer): any {
    if (bytes.length === 0) throw new Error(`Teams can't send "${file.filename}": the file is empty`);
    const { conversationId } = teamsAdapter.decodeThreadId(threadId);
    sweepPending(options.pendingDir);
    const id = randomUUID();
    const dir = path.join(options.pendingDir, id);
    fs.mkdirSync(dir, { recursive: true });
    fs.writeFileSync(path.join(dir, 'file'), bytes);
    const meta: PendingMeta = {
      filename: file.filename,
      size: bytes.length,
      conversationId: baseConversationId(conversationId),
      createdAt: new Date().toISOString(),
    };
    fs.writeFileSync(path.join(dir, 'meta.json'), JSON.stringify(meta));
    return {
      contentType: FILE_CONSENT,
      name: file.filename,
      content: {
        description: file.filename,
        sizeInBytes: bytes.length,
        acceptContext: { nanoclawUpload: id },
        declineContext: { nanoclawUpload: id },
      },
    };
  }

  const origFilesToAttachments = teamsAdapter.filesToAttachments.bind(teamsAdapter);
  teamsAdapter.filesToAttachments = async (files: FileUpload[]) => {
    const ctx = postContext.getStore();
    if (!ctx || files.every((f) => isInlineImage(f.mimeType))) return origFilesToAttachments(files);
    const attachments: any[] = [];
    for (const file of files) {
      if (isInlineImage(file.mimeType)) {
        attachments.push(...(await origFilesToAttachments([file])));
        continue;
      }
      const bytes = await toBuffer(file.data);
      if (bytes.length > MAX_SIMPLE_UPLOAD_BYTES) {
        throw new Error(`Teams can't send "${file.filename}": ${bytes.length} bytes is over the 250 MB upload limit`);
      }
      const { conversationId } = teamsAdapter.decodeThreadId(ctx.threadId);
      const attachment = conversationId.startsWith('a:')
        ? consentAttachment(ctx.threadId, file, bytes)
        : await channelAttachment(ctx.threadId, file, bytes, ctx);
      if (attachment) attachments.push(attachment);
    }
    return attachments;
  };

  // postMessage is where the thread is known; filesToAttachments reads it from here.
  const origPostMessage = teamsAdapter.postMessage.bind(teamsAdapter);
  teamsAdapter.postMessage = async (threadId: string, message: any) => {
    const ctx: PostContext = { threadId, uploads: [], linksOnly: false };
    try {
      return await postContext.run(ctx, () => origPostMessage(threadId, message));
    } catch (err) {
      // The file is already in SharePoint. If Teams refused the file card,
      // post links to the uploaded files instead of failing the message.
      if (ctx.uploads.length === 0 || !/status code 400/.test(String((err as Error)?.message))) throw err;
      log.warn('Teams refused the file card; posting SharePoint links instead', { err });
      const links = ctx.uploads.map((u) => `[${u.name}](${u.webUrl})`).join('\n');
      const images = (message?.files ?? []).filter((f: FileUpload) => isInlineImage(f.mimeType));
      const markdown = [message?.markdown, links].filter(Boolean).join('\n\n');
      return origPostMessage(threadId, { ...message, markdown, files: images });
    }
  };

  // ── Inbound channel files ──────────────────────────────────────────────
  //
  // For a file posted in a team channel, Teams sends the bot only an
  // `<attachment id>` placeholder in the HTML body. The file is listed on
  // the message in Graph (needs the ChannelMessage.Read.Group RSC grant), as
  // a SharePoint URL in the team's site. SharePoint refuses a client-secret
  // token for a direct download, so the file is resolved through Graph to a
  // driveItem, whose short-lived pre-authorized download URL is added to the
  // activity as a file.download.info attachment, the form a 1:1 file takes.
  // The adapter then downloads it like any other attachment.

  const driveUrls = new Map<string, string>();

  async function graphGet(url: string, signal: AbortSignal): Promise<any> {
    const res = await doFetch(url, { headers: { Authorization: `Bearer ${await graphToken()}` }, signal });
    if (!res.ok) throw new Error(`GET ${url.slice(GRAPH.length)}: ${await graphError(res)}`);
    return res.json();
  }

  async function driveWebUrl(siteId: string, signal: AbortSignal): Promise<string> {
    const cached = driveUrls.get(siteId);
    if (cached) return cached;
    const drive = await graphGet(`${GRAPH}/sites/${encodeURIComponent(siteId)}/drive?$select=webUrl`, signal);
    if (typeof drive?.webUrl !== 'string') throw new Error(`site ${siteId} has no document library URL`);
    driveUrls.set(siteId, drive.webUrl);
    return drive.webUrl;
  }

  async function channelFileAttachments(activity: any, ids: string[], signal: AbortSignal): Promise<any[]> {
    const teamId = String(activity.channelData?.team?.aadGroupId ?? '').toLowerCase();
    const channelId = activity.channelData?.channel?.id;
    const messageId = activity.id;
    if (!teamId || typeof channelId !== 'string' || typeof messageId !== 'string') {
      throw new Error('channel message without team, channel or message id');
    }
    const root = /;messageid=(\d+)$/.exec(String(activity.conversation?.id ?? ''))?.[1];
    const base = `${GRAPH}/teams/${encodeURIComponent(teamId)}/channels/${encodeURIComponent(channelId)}/messages`;
    const url =
      root && root !== messageId
        ? `${base}/${encodeURIComponent(root)}/replies/${encodeURIComponent(messageId)}`
        : `${base}/${encodeURIComponent(messageId)}`;
    const message = await graphGet(url, signal);
    const siteId = options.sites.get(teamId);
    const out: any[] = [];
    for (const att of message?.attachments ?? []) {
      if (att?.contentType !== 'reference' || !ids.includes(att.id) || typeof att.contentUrl !== 'string') continue;
      const name = typeof att.name === 'string' && att.name ? att.name : 'file';
      const nameOnly = { contentType: FILE_DOWNLOAD_INFO, name, content: { fileType: fileType(name) } };
      if (!siteId) {
        log.warn('Teams channel file: no SharePoint site is set for this team (TEAMS_FILES_SITES)', { teamId, name });
        out.push(nameOnly);
        continue;
      }
      const relative = driveRelativePath(att.contentUrl, await driveWebUrl(siteId, signal));
      if (!relative) {
        log.warn("Teams channel file is outside the team site's library; not downloading", { teamId, name });
        out.push(nameOnly);
        continue;
      }
      const itemPath = relative.split('/').map(encodeURIComponent).join('/');
      const item = await graphGet(`${GRAPH}/sites/${encodeURIComponent(siteId)}/drive/root:/${itemPath}`, signal);
      const downloadUrl = item?.['@microsoft.graph.downloadUrl'];
      if (typeof downloadUrl !== 'string' || (typeof item.size === 'number' && item.size > MAX_INBOUND_BYTES)) {
        log.warn('Teams channel file not downloaded (too large or no download URL)', { name, size: item?.size });
        out.push(nameOnly);
        continue;
      }
      out.push({ contentType: FILE_DOWNLOAD_INFO, name, content: { downloadUrl, fileType: fileType(name) } });
    }
    return out;
  }

  // Runs only for activities the Teams SDK has authenticated.
  const origHandleMessageActivity = teamsAdapter.handleMessageActivity?.bind(teamsAdapter);
  if (typeof origHandleMessageActivity === 'function') {
    teamsAdapter.handleMessageActivity = async (ctx: any) => {
      const activity = ctx?.activity;
      const ids = activity?.conversation?.conversationType === 'channel' ? attachmentPlaceholderIds(activity) : [];
      if (ids.length > 0) {
        try {
          const files = await channelFileAttachments(activity, ids, AbortSignal.timeout(INBOUND_LOOKUP_TIMEOUT_MS));
          activity.attachments = [...(activity.attachments ?? []), ...files];
          log.info('Teams channel files resolved', { count: files.length, placeholders: ids.length });
          // eslint-disable-next-line no-catch-all/no-catch-all -- a failed lookup costs the files, never the message
        } catch (err) {
          const hint = /HTTP 40[13]/.test(String((err as Error)?.message))
            ? ' Reading channel messages needs the ChannelMessage.Read.Group RSC grant (full app package).'
            : '';
          log.warn(`Teams channel file lookup failed; the message goes on without its files.${hint}`, { err });
        }
      }
      return origHandleMessageActivity(ctx);
    };
  } else {
    log.warn('Teams files: adapter has no handleMessageActivity; channel files will not reach the agent');
  }

  function readPending(id: unknown): { dir: string; meta: PendingMeta } | null {
    if (typeof id !== 'string' || !UUID.test(id)) return null;
    const dir = path.join(options.pendingDir, id);
    try {
      return { dir, meta: JSON.parse(fs.readFileSync(path.join(dir, 'meta.json'), 'utf8')) as PendingMeta };
      // eslint-disable-next-line no-catch-all/no-catch-all -- a missing or unreadable entry is an expired consent
    } catch {
      return null;
    }
  }

  const app = teamsAdapter.app;
  if (typeof app?.on !== 'function') {
    log.warn('Teams files: adapter has no app router; 1:1 file consent is unavailable');
    return;
  }

  // Routes run only for activities the Teams SDK has authenticated.
  app.on('file.consent.accept', async (ctx: any) => {
    const value = ctx.activity?.value ?? {};
    const pending = readPending(value.context?.nanoclawUpload);
    const conversationId = baseConversationId(String(ctx.activity?.conversation?.id ?? ''));
    if (!pending || pending.meta.conversationId !== conversationId) {
      await ctx.send('That file is no longer available. Ask me to send it again.');
      return { status: 200 };
    }
    const uploadUrl = value.uploadInfo?.uploadUrl;
    let host = '';
    try {
      host = new URL(String(uploadUrl)).hostname;
      // eslint-disable-next-line no-catch-all/no-catch-all -- an unparsable URL fails the host check below
    } catch {
      /* rejected below */
    }
    if (!uploadUrl || !String(uploadUrl).startsWith('https://') || !host.endsWith('.sharepoint.com')) {
      log.warn('Teams file consent: unexpected upload URL, not uploading', { host });
      return { status: 200 };
    }
    try {
      const bytes = fs.readFileSync(path.join(pending.dir, 'file'));
      const res = await doFetch(uploadUrl, {
        method: 'PUT',
        headers: {
          'Content-Length': String(bytes.length),
          'Content-Range': `bytes 0-${bytes.length - 1}/${bytes.length}`,
        },
        body: new Uint8Array(bytes),
      });
      if (!res.ok) throw new Error(await graphError(res));
      const info = value.uploadInfo;
      await ctx.send({
        type: 'message',
        attachments: [
          {
            contentType: FILE_INFO,
            contentUrl: info.contentUrl,
            name: info.name ?? pending.meta.filename,
            content: { uniqueId: info.uniqueId, fileType: info.fileType ?? fileType(pending.meta.filename) },
          },
        ],
      });
      fs.rmSync(pending.dir, { recursive: true, force: true });
      log.info('Teams file delivered after consent', { filename: pending.meta.filename, size: bytes.length });
    } catch (err) {
      log.error('Teams file consent upload failed', { filename: pending.meta.filename, err });
      await ctx.send(`I couldn't upload ${pending.meta.filename} to your OneDrive. Ask me to send it again.`);
    }
    return { status: 200 };
  });

  app.on('file.consent.decline', async (ctx: any) => {
    const pending = readPending(ctx.activity?.value?.context?.nanoclawUpload);
    if (pending) {
      fs.rmSync(pending.dir, { recursive: true, force: true });
      await ctx.send(`Not sent: ${pending.meta.filename}`);
    }
    return { status: 200 };
  });
}

/** Drops consent entries nobody answered within the TTL. */
export function sweepPending(pendingDir: string, now = Date.now()): void {
  let entries: string[];
  try {
    entries = fs.readdirSync(pendingDir);
    // eslint-disable-next-line no-catch-all/no-catch-all -- nothing pending yet
  } catch {
    return;
  }
  for (const entry of entries) {
    const dir = path.join(pendingDir, entry);
    try {
      if (now - fs.statSync(dir).mtimeMs > PENDING_TTL_MS) fs.rmSync(dir, { recursive: true, force: true });
      // eslint-disable-next-line no-catch-all/no-catch-all -- one bad entry must not stop the sweep
    } catch {
      /* next */
    }
  }
}
/* eslint-enable @typescript-eslint/no-explicit-any */
