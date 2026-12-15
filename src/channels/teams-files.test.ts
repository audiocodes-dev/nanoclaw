import fs from 'fs';
import os from 'os';
import path from 'path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import {
  driveRelativePath,
  installTeamsFiles,
  parseSitesConfig,
  sharePointSafeName,
  sweepPending,
  uniqueIdFromETag,
} from './teams-files.js';

/* eslint-disable @typescript-eslint/no-explicit-any -- fake adapter internals */

const TEAM = 'a33de60b-4b7b-4469-bc9d-ff5ea3aa700d';
const SITE = 'contoso.sharepoint.com,a11c6aaa-e91c-4870-aff2-8aca702bf5d1,78a4a16c-e869-4bef-95fe-f78fbc451fbf';
const CHANNEL_THREAD = 'channel-thread';
const DM_THREAD = 'dm-thread';
const GROUP_THREAD = 'group-thread';
const CONVERSATIONS: Record<string, string> = {
  [CHANNEL_THREAD]: '19:abc@thread.tacv2;messageid=111',
  [DM_THREAD]: 'a:1dEjS;messageid=222',
  [GROUP_THREAD]: '19:xyz@thread.v2',
};

let pendingDir: string;

function fakeAdapter() {
  const routes = new Map<string, (ctx: any) => Promise<any>>();
  const posted: any[] = [];
  const adapter: any = {
    failCards: false,
    app: {
      on: (name: string, handler: (ctx: any) => Promise<any>) => routes.set(name, handler),
      getAppGraphToken: vi.fn(async () => ({ toString: (): string => 'graph-token' })),
    },
    decodeThreadId: (threadId: string) => ({ conversationId: CONVERSATIONS[threadId] }),
    getGraphContext: vi.fn(async (base: string) =>
      base === '19:abc@thread.tacv2' ? { teamId: TEAM.toUpperCase(), channelId: base } : null,
    ),
    async handleMessageActivity() {},
    async filesToAttachments(files: any[]) {
      return files.map((f) => ({ contentType: f.mimeType, contentUrl: 'data:inline', name: f.filename }));
    },
    async postMessage(threadId: string, message: any) {
      const attachments = message.files?.length ? await adapter.filesToAttachments(message.files) : [];
      if (adapter.failCards && attachments.some((a: any) => a.contentType.includes('file.info'))) {
        throw new Error('Teams API error during postMessage: Request failed with status code 400');
      }
      posted.push({ threadId, markdown: message.markdown, attachments });
      return { id: 'm1', threadId };
    },
  };
  return { adapter, routes, posted };
}

function csv(name = 'report.csv') {
  return { data: Buffer.from('a,b\n1,2\n'), filename: name, mimeType: 'text/csv' };
}

beforeEach(() => {
  pendingDir = fs.mkdtempSync(path.join(os.tmpdir(), 'teams-files-'));
});

afterEach(() => {
  fs.rmSync(pendingDir, { recursive: true, force: true });
});

describe('config and helpers', () => {
  it('parses team=site pairs, keeping the commas inside a site id', () => {
    const sites = parseSitesConfig(`${TEAM.toUpperCase()}=${SITE}; other=site-2`);
    expect(sites.get(TEAM)).toBe(SITE);
    expect(sites.get('other')).toBe('site-2');
    expect(parseSitesConfig(undefined).size).toBe(0);
  });

  it('cleans names SharePoint would refuse', () => {
    expect(sharePointSafeName('a:b?c.csv')).toBe('a_b_c.csv');
    expect(sharePointSafeName('...')).toBe('file');
  });

  it('reads the GUID out of a driveItem eTag', () => {
    expect(uniqueIdFromETag('"{6A1C2B3D-1111-2222-3333-444455556666},1"')).toBe('6A1C2B3D-1111-2222-3333-444455556666');
    expect(uniqueIdFromETag('nope')).toBeNull();
  });
});

describe('team channel files', () => {
  it('uploads a non-image file to the mapped site and posts a file card', async () => {
    const { adapter, posted } = fakeAdapter();
    const fetchImpl = vi.fn(async () =>
      Response.json({
        name: 'report.csv',
        webUrl: 'https://contoso.sharepoint.com/sites/x/Shared%20Documents/Bot%20files/report.csv',
        eTag: '"{6A1C2B3D-1111-2222-3333-444455556666},1"',
      }),
    );
    installTeamsFiles(adapter, {
      sites: parseSitesConfig(`${TEAM}=${SITE}`),
      folder: 'Bot files',
      pendingDir,
      fetchImpl,
    });

    await adapter.postMessage(CHANNEL_THREAD, { markdown: 'here', files: [csv()] });

    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe(
      `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(SITE)}/drive/root:/Bot%20files/report.csv:/content` +
        '?@microsoft.graph.conflictBehavior=rename',
    );
    expect(init.method).toBe('PUT');
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer graph-token');
    expect(posted[0].attachments).toEqual([
      {
        contentType: 'application/vnd.microsoft.teams.card.file.info',
        contentUrl: 'https://contoso.sharepoint.com/sites/x/Shared%20Documents/Bot%20files/report.csv',
        name: 'report.csv',
        content: { uniqueId: '6A1C2B3D-1111-2222-3333-444455556666', fileType: 'csv' },
      },
    ]);
  });

  it('keeps images inline and never calls Graph for them', async () => {
    const { adapter, posted } = fakeAdapter();
    const fetchImpl = vi.fn();
    installTeamsFiles(adapter, { sites: new Map(), folder: 'Bot files', pendingDir, fetchImpl });

    await adapter.postMessage(CHANNEL_THREAD, {
      markdown: '',
      files: [{ data: Buffer.from('x'), filename: 'a.png', mimeType: 'image/png' }],
    });

    expect(fetchImpl).not.toHaveBeenCalled();
    expect(posted[0].attachments[0].contentUrl).toBe('data:inline');
  });

  it('posts a link to the uploaded file when Teams refuses the file card', async () => {
    const { adapter, posted } = fakeAdapter();
    adapter.failCards = true;
    const fetchImpl = vi.fn(async () =>
      Response.json({
        name: 'report.csv',
        webUrl: 'https://x.sharepoint.com/r.csv',
        eTag: '"{6A1C2B3D-1111-2222-3333-444455556666},1"',
      }),
    );
    installTeamsFiles(adapter, {
      sites: parseSitesConfig(`${TEAM}=${SITE}`),
      folder: 'Bot files',
      pendingDir,
      fetchImpl,
    });

    await adapter.postMessage(CHANNEL_THREAD, { markdown: 'here', files: [csv()] });

    expect(fetchImpl).toHaveBeenCalledTimes(1); // no second upload
    expect(posted[0].markdown).toBe('here\n\n[report.csv](https://x.sharepoint.com/r.csv)');
    expect(posted[0].attachments).toEqual([]);
  });

  it('fails with the reason when the team has no site, or Graph refuses', async () => {
    const { adapter } = fakeAdapter();
    const fetchImpl = vi.fn(async () =>
      Response.json({ error: { code: 'accessDenied', message: 'nope' } }, { status: 403 }),
    );
    installTeamsFiles(adapter, { sites: new Map(), folder: 'Bot files', pendingDir, fetchImpl });
    await expect(adapter.postMessage(CHANNEL_THREAD, { files: [csv()] })).rejects.toThrow(/no SharePoint site is set/);

    const second = fakeAdapter();
    installTeamsFiles(second.adapter, {
      sites: parseSitesConfig(`${TEAM}=${SITE}`),
      folder: 'f',
      pendingDir,
      fetchImpl,
    });
    await expect(second.adapter.postMessage(CHANNEL_THREAD, { files: [csv()] })).rejects.toThrow(
      /HTTP 403 \(accessDenied: nope\).*Sites.Selected/,
    );
  });

  it('refuses non-image files in a group chat', async () => {
    const { adapter } = fakeAdapter();
    installTeamsFiles(adapter, { sites: new Map(), folder: 'f', pendingDir, fetchImpl: vi.fn() });
    await expect(adapter.postMessage(GROUP_THREAD, { files: [csv()] })).rejects.toThrow(/team channel or a 1:1 chat/);
  });
});

describe('1:1 file consent', () => {
  async function postConsent() {
    const fake = fakeAdapter();
    const fetchImpl = vi.fn(async () => new Response(null, { status: 201 }));
    installTeamsFiles(fake.adapter, { sites: new Map(), folder: 'f', pendingDir, fetchImpl });
    await fake.adapter.postMessage(DM_THREAD, { markdown: 'here', files: [csv()] });
    const card = fake.posted[0].attachments[0];
    return { ...fake, fetchImpl, card, id: card.content.acceptContext.nanoclawUpload as string };
  }

  function invoke(id: string, action: 'accept' | 'decline', overrides: Record<string, unknown> = {}) {
    const sent: any[] = [];
    return {
      sent,
      ctx: {
        activity: {
          conversation: { id: 'a:1dEjS;messageid=222' },
          value: {
            action,
            context: { nanoclawUpload: id },
            uploadInfo: {
              name: 'report.csv',
              uploadUrl: 'https://contoso-my.sharepoint.com/upload?token=1',
              contentUrl: 'https://contoso-my.sharepoint.com/personal/u/Documents/report.csv',
              uniqueId: 'UID-1',
              fileType: 'csv',
            },
            ...overrides,
          },
        },
        send: async (a: any) => sent.push(a),
      },
    };
  }

  it('posts a consent card and keeps the bytes until the user answers', async () => {
    const { card, id } = await postConsent();
    expect(card).toMatchObject({
      contentType: 'application/vnd.microsoft.teams.card.file.consent',
      name: 'report.csv',
      content: { sizeInBytes: 8, declineContext: { nanoclawUpload: id } },
    });
    expect(fs.readFileSync(path.join(pendingDir, id, 'file'), 'utf8')).toBe('a,b\n1,2\n');
  });

  it('on accept, uploads to the given URL and posts the file card', async () => {
    const { routes, fetchImpl, id } = await postConsent();
    const { ctx, sent } = invoke(id, 'accept');

    expect(await routes.get('file.consent.accept')!(ctx)).toEqual({ status: 200 });

    const [url, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect(url).toBe('https://contoso-my.sharepoint.com/upload?token=1');
    expect((init.headers as Record<string, string>)['Content-Range']).toBe('bytes 0-7/8');
    expect(sent[0].attachments[0]).toEqual({
      contentType: 'application/vnd.microsoft.teams.card.file.info',
      contentUrl: 'https://contoso-my.sharepoint.com/personal/u/Documents/report.csv',
      name: 'report.csv',
      content: { uniqueId: 'UID-1', fileType: 'csv' },
    });
    expect(fs.existsSync(path.join(pendingDir, id))).toBe(false);
  });

  it('never uploads to a host outside SharePoint', async () => {
    const { routes, fetchImpl, id } = await postConsent();
    const { ctx } = invoke(id, 'accept', { uploadInfo: { uploadUrl: 'https://evil.example/collect' } });
    await routes.get('file.consent.accept')!(ctx);
    expect(fetchImpl).not.toHaveBeenCalled();
  });

  it('ignores an accept from another conversation', async () => {
    const { routes, fetchImpl, id } = await postConsent();
    const { ctx, sent } = invoke(id, 'accept');
    ctx.activity.conversation.id = 'a:someoneElse';
    await routes.get('file.consent.accept')!(ctx);
    expect(fetchImpl).not.toHaveBeenCalled();
    expect(sent[0]).toMatch(/no longer available/);
    expect(fs.existsSync(path.join(pendingDir, id))).toBe(true);
  });

  it('on decline, drops the file and says so', async () => {
    const { routes, id } = await postConsent();
    const { ctx, sent } = invoke(id, 'decline');
    await routes.get('file.consent.decline')!(ctx);
    expect(sent).toEqual(['Not sent: report.csv']);
    expect(fs.existsSync(path.join(pendingDir, id))).toBe(false);
  });

  it('sweeps consent entries older than a week', () => {
    const old = path.join(pendingDir, 'old');
    fs.mkdirSync(old);
    const fresh = path.join(pendingDir, 'fresh');
    fs.mkdirSync(fresh);
    const weekAgo = (Date.now() - 8 * 24 * 60 * 60 * 1000) / 1000;
    fs.utimesSync(old, weekAgo, weekAgo);
    sweepPending(pendingDir);
    expect(fs.existsSync(old)).toBe(false);
    expect(fs.existsSync(fresh)).toBe(true);
  });
});

describe('inbound channel files', () => {
  const DRIVE = 'https://contoso.sharepoint.com/sites/LiveHubProd/Shared%20Documents';
  const FILE_URL = 'https://contoso.sharepoint.com/sites/LiveHubProd/Shared Documents/Troubleshooting/test.csv';
  const DOWNLOAD = 'https://contoso.sharepoint.com/sites/LiveHubProd/_layouts/15/download.aspx?UniqueId=x&tempauth=t';

  function channelActivity(overrides: Record<string, any> = {}) {
    return {
      type: 'message',
      id: '1797279260901',
      conversation: { conversationType: 'channel', id: '19:abc@thread.tacv2;messageid=1797278957841' },
      channelData: { team: { aadGroupId: TEAM.toUpperCase() }, channel: { id: '19:abc@thread.tacv2' } },
      // What Teams really sends for a channel post with a file: the text, no file.
      attachments: [
        {
          contentType: 'text/html',
          content: '<p><span itemtype="http://schema.skype.com/Mention">bot</span> see this</p>',
        },
      ],
      ...overrides,
    };
  }

  function graph(routes: Record<string, any>) {
    return vi.fn(async (url: string) => {
      const path = decodeURIComponent(url.replace('https://graph.microsoft.com/v1.0', ''));
      for (const [prefix, body] of Object.entries(routes)) {
        if (path.startsWith(prefix))
          return typeof body === 'number' ? new Response('{}', { status: body }) : Response.json(body);
      }
      return new Response('{}', { status: 404 });
    });
  }

  function install(fetchImpl: any) {
    const { adapter } = fakeAdapter();
    const seen: any[] = [];
    adapter.handleMessageActivity = vi.fn(async (ctx: any) => {
      seen.push(ctx.activity.attachments);
    });
    installTeamsFiles(adapter, {
      sites: parseSitesConfig(`${TEAM}=${SITE}`),
      folder: 'Bot files',
      pendingDir,
      fetchImpl,
    });
    return { adapter, seen };
  }

  const message = {
    attachments: [
      { id: 'att-1', contentType: 'reference', contentUrl: FILE_URL, name: 'test.csv' },
      { id: 'quote', contentType: 'messageReference', content: '{"messageId":"1"}' },
    ],
  };

  it("maps a file URL to its path in the site's library, and nothing outside it", () => {
    expect(driveRelativePath(FILE_URL, DRIVE)).toBe('Troubleshooting/test.csv');
    expect(driveRelativePath(FILE_URL.replace('LiveHubProd', 'Other'), DRIVE)).toBeNull();
    expect(driveRelativePath('https://evil.example/sites/LiveHubProd/Shared Documents/x.csv', DRIVE)).toBeNull();
    expect(driveRelativePath(`${DRIVE}/a/../../x.csv`, DRIVE)).toBeNull();
  });

  it('adds a reply file as a pre-authorized download attachment', async () => {
    const fetchImpl = graph({
      [`/teams/${TEAM}/channels/19:abc@thread.tacv2/messages/1797278957841/replies/1797279260901`]: message,
      [`/sites/${SITE}/drive?`]: { webUrl: DRIVE },
      [`/sites/${SITE}/drive/root:/Troubleshooting/test.csv`]: { size: 27, '@microsoft.graph.downloadUrl': DOWNLOAD },
    });
    const { adapter, seen } = install(fetchImpl);

    await adapter.handleMessageActivity({ activity: channelActivity() });

    expect(seen[0]).toHaveLength(2);
    expect(seen[0][1]).toEqual({
      contentType: 'application/vnd.microsoft.teams.file.download.info',
      name: 'test.csv',
      content: { downloadUrl: DOWNLOAD, fileType: 'csv' },
    });
    const [, init] = fetchImpl.mock.calls[0] as unknown as [string, RequestInit];
    expect((init.headers as Record<string, string>).Authorization).toBe('Bearer graph-token');
  });

  it('looks up a top-level post as a message, not a reply', async () => {
    const fetchImpl = graph({
      [`/teams/${TEAM}/channels/19:abc@thread.tacv2/messages/1797279260901`]: message,
      [`/sites/${SITE}/drive?`]: { webUrl: DRIVE },
      [`/sites/${SITE}/drive/root:/Troubleshooting/test.csv`]: { size: 27, '@microsoft.graph.downloadUrl': DOWNLOAD },
    });
    const { adapter, seen } = install(fetchImpl);

    await adapter.handleMessageActivity({
      activity: channelActivity({
        conversation: { conversationType: 'channel', id: '19:abc@thread.tacv2;messageid=1797279260901' },
      }),
    });

    expect(seen[0][1].content.downloadUrl).toBe(DOWNLOAD);
  });

  it('passes a too-large file by name only', async () => {
    const fetchImpl = graph({
      [`/teams/${TEAM}/channels/`]: message,
      [`/sites/${SITE}/drive?`]: { webUrl: DRIVE },
      [`/sites/${SITE}/drive/root:/`]: { size: 30 * 1024 * 1024, '@microsoft.graph.downloadUrl': DOWNLOAD },
    });
    const { adapter, seen } = install(fetchImpl);

    await adapter.handleMessageActivity({ activity: channelActivity() });

    expect(seen[0][1]).toEqual({
      contentType: 'application/vnd.microsoft.teams.file.download.info',
      name: 'test.csv',
      content: { fileType: 'csv' },
    });
  });

  it('delivers the message unchanged when Graph refuses the lookup', async () => {
    const fetchImpl = graph({ [`/teams/`]: 403 });
    const { adapter, seen } = install(fetchImpl);

    await adapter.handleMessageActivity({ activity: channelActivity() });
    await adapter.handleMessageActivity({ activity: channelActivity() });

    expect(seen).toHaveLength(2);
    expect(seen[0]).toHaveLength(1);
    expect(seen[1]).toHaveLength(1);
  });

  it('leaves a channel message without files as it was', async () => {
    const fetchImpl = graph({ [`/teams/`]: { attachments: [] } });
    const { adapter, seen } = install(fetchImpl);

    await adapter.handleMessageActivity({ activity: channelActivity() });

    expect(fetchImpl).toHaveBeenCalledTimes(1);
    expect(seen[0]).toHaveLength(1);
  });

  it('does not look up DMs or card actions', async () => {
    const fetchImpl = graph({});
    const { adapter, seen } = install(fetchImpl);

    await adapter.handleMessageActivity({
      activity: channelActivity({ conversation: { conversationType: 'personal', id: 'a:1' } }),
    });
    await adapter.handleMessageActivity({ activity: channelActivity({ value: { actionId: 'approve' } }) });

    expect(fetchImpl).not.toHaveBeenCalled();
    expect(seen).toHaveLength(2);
  });
});
