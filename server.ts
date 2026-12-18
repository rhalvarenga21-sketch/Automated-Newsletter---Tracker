import 'dotenv/config';
import crypto from 'node:crypto';
import path from 'node:path';
import cookieParser from 'cookie-parser';
import express from 'express';
import { createServer as createViteServer } from 'vite';
import {
  SESSION_COOKIE_NAME,
  STATE_COOKIE_NAME,
  SessionEntry,
  consumeOAuthState,
  createOAuthState,
  deleteSession,
  getAppUrl,
  getMicrosoftTenant,
  getRedirectUri,
  getSession,
  isAllowedRequestOrigin,
  renderOAuthCallbackHtml,
  saveSession,
} from './server/oauthHelpers.ts';
import {
  getAnalyticsSummary,
  markBounceByEmail,
  recordSentRecipient,
  recordTrackingEvent,
  resetTrackingStore,
} from './server/trackingStore.ts';

const GRAPH_ME_URL = 'https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName';
const GRAPH_SEND_MAIL_URL = 'https://graph.microsoft.com/v1.0/me/sendMail';
const GRAPH_MESSAGES_URL =
  'https://graph.microsoft.com/v1.0/me/messages?$top=50&$orderby=receivedDateTime%20desc&$select=id,subject,from,receivedDateTime,bodyPreview,body';
const MICROSOFT_SCOPES = 'openid profile email offline_access User.Read Mail.Send Mail.Read';

const TRANSPARENT_GIF_BUFFER = Buffer.from(
  'R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7',
  'base64'
);

const UNSUBSCRIBE_CONFIRM_HTML = `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>Unsubscribed</title>
  <style>
    body{font-family:'Segoe UI',Arial,sans-serif;background:#f8fafc;color:#0f172a;display:flex;align-items:center;justify-content:center;min-height:100vh;margin:0;padding:24px;}
    .box{max-width:460px;background:#fff;border:1px solid #e2e8f0;border-radius:8px;padding:32px;text-align:center;}
    h1{font-size:20px;margin:0 0 12px;color:#0f6cbd;}
    p{font-size:14px;line-height:1.6;color:#475569;margin:0;}
  </style>
</head>
<body>
  <div class="box">
    <h1>Successfully Unsubscribed</h1>
    <p>Your anonymous recipient ID has been marked as <strong>Unsubscribed</strong> and you will no longer receive this newsletter.</p>
  </div>
</body>
</html>`;

const MAX_RECIPIENTS_PER_REQUEST = 200;
const MAX_ATTACHMENT_BASE64_LEN = 11 * 1024 * 1024;
const MAX_INLINE_IMAGES = 25;

const ALLOWED_IMAGE_MIME: Record<string, string> = {
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/jpg': 'jpg',
  'image/gif': 'gif',
  'image/webp': 'webp',
};

interface GraphFileAttachment {
  '@odata.type': '#microsoft.graph.fileAttachment';
  name: string;
  contentType: string;
  contentBytes: string;
  contentId?: string;
  isInline?: boolean;
}

function extractInlineDataUriImages(html: string): {
  processedHtml: string;
  inlineAttachments: GraphFileAttachment[];
} {
  const inlineAttachments: GraphFileAttachment[] = [];
  const dedupeMap = new Map<string, string>();
  const dataUriRegex =
    /(<img\b[^>]*?\bsrc=)(["'])data:(image\/[a-zA-Z0-9.+-]+);base64,([A-Za-z0-9+/=\s]+)\2([^>]*>)/gi;

  const processedHtml = html.replace(
    dataUriRegex,
    (
      fullMatch,
      prefix: string,
      quote: string,
      rawMime: string,
      rawBase64: string,
      suffix: string
    ) => {
      const mime = rawMime.toLowerCase();
      const ext = ALLOWED_IMAGE_MIME[mime];
      if (!ext) return fullMatch;

      const cleanBase64 = rawBase64.replace(/\s+/g, '');
      if (!cleanBase64 || cleanBase64.length > MAX_ATTACHMENT_BASE64_LEN) {
        return fullMatch;
      }

      const key = `${mime}:${cleanBase64.slice(0, 64)}:${cleanBase64.length}`;
      let contentId = dedupeMap.get(key);

      if (!contentId) {
        if (inlineAttachments.length >= MAX_INLINE_IMAGES) {
          return fullMatch;
        }
        const idx = inlineAttachments.length + 1;
        contentId = `word_img_${idx}`;
        dedupeMap.set(key, contentId);

        const normalizedMime = mime === 'image/jpg' ? 'image/jpeg' : mime;
        inlineAttachments.push({
          '@odata.type': '#microsoft.graph.fileAttachment',
          name: `${contentId}.${ext}`,
          contentType: normalizedMime,
          contentId,
          isInline: true,
          contentBytes: cleanBase64,
        });
      }

      const hasStyle = /\bstyle\s*=/i.test(prefix) || /\bstyle\s*=/i.test(suffix);
      const styledSuffix = hasStyle ? suffix : ` style="max-width:100%;height:auto;"${suffix}`;

      return `${prefix}${quote}cid:${contentId}${quote}${styledSuffix}`;
    }
  );

  return { processedHtml, inlineAttachments };
}

function injectLiveTracking(
  html: string,
  campaign: string,
  contactId: string
): string {
  const baseTrackUrl = `${getAppUrl()}/t`;
  const cid = encodeURIComponent(campaign.trim() || 'CAMPAIGN');
  const uid = encodeURIComponent(contactId.trim() || 'UID');

  const linkRegex = /(<a\b[^>]*?\bhref=)(["'])(https?:\/\/[^"']+)\2/gi;
  const withTrackedLinks = html.replace(
    linkRegex,
    (match, prefix: string, quote: string, href: string) => {
      if (href.startsWith(baseTrackUrl) || href.includes('type=unsubscribe')) {
        return match;
      }
      const trackedHref = `${baseTrackUrl}?cid=${cid}&uid=${uid}&type=click&url=${encodeURIComponent(href)}`;
      return `${prefix}${quote}${trackedHref}${quote}`;
    }
  );

  const pixelUrl = `${baseTrackUrl}?cid=${cid}&uid=${uid}&type=open`;
  const pixelImg = `<img src="${pixelUrl}" width="1" height="1" style="display:block;width:1px;height:1px;border:0;opacity:0;" alt="" />`;

  return `${withTrackedLinks}\n${pixelImg}`;
}

function classifyBounceReason(text: string): string {
  const lower = text.toLowerCase();
  if (
    lower.includes('550 5.1.1') ||
    lower.includes('user unknown') ||
    lower.includes('does not exist') ||
    lower.includes("address couldn't be found") ||
    lower.includes('não pôde ser encontrado') ||
    lower.includes('endereço não encontrado')
  ) {
    return '550 5.1.1 — Mailbox not found or email address no longer exists';
  }
  if (
    lower.includes('550 5.4.1') ||
    lower.includes('recipient address rejected') ||
    lower.includes('access denied')
  ) {
    return '550 5.4.1 — Recipient address rejected by destination server';
  }
  if (
    lower.includes('552') ||
    lower.includes('mailbox full') ||
    lower.includes('quota') ||
    lower.includes('caixa de correio está cheia')
  ) {
    return '552 — Recipient mailbox is full (Soft Bounce)';
  }
  if (
    lower.includes('dns') ||
    lower.includes('domain') ||
    lower.includes('mx record') ||
    lower.includes("couldn't be resolved") ||
    lower.includes('domínio')
  ) {
    return 'Invalid domain or no active MX record found';
  }
  if (
    lower.includes('blocked') ||
    lower.includes('spam') ||
    lower.includes('policy') ||
    lower.includes('550 5.7')
  ) {
    return '550 5.7.x — Blocked by recipient security or anti-spam policy';
  }
  return 'Delivery failure reported by mail server (NDR / Postmaster)';
}

function isNdrBounceMessage(msg: {
  subject?: string;
  from?: { emailAddress?: { address?: string; name?: string } };
}): boolean {
  const subj = (msg.subject || '').toLowerCase();
  const fromAddr = (msg.from?.emailAddress?.address || '').toLowerCase();
  const fromName = (msg.from?.emailAddress?.name || '').toLowerCase();

  const subjectHints = [
    'undeliverable',
    'delivery has failed',
    'mail delivery',
    'failure notice',
    'returned mail',
    'não entregue',
    'falha na entrega',
    'não foi possível entregar',
  ];
  const senderHints = ['postmaster', 'mailer-daemon', 'microsoftexchange', 'noreply'];

  return (
    subjectHints.some((h) => subj.includes(h)) ||
    senderHints.some((h) => fromAddr.includes(h) || fromName.includes(h))
  );
}

const app = express();
app.set('trust proxy', 1);
app.use(express.json({ limit: '25mb' }));
app.use(cookieParser());

const BASE_COOKIE_OPTIONS = {
  httpOnly: true,
  secure: true,
  sameSite: 'none' as const,
  path: '/',
};

const STATE_COOKIE_BASE = {
  httpOnly: true,
  secure: true,
  sameSite: 'none' as const,
  path: '/auth/callback',
};

function getMicrosoftEndpoints() {
  const tenant = getMicrosoftTenant();
  return {
    authorizeUrl: `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize`,
    tokenUrl: `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`,
  };
}

async function ensureFreshAccessToken(
  sessionId: string,
  session: SessionEntry
): Promise<string> {
  if (Date.now() < session.accessTokenExpiresAt - 120_000) {
    return session.accessToken;
  }
  if (!session.refreshToken) {
    return session.accessToken;
  }

  const clientId = process.env['MICROSOFT_CLIENT_ID'] || '';
  const clientSecret = process.env['MICROSOFT_CLIENT_SECRET'] || '';
  if (!clientId || !clientSecret) {
    return session.accessToken;
  }

  const { tokenUrl } = getMicrosoftEndpoints();
  const resp = await fetch(tokenUrl, {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      grant_type: 'refresh_token',
      client_id: clientId,
      client_secret: clientSecret,
      refresh_token: session.refreshToken,
      scope: MICROSOFT_SCOPES,
    }),
  });

  const data = (await resp.json()) as {
    access_token?: string;
    refresh_token?: string;
    expires_in?: number;
  };

  if (!resp.ok || !data.access_token) {
    throw new Error('Microsoft 365 session expired. Please reconnect your Outlook account.');
  }

  const nextExpiresAt = Date.now() + (data.expires_in || 3600) * 1000;
  saveSession(sessionId, {
    accessToken: data.access_token,
    refreshToken: data.refresh_token || session.refreshToken,
    accessTokenExpiresAt: nextExpiresAt,
    user: session.user,
  });

  return data.access_token;
}

// Live Zero-PII Tracking Endpoint (stores NO IP or User-Agent)
app.get('/t', (req, res) => {
  const cid =
    typeof req.query['cid'] === 'string' ? req.query['cid'].trim().slice(0, 80) : 'NO-CAMPAIGN';
  const uid =
    typeof req.query['uid'] === 'string' ? req.query['uid'].trim().slice(0, 64) : '';
  const type =
    typeof req.query['type'] === 'string' ? req.query['type'].trim().toLowerCase() : '';
  const rawUrl =
    typeof req.query['url'] === 'string' ? req.query['url'].trim() : '';

  if (type === 'open') {
    if (uid) {
      recordTrackingEvent({ campaign: cid, contactId: uid, event: 'open' });
    }
    res.setHeader('Content-Type', 'image/gif');
    res.setHeader('Cache-Control', 'no-cache, no-store, must-revalidate');
    res.setHeader('Pragma', 'no-cache');
    res.setHeader('Expires', '0');
    res.status(200).send(TRANSPARENT_GIF_BUFFER);
    return;
  }

  if (type === 'click') {
    const lowerUrl = rawUrl.toLowerCase();
    if (!lowerUrl.startsWith('https://') && !lowerUrl.startsWith('http://')) {
      res
        .status(400)
        .type('text/plain; charset=utf-8')
        .send('Invalid destination URL blocked by anti-open-redirect policy.');
      return;
    }
    if (uid) {
      recordTrackingEvent({ campaign: cid, contactId: uid, event: 'click', detail: rawUrl });
    }
    res.setHeader('Cache-Control', 'no-store');
    res.redirect(302, rawUrl);
    return;
  }

  if (type === 'unsubscribe') {
    if (uid) {
      recordTrackingEvent({ campaign: cid, contactId: uid, event: 'unsubscribe' });
    }
    res.setHeader('Cache-Control', 'no-store');
    res.status(200).type('html').send(UNSUBSCRIBE_CONFIRM_HTML);
    return;
  }

  res
    .status(400)
    .type('text/plain; charset=utf-8')
    .send('Invalid "type" parameter. Use open, click, or unsubscribe.');
});

// Microsoft Entra ID OAuth 2.0 Endpoints
app.get('/api/auth/url', (_req, res) => {
  const clientId = (process.env['MICROSOFT_CLIENT_ID'] || '').trim();
  const clientSecret = (process.env['MICROSOFT_CLIENT_SECRET'] || '').trim();
  if (!clientId || !clientSecret) {
    res.status(500).json({
      error:
        'Set MICROSOFT_CLIENT_ID and MICROSOFT_CLIENT_SECRET in Settings > Secrets to connect your Outlook account.',
    });
    return;
  }

  const { state, nonce, codeChallenge } = createOAuthState();
  res.cookie(STATE_COOKIE_NAME, nonce, {
    ...STATE_COOKIE_BASE,
    maxAge: 10 * 60 * 1000,
  });

  const { authorizeUrl } = getMicrosoftEndpoints();
  const params = new URLSearchParams({
    client_id: clientId,
    response_type: 'code',
    redirect_uri: getRedirectUri('/auth/callback'),
    response_mode: 'query',
    scope: MICROSOFT_SCOPES,
    state,
    code_challenge: codeChallenge,
    code_challenge_method: 'S256',
    prompt: 'select_account',
  });

  res.json({ url: `${authorizeUrl}?${params.toString()}` });
});

app.get(['/auth/callback', '/auth/callback/'], async (req, res) => {
  const error = typeof req.query['error'] === 'string' ? req.query['error'] : undefined;
  const errorDescription =
    typeof req.query['error_description'] === 'string'
      ? req.query['error_description']
      : undefined;
  const code = typeof req.query['code'] === 'string' ? req.query['code'] : undefined;
  const state = typeof req.query['state'] === 'string' ? req.query['state'] : undefined;
  const stateNonce = req.cookies?.[STATE_COOKIE_NAME] as string | undefined;

  res.clearCookie(STATE_COOKIE_NAME, STATE_COOKIE_BASE);

  const stateResult = consumeOAuthState(state, stateNonce);
  if (error || !code || !stateResult.valid || !stateResult.codeVerifier) {
    res
      .status(400)
      .type('html')
      .send(
        renderOAuthCallbackHtml(
          false,
          errorDescription || error || 'Invalid or expired OAuth state.'
        )
      );
    return;
  }

  try {
    const { tokenUrl } = getMicrosoftEndpoints();
    const tokenResp = await fetch(tokenUrl, {
      method: 'POST',
      headers: {
        Accept: 'application/json',
        'Content-Type': 'application/x-www-form-urlencoded',
      },
      body: new URLSearchParams({
        grant_type: 'authorization_code',
        client_id: (process.env['MICROSOFT_CLIENT_ID'] || '').trim(),
        client_secret: (process.env['MICROSOFT_CLIENT_SECRET'] || '').trim(),
        code,
        redirect_uri: getRedirectUri('/auth/callback'),
        code_verifier: stateResult.codeVerifier,
        scope: MICROSOFT_SCOPES,
      }),
    });

    const tokenData = (await tokenResp.json()) as {
      access_token?: string;
      refresh_token?: string;
      expires_in?: number;
      error?: string;
      error_description?: string;
    };

    if (!tokenResp.ok || !tokenData.access_token) {
      throw new Error(tokenData.error_description || tokenData.error || 'Token exchange failed');
    }

    let displayName = 'Microsoft 365 User';
    let mail = '';
    try {
      const meResp = await fetch(GRAPH_ME_URL, {
        headers: { Authorization: `Bearer ${tokenData.access_token}` },
      });
      if (meResp.ok) {
        const meData = (await meResp.json()) as {
          displayName?: string;
          mail?: string;
          userPrincipalName?: string;
        };
        displayName = meData.displayName || displayName;
        mail = meData.mail || meData.userPrincipalName || '';
      }
    } catch {
      // Non-fatal
    }

    const sessionId = crypto.randomBytes(32).toString('hex');
    saveSession(sessionId, {
      accessToken: tokenData.access_token,
      refreshToken: tokenData.refresh_token,
      accessTokenExpiresAt: Date.now() + (tokenData.expires_in || 3600) * 1000,
      user: { displayName, mail },
    });

    res.cookie(SESSION_COOKIE_NAME, sessionId, {
      ...BASE_COOKIE_OPTIONS,
      maxAge: 7 * 24 * 60 * 60 * 1000,
    });
    res.type('html').send(renderOAuthCallbackHtml(true));
  } catch (err) {
    console.error('Microsoft OAuth callback error:', err);
    res
      .status(500)
      .type('html')
      .send(renderOAuthCallbackHtml(false, 'Unable to authenticate with Microsoft 365.'));
  }
});

app.get('/api/auth/status', (req, res) => {
  const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
  const session = getSession(sid);
  const configured = Boolean(
    (process.env['MICROSOFT_CLIENT_ID'] || '').trim() &&
      (process.env['MICROSOFT_CLIENT_SECRET'] || '').trim()
  );

  res.json({
    connected: Boolean(session),
    configured,
    user: session?.user ?? null,
    redirectUri: getRedirectUri('/auth/callback'),
  });
});

app.post('/api/auth/logout', (req, res) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Forbidden origin.' });
    return;
  }
  const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
  deleteSession(sid);
  res.clearCookie(SESSION_COOKIE_NAME, BASE_COOKIE_OPTIONS);
  res.json({ ok: true });
});

interface SendRecipientInput {
  id: string;
  name: string;
  email: string;
  subject: string;
  htmlBody: string;
}

interface AttachmentInput {
  fileName: string;
  contentType: string;
  contentBytesBase64: string;
}

const SIMPLE_EMAIL_REGEX = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

app.post('/api/mail/send', async (req, res) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Forbidden origin.' });
    return;
  }

  const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
  const session = getSession(sid);
  if (!sid || !session) {
    res.status(401).json({
      error: 'Please connect your Microsoft Outlook account before sending emails.',
    });
    return;
  }

  const body = req.body as {
    campaign?: string;
    enableTracking?: boolean;
    recipients?: SendRecipientInput[];
    attachment?: AttachmentInput | null;
    saveToSentItems?: boolean;
  };

  if (!Array.isArray(body.recipients) || body.recipients.length === 0) {
    res.status(400).json({ error: 'Please include at least one recipient.' });
    return;
  }

  if (body.recipients.length > MAX_RECIPIENTS_PER_REQUEST) {
    res.status(400).json({
      error: `Batch size limit of ${MAX_RECIPIENTS_PER_REQUEST} recipients exceeded.`,
    });
    return;
  }

  const campaign =
    typeof body.campaign === 'string' && body.campaign.trim()
      ? body.campaign.trim().slice(0, 80)
      : 'CAMPAIGN';
  const enableTracking = body.enableTracking !== false;

  let graphAttachment: GraphFileAttachment | undefined;
  if (body.attachment) {
    const att = body.attachment;
    if (
      typeof att.fileName !== 'string' ||
      typeof att.contentBytesBase64 !== 'string' ||
      att.contentBytesBase64.length > MAX_ATTACHMENT_BASE64_LEN
    ) {
      res.status(400).json({ error: 'Invalid attachment or file exceeds 8 MB limit.' });
      return;
    }
    const safeName =
      path.basename(att.fileName).replace(/[\r\n<>:"/\\|?*]+/g, '_') || 'newsletter.docx';
    graphAttachment = {
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: safeName,
      contentType:
        typeof att.contentType === 'string' && att.contentType.trim()
          ? att.contentType.trim()
          : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      contentBytes: att.contentBytesBase64,
    };
  }

  let accessToken: string;
  try {
    accessToken = await ensureFreshAccessToken(sid, session);
  } catch (err) {
    res.status(401).json({
      error: err instanceof Error ? err.message : 'Microsoft 365 session expired.',
    });
    return;
  }

  const results: {
    id: string;
    email: string;
    status: 'Sent' | 'Error';
    error?: string;
  }[] = [];

  for (let i = 0; i < body.recipients.length; i += 1) {
    const r = body.recipients[i];
    const cleanId =
      typeof r.id === 'string' && r.id.trim() ? r.id.trim() : `P${String(i + 1).padStart(3, '0')}`;
    const cleanName = typeof r.name === 'string' ? r.name.trim() : '';
    const cleanEmail = typeof r.email === 'string' ? r.email.trim() : '';
    const cleanSubject =
      typeof r.subject === 'string' && r.subject.trim()
        ? r.subject.replace(/[\r\n]+/g, ' ').trim().slice(0, 255)
        : 'Newsletter';
    const rawHtml = typeof r.htmlBody === 'string' ? r.htmlBody : '';

    if (!SIMPLE_EMAIL_REGEX.test(cleanEmail)) {
      const errReason = 'Invalid email address format.';
      recordSentRecipient({
        id: cleanId,
        campaign,
        name: cleanName || cleanEmail || cleanId,
        email: cleanEmail || '(empty)',
        status: 'Error',
        errorReason: errReason,
      });
      results.push({
        id: cleanId,
        email: cleanEmail || '(empty)',
        status: 'Error',
        error: errReason,
      });
      continue;
    }

    const htmlWithTracking = enableTracking
      ? injectLiveTracking(rawHtml, campaign, cleanId)
      : rawHtml;

    const { processedHtml, inlineAttachments } = extractInlineDataUriImages(htmlWithTracking);
    const allAttachments: GraphFileAttachment[] = [...inlineAttachments];
    if (graphAttachment) {
      allAttachments.push(graphAttachment);
    }

    const messagePayload: Record<string, unknown> = {
      subject: cleanSubject,
      body: {
        contentType: 'HTML',
        content: processedHtml,
      },
      toRecipients: [
        {
          emailAddress: {
            address: cleanEmail,
            name: cleanName || undefined,
          },
        },
      ],
    };

    if (allAttachments.length > 0) {
      messagePayload['attachments'] = allAttachments;
    }

    try {
      const graphResp = await fetch(GRAPH_SEND_MAIL_URL, {
        method: 'POST',
        headers: {
          Authorization: `Bearer ${accessToken}`,
          'Content-Type': 'application/json',
        },
        body: JSON.stringify({
          message: messagePayload,
          saveToSentItems: body.saveToSentItems !== false,
        }),
      });

      if (graphResp.ok || graphResp.status === 202) {
        recordSentRecipient({
          id: cleanId,
          campaign,
          name: cleanName || cleanEmail,
          email: cleanEmail,
          status: 'Sent',
        });
        results.push({
          id: cleanId,
          email: cleanEmail,
          status: 'Sent',
        });
      } else {
        let graphErrMsg = `Microsoft Graph HTTP ${graphResp.status}`;
        try {
          const errJson = (await graphResp.json()) as {
            error?: { code?: string; message?: string };
          };
          if (errJson.error?.message) {
            graphErrMsg = `${errJson.error.code || 'Error'}: ${errJson.error.message}`;
          }
        } catch {
          // keep status fallback
        }
        recordSentRecipient({
          id: cleanId,
          campaign,
          name: cleanName || cleanEmail,
          email: cleanEmail,
          status: 'Error',
          errorReason: graphErrMsg,
        });
        results.push({
          id: cleanId,
          email: cleanEmail,
          status: 'Error',
          error: graphErrMsg,
        });
      }
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : 'Network error calling Outlook 365.';
      recordSentRecipient({
        id: cleanId,
        campaign,
        name: cleanName || cleanEmail,
        email: cleanEmail,
        status: 'Error',
        errorReason: errMsg,
      });
      results.push({
        id: cleanId,
        email: cleanEmail,
        status: 'Error',
        error: errMsg,
      });
    }

    if (body.recipients.length > 5 && i < body.recipients.length - 1) {
      await new Promise((resolve) => setTimeout(resolve, 600));
    }
  }

  const sentCount = results.filter((x) => x.status === 'Sent').length;
  const errorCount = results.filter((x) => x.status === 'Error').length;

  res.json({
    sentCount,
    errorCount,
    trackingEnabled: enableTracking,
    trackingEndpoint: `${getAppUrl()}/t`,
    sender: session.user.mail || session.user.displayName,
    results,
  });
});

app.get('/api/analytics', (req, res) => {
  const campaign =
    typeof req.query['campaign'] === 'string' && req.query['campaign'].trim()
      ? req.query['campaign'].trim()
      : undefined;

  res.json({
    trackingEndpoint: `${getAppUrl()}/t`,
    ...getAnalyticsSummary(campaign),
  });
});

app.post('/api/analytics/check-bounces', async (req, res) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Forbidden origin.' });
    return;
  }

  const sid = req.cookies?.[SESSION_COOKIE_NAME] as string | undefined;
  const session = getSession(sid);
  if (!sid || !session) {
    res.status(401).json({
      error: 'Connect your Outlook account to scan your inbox for bounced (NDR) emails.',
    });
    return;
  }

  let accessToken: string;
  try {
    accessToken = await ensureFreshAccessToken(sid, session);
  } catch (err) {
    res.status(401).json({
      error: err instanceof Error ? err.message : 'Microsoft 365 session expired.',
    });
    return;
  }

  try {
    const msgResp = await fetch(GRAPH_MESSAGES_URL, {
      headers: { Authorization: `Bearer ${accessToken}` },
    });

    if (msgResp.status === 403) {
      res.status(403).json({
        error:
          'Mail.Read permission required: add "Mail.Read" (Delegated) under Azure → API permissions, then click Reconnect Outlook Account.',
      });
      return;
    }

    if (!msgResp.ok) {
      res.status(500).json({
        error: `Unable to read Outlook inbox (HTTP ${msgResp.status}).`,
      });
      return;
    }

    const data = (await msgResp.json()) as {
      value?: {
        id?: string;
        subject?: string;
        receivedDateTime?: string;
        from?: { emailAddress?: { address?: string; name?: string } };
        bodyPreview?: string;
        body?: { content?: string };
      }[];
    };

    const messages = data.value || [];
    const ndrMessages = messages.filter((m) => isNdrBounceMessage(m));

    const summaryBefore = getAnalyticsSummary();
    const knownEmails = new Set(
      summaryBefore.recipients
        .map((r) => r.email.trim().toLowerCase())
        .filter((e) => e.includes('@'))
    );

    const detectedBounces: { email: string; reason: string; subject: string }[] = [];
    const emailExtractRegex = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g;

    for (const ndr of ndrMessages) {
      const combinedText = `${ndr.subject || ''} ${ndr.bodyPreview || ''} ${(ndr.body?.content || '').replace(/<[^>]+>/g, ' ')}`;
      const foundEmails = Array.from(new Set(combinedText.match(emailExtractRegex) || []));
      const reason = classifyBounceReason(combinedText);

      for (const candidate of foundEmails) {
        const lower = candidate.toLowerCase();
        if (knownEmails.has(lower)) {
          const changed = markBounceByEmail(lower, reason);
          if (changed) {
            detectedBounces.push({
              email: lower,
              reason,
              subject: ndr.subject || 'Undeliverable',
            });
          }
        }
      }
    }

    res.json({
      scannedMessages: messages.length,
      ndrMessagesFound: ndrMessages.length,
      newBouncesDetected: detectedBounces.length,
      detectedBounces,
    });
  } catch (err) {
    console.error('Bounce check error:', err);
    res.status(500).json({
      error: 'Failed to scan Outlook inbox for bounce messages.',
    });
  }
});

app.post('/api/analytics/reset', (req, res) => {
  if (!isAllowedRequestOrigin(req.headers.origin)) {
    res.status(403).json({ error: 'Forbidden origin.' });
    return;
  }
  resetTrackingStore();
  res.json({ ok: true });
});

async function startServer() {
  const port = Number(process.env['PORT'] || 3000);
  if (process.env['NODE_ENV'] !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.resolve('dist');
    app.use(express.static(distPath));
    app.get(/.*/, (_req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(port, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${port}`);
  });
}

startServer();
