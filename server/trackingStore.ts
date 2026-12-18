import fs from 'node:fs';
import path from 'node:path';

export type TrackedDeliveryStatus = 'Sent' | 'Bounced' | 'Error' | 'Unsubscribed';
export type TrackedEventType = 'open' | 'click' | 'unsubscribe' | 'bounce';

export interface TrackedRecipient {
  key: string;
  id: string;
  campaign: string;
  name: string;
  email: string;
  status: TrackedDeliveryStatus;
  sentAt: string;
  sentAtMs: number;
  errorReason?: string;
  bounceReason?: string;
  bouncedAt?: string;
  firstOpenedAt?: string;
  firstOpenedAtMs?: number;
  lastOpenedAt?: string;
  openCount: number;
  clickCount: number;
  clickedUrls: string[];
  unsubscribedAt?: string;
}

export interface TrackedEvent {
  id: string;
  timestamp: string;
  campaign: string;
  contactId: string;
  event: TrackedEventType;
  detail: string;
}

interface PersistedStore {
  recipients: Record<string, TrackedRecipient>;
  events: TrackedEvent[];
}

const DATA_DIR = path.resolve('.data');
const STORE_PATH = path.join(DATA_DIR, 'tracking-store.json');
const MAX_EVENTS = 5000;

function normalizePersistedStatus(raw: string | undefined): TrackedDeliveryStatus {
  const val = (raw || '').toLowerCase();
  if (val === 'bounce' || val === 'bounced') return 'Bounced';
  if (val === 'erro' || val === 'error') return 'Error';
  if (val === 'descadastrado' || val === 'unsubscribed') return 'Unsubscribed';
  return 'Sent';
}

function formatTimestamp(date: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(
    date.getHours()
  )}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

function makeKey(campaign: string, contactId: string): string {
  return `${campaign.trim()}::${contactId.trim()}`;
}

function loadStore(): PersistedStore {
  try {
    if (fs.existsSync(STORE_PATH)) {
      const raw = fs.readFileSync(STORE_PATH, 'utf8');
      const parsed = JSON.parse(raw) as Partial<PersistedStore>;
      const normalizedRecipients: Record<string, TrackedRecipient> = {};
      if (parsed.recipients && typeof parsed.recipients === 'object') {
        for (const [k, rec] of Object.entries(parsed.recipients)) {
          normalizedRecipients[k] = {
            ...rec,
            status: normalizePersistedStatus(rec.status),
          };
        }
      }
      return {
        recipients: normalizedRecipients,
        events: Array.isArray(parsed.events) ? parsed.events : [],
      };
    }
  } catch {
    // Fallback to clean store on unreadable file
  }
  return { recipients: {}, events: [] };
}

let store: PersistedStore = loadStore();

function persistStore(): void {
  try {
    if (!fs.existsSync(DATA_DIR)) {
      fs.mkdirSync(DATA_DIR, { recursive: true });
    }
    const tmpPath = `${STORE_PATH}.tmp`;
    fs.writeFileSync(tmpPath, JSON.stringify(store, null, 2), 'utf8');
    fs.renameSync(tmpPath, STORE_PATH);
  } catch (err) {
    console.error('Failed to persist tracking store:', err);
  }
}

export function recordSentRecipient(params: {
  id: string;
  campaign: string;
  name: string;
  email: string;
  status: 'Sent' | 'Error';
  errorReason?: string;
}): void {
  const now = new Date();
  const ts = formatTimestamp(now);
  const key = makeKey(params.campaign, params.id);
  const existing = store.recipients[key];

  store.recipients[key] = {
    key,
    id: params.id,
    campaign: params.campaign,
    name: params.name,
    email: params.email,
    status: params.status,
    sentAt: ts,
    sentAtMs: now.getTime(),
    errorReason: params.errorReason,
    bounceReason: params.status === 'Error' ? params.errorReason : existing?.bounceReason,
    bouncedAt: params.status === 'Error' ? ts : existing?.bouncedAt,
    firstOpenedAt: existing?.firstOpenedAt,
    firstOpenedAtMs: existing?.firstOpenedAtMs,
    lastOpenedAt: existing?.lastOpenedAt,
    openCount: existing?.openCount ?? 0,
    clickCount: existing?.clickCount ?? 0,
    clickedUrls: existing?.clickedUrls ?? [],
    unsubscribedAt: existing?.unsubscribedAt,
  };

  persistStore();
}

export function recordTrackingEvent(params: {
  campaign: string;
  contactId: string;
  event: 'open' | 'click' | 'unsubscribe';
  detail?: string;
}): void {
  const now = new Date();
  const ts = formatTimestamp(now);
  const campaign = params.campaign.trim() || 'NO-CAMPAIGN';
  const contactId = params.contactId.trim() || 'UNKNOWN';

  store.events.unshift({
    id: `evt-${now.getTime()}-${Math.random().toString(36).slice(2, 7)}`,
    timestamp: ts,
    campaign,
    contactId,
    event: params.event,
    detail: params.detail || '',
  });
  if (store.events.length > MAX_EVENTS) {
    store.events = store.events.slice(0, MAX_EVENTS);
  }

  const key = makeKey(campaign, contactId);
  let rec = store.recipients[key];
  if (!rec) {
    const fallbackMatch = Object.values(store.recipients).find(
      (r) => r.id.toLowerCase() === contactId.toLowerCase()
    );
    if (fallbackMatch) {
      rec = fallbackMatch;
    } else {
      rec = {
        key,
        id: contactId,
        campaign,
        name: contactId,
        email: '—',
        status: 'Sent',
        sentAt: ts,
        sentAtMs: now.getTime(),
        openCount: 0,
        clickCount: 0,
        clickedUrls: [],
      };
      store.recipients[key] = rec;
    }
  }

  if (params.event === 'open') {
    rec.openCount += 1;
    if (!rec.firstOpenedAt) {
      rec.firstOpenedAt = ts;
      rec.firstOpenedAtMs = now.getTime();
    }
    rec.lastOpenedAt = ts;
  } else if (params.event === 'click') {
    rec.clickCount += 1;
    if (!rec.firstOpenedAt) {
      rec.firstOpenedAt = ts;
      rec.firstOpenedAtMs = now.getTime();
      rec.openCount = Math.max(rec.openCount, 1);
    }
    if (params.detail && !rec.clickedUrls.includes(params.detail)) {
      rec.clickedUrls.push(params.detail);
    }
  } else if (params.event === 'unsubscribe') {
    rec.status = 'Unsubscribed';
    rec.unsubscribedAt = ts;
  }

  persistStore();
}

export function markBounceByEmail(
  bouncedEmail: string,
  reason: string,
  bouncedAt?: string
): boolean {
  const target = bouncedEmail.trim().toLowerCase();
  if (!target) return false;

  const ts = bouncedAt || formatTimestamp();
  let updatedAny = false;

  Object.values(store.recipients).forEach((rec) => {
    if (rec.email.trim().toLowerCase() === target && rec.status !== 'Bounced') {
      rec.status = 'Bounced';
      rec.bounceReason = reason;
      rec.bouncedAt = ts;
      updatedAny = true;

      store.events.unshift({
        id: `evt-bnc-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        timestamp: ts,
        campaign: rec.campaign,
        contactId: rec.id,
        event: 'bounce',
        detail: reason,
      });
    }
  });

  if (updatedAny) {
    if (store.events.length > MAX_EVENTS) {
      store.events = store.events.slice(0, MAX_EVENTS);
    }
    persistStore();
  }

  return updatedAny;
}

export function resetTrackingStore(): void {
  store = { recipients: {}, events: [] };
  persistStore();
}

export function getAnalyticsSummary(campaignFilter?: string) {
  const allRecipients = Object.values(store.recipients);
  const campaigns = Array.from(new Set(allRecipients.map((r) => r.campaign))).sort();

  const recipients = campaignFilter
    ? allRecipients.filter((r) => r.campaign === campaignFilter)
    : allRecipients;

  const events = campaignFilter
    ? store.events.filter((e) => e.campaign === campaignFilter)
    : store.events;

  const totalAttempted = recipients.length;
  const bouncedCount = recipients.filter((r) => r.status === 'Bounced').length;
  const erroredCount = recipients.filter((r) => r.status === 'Error').length;
  const failedTotal = bouncedCount + erroredCount;
  const deliveredCount = Math.max(0, totalAttempted - failedTotal);
  const unsubscribedCount = recipients.filter((r) => r.status === 'Unsubscribed').length;

  const uniqueOpens = recipients.filter((r) => r.openCount > 0).length;
  const totalOpens = recipients.reduce((acc, r) => acc + r.openCount, 0);
  const uniqueClicks = recipients.filter((r) => r.clickCount > 0).length;
  const totalClicks = recipients.reduce((acc, r) => acc + r.clickCount, 0);

  const pct = (num: number, den: number) =>
    den > 0 ? Math.round((num / den) * 1000) / 10 : 0;

  const openDeltasMinutes: number[] = [];
  recipients.forEach((r) => {
    if (r.firstOpenedAtMs && r.sentAtMs && r.firstOpenedAtMs >= r.sentAtMs) {
      openDeltasMinutes.push((r.firstOpenedAtMs - r.sentAtMs) / 60000);
    }
  });
  const avgTimeToFirstOpenMinutes =
    openDeltasMinutes.length > 0
      ? Math.round(
          (openDeltasMinutes.reduce((a, b) => a + b, 0) / openDeltasMinutes.length) * 10
        ) / 10
      : null;

  const linkMap = new Map<string, { url: string; totalClicks: number; uniqueIds: Set<string> }>();
  events.forEach((e) => {
    if (e.event === 'click' && e.detail) {
      const entry = linkMap.get(e.detail) ?? {
        url: e.detail,
        totalClicks: 0,
        uniqueIds: new Set<string>(),
      };
      entry.totalClicks += 1;
      entry.uniqueIds.add(e.contactId);
      linkMap.set(e.detail, entry);
    }
  });

  const topLinks = Array.from(linkMap.values())
    .map((entry) => ({
      url: entry.url,
      totalClicks: entry.totalClicks,
      uniqueClickers: entry.uniqueIds.size,
    }))
    .sort((a, b) => b.totalClicks - a.totalClicks)
    .slice(0, 10);

  const sortedRecipients = [...recipients].sort((a, b) => b.sentAtMs - a.sentAtMs);

  return {
    campaigns,
    metrics: {
      totalAttempted,
      deliveredCount,
      bouncedCount,
      erroredCount,
      failedTotal,
      uniqueOpens,
      totalOpens,
      uniqueClicks,
      totalClicks,
      unsubscribedCount,
      deliveryRate: pct(deliveredCount, totalAttempted),
      bounceRate: pct(failedTotal, totalAttempted),
      openRate: pct(uniqueOpens, deliveredCount),
      clickRate: pct(uniqueClicks, deliveredCount),
      clickToOpenRate: pct(uniqueClicks, uniqueOpens),
      unsubscribeRate: pct(unsubscribedCount, deliveredCount),
      avgTimeToFirstOpenMinutes,
    },
    topLinks,
    recipients: sortedRecipients,
    recentEvents: events.slice(0, 100),
  };
}
