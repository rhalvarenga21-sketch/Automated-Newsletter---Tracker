import {
  AlertCircle,
  CheckCircle2,
  Download,
  ExternalLink,
  RefreshCw,
  Search,
  ShieldAlert,
  Trash2,
} from 'lucide-react';
import { useCallback, useEffect, useMemo, useState } from 'react';
import * as XLSX from 'xlsx';
import { AnalyticsDashboardResponse, NavSectionId } from '../types/m365';

interface AnalyticsDashboardSectionProps {
  onNavigate: (section: NavSectionId) => void;
}

type RecipientFilter =
  | 'all'
  | 'read'
  | 'unread'
  | 'clicked'
  | 'bounced'
  | 'unsubscribed';

export function AnalyticsDashboardSection({
  onNavigate,
}: AnalyticsDashboardSectionProps) {
  const [data, setData] = useState<AnalyticsDashboardResponse | null>(null);
  const [loading, setLoading] = useState<boolean>(true);
  const [selectedCampaign, setSelectedCampaign] = useState<string>('');
  const [filter, setFilter] = useState<RecipientFilter>('all');
  const [searchQuery, setSearchQuery] = useState<string>('');

  const [checkingBounces, setCheckingBounces] = useState<boolean>(false);
  const [bounceFeedback, setBounceFeedback] = useState<{
    ok: boolean;
    message: string;
    details?: { email: string; reason: string }[];
  } | null>(null);

  const fetchAnalytics = useCallback(
    async (silent = false) => {
      if (!silent) setLoading(true);
      try {
        const qs = selectedCampaign
          ? `?campaign=${encodeURIComponent(selectedCampaign)}`
          : '';
        const resp = await fetch(`/api/analytics${qs}`, { credentials: 'include' });
        if (resp.ok) {
          const json = (await resp.json()) as AnalyticsDashboardResponse;
          setData(json);
        }
      } catch {
        // Keep last state on transient fetch error
      } finally {
        setLoading(false);
      }
    },
    [selectedCampaign]
  );

  useEffect(() => {
    fetchAnalytics();
    const timer = window.setInterval(() => fetchAnalytics(true), 10_000);
    return () => window.clearInterval(timer);
  }, [fetchAnalytics]);

  const handleCheckBounces = async () => {
    setBounceFeedback(null);
    setCheckingBounces(true);
    try {
      const resp = await fetch('/api/analytics/check-bounces', {
        method: 'POST',
        credentials: 'include',
      });
      const json = (await resp.json()) as {
        scannedMessages?: number;
        ndrMessagesFound?: number;
        newBouncesDetected?: number;
        detectedBounces?: { email: string; reason: string; subject: string }[];
        error?: string;
      };

      if (!resp.ok) {
        throw new Error(json.error || `Bounce check failed (HTTP ${resp.status}).`);
      }

      const found = json.newBouncesDetected || 0;
      setBounceFeedback({
        ok: true,
        message:
          found > 0
            ? `Detected ${found} new bounced email(s) across ${json.scannedMessages || 0} recent inbox messages.`
            : `Inbox scan complete (${json.scannedMessages || 0} recent messages checked): no new bounced emails found.`,
        details: json.detectedBounces,
      });
      await fetchAnalytics(true);
    } catch (err) {
      setBounceFeedback({
        ok: false,
        message:
          err instanceof Error
            ? err.message
            : 'Unable to scan Outlook inbox for bounce messages.',
      });
    } finally {
      setCheckingBounces(false);
    }
  };

  const handleResetAnalytics = async () => {
    try {
      const resp = await fetch('/api/analytics/reset', {
        method: 'POST',
        credentials: 'include',
      });
      if (resp.ok) {
        setSelectedCampaign('');
        setBounceFeedback(null);
        await fetchAnalytics();
      }
    } catch {
      // ignore
    }
  };

  const handleExportPerformanceXlsx = () => {
    if (!data) return;
    const wb = XLSX.utils.book_new();
    const rows = [
      [
        'Campaign',
        'Partner_ID',
        'Name',
        'Email',
        'Delivery_Status',
        'Bounce_or_Error_Reason',
        'Sent_At',
        'Opens',
        'First_Opened_At',
        'Clicks',
        'Clicked_Links',
      ],
      ...data.recipients.map((r) => [
        r.campaign,
        r.id,
        r.name,
        r.email,
        r.status,
        r.bounceReason || r.errorReason || '',
        r.sentAt,
        r.openCount,
        r.firstOpenedAt || '',
        r.clickCount,
        r.clickedUrls.join(' | '),
      ]),
    ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [
      { wch: 18 },
      { wch: 12 },
      { wch: 24 },
      { wch: 30 },
      { wch: 16 },
      { wch: 44 },
      { wch: 20 },
      { wch: 10 },
      { wch: 20 },
      { wch: 10 },
      { wch: 48 },
    ];
    XLSX.utils.book_append_sheet(wb, ws, 'Newsletter_Performance');
    XLSX.writeFile(
      wb,
      `Newsletter_Performance_${selectedCampaign || 'All_Campaigns'}.xlsx`
    );
  };

  const filteredRecipients = useMemo(() => {
    if (!data) return [];
    const q = searchQuery.trim().toLowerCase();
    return data.recipients.filter((r) => {
      if (filter === 'read' && r.openCount === 0) return false;
      if (
        filter === 'unread' &&
        (r.openCount > 0 || r.status === 'Bounced' || r.status === 'Error')
      ) {
        return false;
      }
      if (filter === 'clicked' && r.clickCount === 0) return false;
      if (filter === 'bounced' && r.status !== 'Bounced' && r.status !== 'Error') return false;
      if (filter === 'unsubscribed' && r.status !== 'Unsubscribed') return false;

      if (!q) return true;
      return (
        r.name.toLowerCase().includes(q) ||
        r.email.toLowerCase().includes(q) ||
        r.id.toLowerCase().includes(q) ||
        (r.bounceReason || '').toLowerCase().includes(q)
      );
    });
  }, [data, filter, searchQuery]);

  const metrics = data?.metrics;

  return (
    <div className="space-y-8">
      {/* Header */}
      <section className="flex flex-col lg:flex-row lg:items-end justify-between gap-4 pb-6 border-b border-slate-200">
        <div className="space-y-1.5 max-w-3xl">
          <p className="text-xs font-medium text-slate-500">
            Live Open Pixel · Click Tracking (CTR / CTOR) · Outlook Bounce Detection · Zero-PII
          </p>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Analytics Dashboard
          </h1>
          <p className="text-sm text-slate-600 leading-relaxed">
            Monitor delivery health, opens, link clicks, and bounced email addresses in real time
            across all partner campaigns.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={handleCheckBounces}
            disabled={checkingBounces}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold text-white bg-[#0F6CBD] hover:bg-[#115EA3] disabled:bg-slate-400 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <ShieldAlert className="w-3.5 h-3.5" />
            <span>
              {checkingBounces ? 'Scanning Outlook Inbox...' : 'Check Outlook Bounces'}
            </span>
          </button>

          <button
            type="button"
            onClick={() => fetchAnalytics()}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <RefreshCw className="w-3.5 h-3.5" />
            <span>Refresh</span>
          </button>

          <button
            type="button"
            onClick={handleExportPerformanceXlsx}
            disabled={!data || data.recipients.length === 0}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 disabled:opacity-50 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Export Report (.xlsx)</span>
          </button>
        </div>
      </section>

      {/* Bounce Scan Feedback */}
      {bounceFeedback && (
        <section
          className={`p-4 rounded-lg border text-xs space-y-2 ${
            bounceFeedback.ok
              ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
              : 'bg-red-50 border-red-200 text-red-900'
          }`}
        >
          <div className="font-semibold flex items-start gap-2">
            {bounceFeedback.ok ? (
              <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
            ) : (
              <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
            )}
            <span>{bounceFeedback.message}</span>
          </div>
          {bounceFeedback.details && bounceFeedback.details.length > 0 && (
            <div className="pt-1.5 border-t border-black/10 space-y-1 font-mono">
              {bounceFeedback.details.map((b) => (
                <div key={b.email}>
                  <strong>{b.email}</strong> — {b.reason}
                </div>
              ))}
            </div>
          )}
        </section>
      )}

      {/* Campaign Filter & Reset */}
      <div className="flex flex-wrap items-center justify-between gap-4">
        <div className="flex items-center gap-3">
          <label className="text-xs font-semibold text-slate-700">Campaign:</label>
          <select
            aria-label="Filter dashboard by campaign"
            value={selectedCampaign}
            onChange={(e) => setSelectedCampaign(e.target.value)}
            className="px-3 py-1.5 text-xs font-mono bg-white border border-slate-300 rounded-md text-slate-900"
          >
            <option value="">All campaigns ({data?.campaigns.length || 0})</option>
            {(data?.campaigns || []).map((cid) => (
              <option key={cid} value={cid}>
                {cid}
              </option>
            ))}
          </select>
        </div>

        <div className="flex items-center gap-4 text-xs text-slate-500">
          {data && data.recipients.length > 0 && (
            <button
              type="button"
              onClick={handleResetAnalytics}
              className="inline-flex items-center gap-1 text-slate-500 hover:text-red-700 transition-colors cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              <span>Clear history</span>
            </button>
          )}
        </div>
      </div>

      {/* Empty State */}
      {!loading && data && data.recipients.length === 0 ? (
        <section className="bg-white border border-slate-200 rounded-lg p-10 text-center space-y-3">
          <h2 className="text-base font-semibold text-slate-900">
            No tracked sends recorded yet
          </h2>
          <p className="text-sm text-slate-600 max-w-xl mx-auto">
            Send a test email or partner batch from <strong>Send Newsletter</strong> to view live
            delivery rates, opens, link clicks, and bounce diagnostics here.
          </p>
          <button
            type="button"
            onClick={() => onNavigate('dispatch')}
            className="mt-2 inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-[#0F6CBD] hover:bg-[#115EA3] rounded-md transition-colors cursor-pointer"
          >
            <span>Go to Send Newsletter</span>
          </button>
        </section>
      ) : (
        <>
          {/* KPI Strip */}
          {metrics && (
            <section aria-label="Key campaign performance indicators">
              <div className="grid grid-cols-2 md:grid-cols-3 xl:grid-cols-6 gap-px bg-slate-200 border border-slate-200 rounded-lg overflow-hidden">
                <div className="bg-white p-4">
                  <div className="text-xs text-slate-500">Sent</div>
                  <div className="mt-1.5 text-2xl font-bold font-mono tabular-nums text-slate-900">
                    {metrics.totalAttempted}
                  </div>
                  <div className="mt-0.5 text-xs text-slate-400">Total dispatched</div>
                </div>

                <div className="bg-white p-4">
                  <div className="text-xs text-slate-500">Delivered</div>
                  <div className="mt-1.5 text-2xl font-bold font-mono tabular-nums text-emerald-700">
                    {metrics.deliveredCount}
                  </div>
                  <div className="mt-0.5 text-xs font-mono tabular-nums text-slate-500">
                    {metrics.deliveryRate}% delivery rate
                  </div>
                </div>

                <div className="bg-white p-4">
                  <div className="text-xs text-slate-500">Bounced / Errors</div>
                  <div className="mt-1.5 text-2xl font-bold font-mono tabular-nums text-red-700">
                    {metrics.failedTotal}
                  </div>
                  <div className="mt-0.5 text-xs font-mono tabular-nums text-slate-500">
                    {metrics.bounceRate}% undelivered
                  </div>
                </div>

                <div className="bg-white p-4">
                  <div className="text-xs text-slate-500">Opened (Unique)</div>
                  <div className="mt-1.5 text-2xl font-bold font-mono tabular-nums text-[#0F6CBD]">
                    {metrics.uniqueOpens}
                  </div>
                  <div className="mt-0.5 text-xs font-mono tabular-nums text-slate-500">
                    {metrics.openRate}% open · {metrics.totalOpens} total
                  </div>
                </div>

                <div className="bg-white p-4">
                  <div className="text-xs text-slate-500">Clicked (CTR)</div>
                  <div className="mt-1.5 text-2xl font-bold font-mono tabular-nums text-slate-900">
                    {metrics.uniqueClicks}
                  </div>
                  <div className="mt-0.5 text-xs font-mono tabular-nums text-slate-500">
                    {metrics.clickRate}% CTR · {metrics.clickToOpenRate}% CTOR
                  </div>
                </div>

                <div className="bg-white p-4">
                  <div className="text-xs text-slate-500">Avg. 1st Open / Opt-out</div>
                  <div className="mt-1.5 text-2xl font-bold font-mono tabular-nums text-slate-900">
                    {metrics.avgTimeToFirstOpenMinutes !== null
                      ? `${metrics.avgTimeToFirstOpenMinutes}m`
                      : '—'}
                  </div>
                  <div className="mt-0.5 text-xs font-mono tabular-nums text-slate-500">
                    {metrics.unsubscribedCount} unsubscribed
                  </div>
                </div>
              </div>
            </section>
          )}

          {/* Engagement Funnel + Top Links */}
          {metrics && data && (
            <section className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
              <div className="lg:col-span-7 bg-white border border-slate-200 rounded-lg p-6 space-y-5">
                <div>
                  <h2 className="text-base font-semibold text-slate-900">
                    Delivery &amp; Engagement Funnel
                  </h2>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Breakdown from dispatched volume through confirmed opens, link clicks, and
                    bounces.
                  </p>
                </div>

                <div className="space-y-4">
                  {[
                    {
                      label: 'Delivered (No Bounce)',
                      count: metrics.deliveredCount,
                      pct: metrics.deliveryRate,
                      barClass: 'bg-emerald-600',
                    },
                    {
                      label: 'Opened / Read (Open Pixel)',
                      count: metrics.uniqueOpens,
                      pct: metrics.openRate,
                      barClass: 'bg-[#0F6CBD]',
                    },
                    {
                      label: 'Clicked a Link (CTR)',
                      count: metrics.uniqueClicks,
                      pct: metrics.clickRate,
                      barClass: 'bg-slate-800',
                    },
                    {
                      label: 'Bounced / Invalid Address',
                      count: metrics.failedTotal,
                      pct: metrics.bounceRate,
                      barClass: 'bg-red-600',
                    },
                    {
                      label: 'Unsubscribed (Opt-out)',
                      count: metrics.unsubscribedCount,
                      pct: metrics.unsubscribeRate,
                      barClass: 'bg-amber-600',
                    },
                  ].map((item) => (
                    <div key={item.label} className="space-y-1.5">
                      <div className="flex items-center justify-between text-xs">
                        <span className="font-medium text-slate-700">{item.label}</span>
                        <span className="font-mono tabular-nums text-slate-900">
                          <strong>{item.count}</strong> ({item.pct}%)
                        </span>
                      </div>
                      <div className="h-2 bg-slate-100 rounded-full overflow-hidden">
                        <div
                          className={`h-full rounded-full transition-all duration-300 ${item.barClass}`}
                          style={{
                            width: `${Math.min(100, Math.max(item.pct, item.count > 0 ? 3 : 0))}%`,
                          }}
                        />
                      </div>
                    </div>
                  ))}
                </div>
              </div>

              <div className="lg:col-span-5 bg-white border border-slate-200 rounded-lg p-6 space-y-5 flex flex-col justify-between">
                <div className="space-y-3">
                  <div>
                    <h2 className="text-base font-semibold text-slate-900">
                      Top Clicked Links
                    </h2>
                    <p className="text-xs text-slate-500 mt-0.5">
                      Links inside your Word document are tracked automatically on send.
                    </p>
                  </div>

                  {data.topLinks.length === 0 ? (
                    <div className="p-4 bg-slate-50 border border-slate-200 rounded-md text-xs text-slate-500">
                      No link clicks recorded yet. Click rankings will appear here as partners click
                      links inside your newsletter.
                    </div>
                  ) : (
                    <div className="divide-y divide-slate-100">
                      {data.topLinks.map((link) => (
                        <div
                          key={link.url}
                          className="py-2.5 flex items-center justify-between gap-3 text-xs"
                        >
                          <div className="flex items-center gap-1.5 min-w-0">
                            <ExternalLink className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                            <span className="font-mono text-slate-700 truncate" title={link.url}>
                              {link.url}
                            </span>
                          </div>
                          <span className="font-mono tabular-nums text-slate-900 whitespace-nowrap shrink-0">
                            <strong>{link.totalClicks}</strong> clicks ({link.uniqueClickers}{' '}
                            unique)
                          </span>
                        </div>
                      ))}
                    </div>
                  )}
                </div>

                <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-md text-xs text-slate-600 leading-relaxed">
                  <strong className="text-slate-900">Privacy &amp; tracking note:</strong> Tracking
                  links store only anonymous campaign and partner IDs (zero email, IP, or browser
                  data). Open rates may vary slightly when email clients block or pre-fetch images.
                </div>
              </div>
            </section>
          )}

          {/* Recipient Breakdown Table */}
          {data && (
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="p-4 bg-slate-50 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                <div className="inline-flex flex-wrap items-center gap-1 p-1 bg-slate-200/70 rounded-md">
                  {(
                    [
                      { id: 'all', label: `All (${data.recipients.length})` },
                      {
                        id: 'read',
                        label: `Opened (${data.recipients.filter((r) => r.openCount > 0).length})`,
                      },
                      {
                        id: 'unread',
                        label: `Unread (${
                          data.recipients.filter(
                            (r) =>
                              r.openCount === 0 && r.status !== 'Bounced' && r.status !== 'Error'
                          ).length
                        })`,
                      },
                      {
                        id: 'clicked',
                        label: `Clicked (${
                          data.recipients.filter((r) => r.clickCount > 0).length
                        })`,
                      },
                      {
                        id: 'bounced',
                        label: `Bounced / Error (${
                          data.recipients.filter(
                            (r) => r.status === 'Bounced' || r.status === 'Error'
                          ).length
                        })`,
                      },
                      {
                        id: 'unsubscribed',
                        label: `Opt-out (${
                          data.recipients.filter((r) => r.status === 'Unsubscribed').length
                        })`,
                      },
                    ] as const
                  ).map((tab) => (
                    <button
                      key={tab.id}
                      type="button"
                      onClick={() => setFilter(tab.id)}
                      className={`px-2.5 py-1.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                        filter === tab.id
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {tab.label}
                    </button>
                  ))}
                </div>

                <div className="relative w-full lg:w-72">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Search partner, email, or reason..."
                    className="w-full pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-300 rounded-md text-slate-900"
                  />
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-white text-slate-500 font-semibold">
                      <th className="py-2.5 px-4 font-mono">ID</th>
                      <th className="py-2.5 px-4">Partner / Email</th>
                      <th className="py-2.5 px-4">Delivery &amp; Diagnostics</th>
                      <th className="py-2.5 px-4 text-right">Opens</th>
                      <th className="py-2.5 px-4 font-mono">First Opened</th>
                      <th className="py-2.5 px-4 text-right">Clicks</th>
                      <th className="py-2.5 px-4 font-mono">Sent At</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredRecipients.length === 0 ? (
                      <tr>
                        <td colSpan={7} className="py-8 px-4 text-center text-slate-500">
                          No recipients match the current filter.
                        </td>
                      </tr>
                    ) : (
                      filteredRecipients.map((r) => (
                        <tr key={r.key} className="hover:bg-slate-50/80 transition-colors">
                          <td className="py-3 px-4 font-mono font-semibold text-slate-900 whitespace-nowrap">
                            {r.id}
                          </td>
                          <td className="py-3 px-4">
                            <div className="font-medium text-slate-900">{r.name}</div>
                            <div className="font-mono text-slate-500">{r.email}</div>
                          </td>
                          <td className="py-3 px-4 max-w-xs">
                            <div
                              className={
                                r.status === 'Bounced' || r.status === 'Error'
                                  ? 'text-red-700 font-semibold'
                                  : r.status === 'Unsubscribed'
                                  ? 'text-amber-700 font-semibold'
                                  : r.openCount > 0
                                  ? 'text-emerald-700 font-semibold'
                                  : 'text-slate-700 font-medium'
                              }
                            >
                              {r.status === 'Bounced'
                                ? 'Bounced (Undeliverable)'
                                : r.status === 'Error'
                                ? 'Send Error'
                                : r.status === 'Unsubscribed'
                                ? 'Unsubscribed'
                                : r.openCount > 0
                                ? 'Delivered · Opened'
                                : 'Delivered · Unread'}
                            </div>
                            {(r.bounceReason || r.errorReason) && (
                              <div className="text-red-600 mt-0.5 leading-snug">
                                {r.bounceReason || r.errorReason}
                              </div>
                            )}
                          </td>
                          <td className="py-3 px-4 text-right font-mono tabular-nums font-semibold text-slate-900">
                            {r.openCount}
                          </td>
                          <td className="py-3 px-4 font-mono tabular-nums text-slate-600 whitespace-nowrap">
                            {r.firstOpenedAt || '—'}
                          </td>
                          <td className="py-3 px-4 text-right font-mono tabular-nums font-semibold text-slate-900">
                            {r.clickCount}
                          </td>
                          <td className="py-3 px-4 font-mono tabular-nums text-slate-500 whitespace-nowrap">
                            {r.sentAt}
                          </td>
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>
            </section>
          )}

          {/* Live Interaction Timeline */}
          {data && data.recentEvents.length > 0 && (
            <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
              <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
                <h2 className="text-sm font-semibold text-slate-900">
                  Recent Interaction Activity (Zero-PII)
                </h2>
                <span className="text-xs text-slate-500 font-mono tabular-nums">
                  {data.recentEvents.length} event(s)
                </span>
              </div>
              <div className="overflow-x-auto max-h-60 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="sticky top-0 bg-white border-b border-slate-200 text-slate-500">
                    <tr>
                      <th className="py-2 px-4 font-mono">Timestamp</th>
                      <th className="py-2 px-4 font-mono">Campaign</th>
                      <th className="py-2 px-4 font-mono">Partner ID</th>
                      <th className="py-2 px-4 font-mono">Event</th>
                      <th className="py-2 px-4">Detail</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {data.recentEvents.map((ev) => (
                      <tr key={ev.id} className="hover:bg-slate-50">
                        <td className="py-2 px-4 font-mono tabular-nums text-slate-500 whitespace-nowrap">
                          {ev.timestamp}
                        </td>
                        <td className="py-2 px-4 font-mono text-slate-800 whitespace-nowrap">
                          {ev.campaign}
                        </td>
                        <td className="py-2 px-4 font-mono font-semibold text-slate-900 whitespace-nowrap">
                          {ev.contactId}
                        </td>
                        <td className="py-2 px-4 font-mono font-semibold whitespace-nowrap">
                          <span
                            className={
                              ev.event === 'open'
                                ? 'text-emerald-700'
                                : ev.event === 'click'
                                ? 'text-[#0F6CBD]'
                                : 'text-red-700'
                            }
                          >
                            {ev.event}
                          </span>
                        </td>
                        <td className="py-2 px-4 font-mono text-slate-600 break-all">
                          {ev.detail || '—'}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          )}
        </>
      )}
    </div>
  );
}
