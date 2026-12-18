import {
  AlertCircle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  FileText,
  LogOut,
  Mail,
  Paperclip,
  Plus,
  RotateCcw,
  Send,
  Trash2,
  Upload,
} from 'lucide-react';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { formatTimestamp, renderEmailForContact } from '../data/initialWorkbook';
import {
  CampaignConfig,
  ContactRow,
  ContactStatus,
  NavSectionId,
  WordTemplateMeta,
} from '../types/m365';
import { ExcelImportResult, parsePartnerExcelFile } from '../utils/importExcel';
import {
  exportSampleWordTemplateDocx,
  parseWordDocxFile,
} from '../utils/wordTemplate';

interface MicrosoftAuthStatus {
  connected: boolean;
  configured: boolean;
  user: { displayName: string; mail: string } | null;
  redirectUri: string;
}

interface DeliveryItemResult {
  id: string;
  email: string;
  status: 'Sent' | 'Error';
  error?: string;
}

interface PartnerDispatchSectionProps {
  contacts: ContactRow[];
  config: CampaignConfig;
  wordTemplate: WordTemplateMeta | null;
  excelSourceName: string | null;
  onImportExcelResult: (result: ExcelImportResult) => void;
  onApplyWordTemplate: (emailHtml: string, meta: WordTemplateMeta) => void;
  onUpdateConfig: (next: CampaignConfig) => void;
  onAddContact: (name: string, email: string) => void;
  onUpdateContactStatus: (id: string, status: ContactStatus) => void;
  onDeleteContact: (id: string) => void;
  onResetAllPending: () => void;
  onClearContacts: () => void;
  onClearWordTemplate: () => void;
  onApplyDirectSendResults: (
    results: { id: string; status: ContactStatus; timestamp: string }[]
  ) => void;
  onNavigate: (section: NavSectionId) => void;
}

export function PartnerDispatchSection({
  contacts,
  config,
  wordTemplate,
  excelSourceName,
  onImportExcelResult,
  onApplyWordTemplate,
  onUpdateConfig,
  onAddContact,
  onUpdateContactStatus,
  onDeleteContact,
  onResetAllPending,
  onClearContacts,
  onClearWordTemplate,
  onApplyDirectSendResults,
  onNavigate,
}: PartnerDispatchSectionProps) {
  const excelInputRef = useRef<HTMLInputElement | null>(null);
  const wordInputRef = useRef<HTMLInputElement | null>(null);
  const popupRef = useRef<Window | null>(null);
  const pollTimerRef = useRef<number | null>(null);

  const [authStatus, setAuthStatus] = useState<MicrosoftAuthStatus>({
    connected: false,
    configured: false,
    user: null,
    redirectUri:
      typeof window !== 'undefined' ? `${window.location.origin}/auth/callback` : '/auth/callback',
  });
  const [authLoading, setAuthLoading] = useState<boolean>(true);
  const [connecting, setConnecting] = useState<boolean>(false);
  const [authError, setAuthError] = useState<string>('');

  const [excelError, setExcelError] = useState<string>('');
  const [excelNotice, setExcelNotice] = useState<string>('');
  const [wordError, setWordError] = useState<string>('');
  const [enableLiveTracking, setEnableLiveTracking] = useState<boolean>(true);
  const [attachOriginalDocx, setAttachOriginalDocx] = useState<boolean>(false);
  const [previewContactId, setPreviewContactId] = useState<string>(
    contacts[0]?.ID_Contato || ''
  );

  // Quick inline add partner
  const [newPartnerName, setNewPartnerName] = useState<string>('');
  const [newPartnerEmail, setNewPartnerEmail] = useState<string>('');

  // Direct send states
  const [testEmail, setTestEmail] = useState<string>('');
  const [sendingTest, setSendingTest] = useState<boolean>(false);
  const [sendingBatch, setSendingBatch] = useState<boolean>(false);
  const [deliveryFeedback, setDeliveryFeedback] = useState<{
    ok: boolean;
    message: string;
    sender?: string;
    items?: DeliveryItemResult[];
  } | null>(null);

  const stopPolling = useCallback(() => {
    if (pollTimerRef.current !== null) {
      window.clearInterval(pollTimerRef.current);
      pollTimerRef.current = null;
    }
  }, []);

  const refreshAuthStatus = useCallback(async () => {
    try {
      const resp = await fetch('/api/auth/status', { credentials: 'include' });
      if (resp.ok) {
        const data = (await resp.json()) as MicrosoftAuthStatus;
        setAuthStatus(data);
        if (data.user?.mail) {
          setTestEmail((prev) => prev || data.user!.mail);
        }
      }
    } catch {
      // Ignore transient status fetch errors
    } finally {
      setAuthLoading(false);
    }
  }, []);

  useEffect(() => {
    refreshAuthStatus();
  }, [refreshAuthStatus]);

  useEffect(() => {
    const handleMessage = (event: MessageEvent) => {
      if (event.origin !== window.location.origin) return;
      if (!popupRef.current || event.source !== popupRef.current) return;

      if (event.data?.type === 'OAUTH_AUTH_SUCCESS') {
        stopPolling();
        popupRef.current = null;
        setConnecting(false);
        setAuthError('');
        refreshAuthStatus();
      } else if (event.data?.type === 'OAUTH_AUTH_ERROR') {
        stopPolling();
        popupRef.current = null;
        setConnecting(false);
        setAuthError(
          typeof event.data.error === 'string'
            ? event.data.error
            : 'Unable to connect your Microsoft 365 account.'
        );
      }
    };

    window.addEventListener('message', handleMessage);
    return () => {
      window.removeEventListener('message', handleMessage);
      stopPolling();
    };
  }, [refreshAuthStatus, stopPolling]);

  const handleConnectMicrosoft = async () => {
    setAuthError('');
    setConnecting(true);
    try {
      const resp = await fetch('/api/auth/url', { credentials: 'include' });
      const data = (await resp.json()) as { url?: string; error?: string };
      if (!resp.ok || !data.url) {
        throw new Error(data.error || 'Failed to start Microsoft 365 sign-in.');
      }

      const popup = window.open(data.url, 'ms_oauth_popup', 'width=600,height=720');
      if (!popup) {
        setConnecting(false);
        setAuthError(
          'Your browser blocked the sign-in popup. Please allow popups for this site and try again.'
        );
        return;
      }

      popupRef.current = popup;
      stopPolling();
      pollTimerRef.current = window.setInterval(async () => {
        if (!popup.closed) return;
        stopPolling();
        popupRef.current = null;
        setConnecting(false);
        await refreshAuthStatus();
      }, 500);
    } catch (err) {
      setConnecting(false);
      setAuthError(
        err instanceof Error ? err.message : 'Unable to connect Microsoft 365 account.'
      );
    }
  };

  const handleDisconnectMicrosoft = async () => {
    try {
      await fetch('/api/auth/logout', {
        method: 'POST',
        credentials: 'include',
      });
    } finally {
      setAuthStatus((prev) => ({ ...prev, connected: false, user: null }));
    }
  };

  const pendingContacts = useMemo(
    () => contacts.filter((c) => c.Status === 'Pending'),
    [contacts]
  );

  const hasUploadedDocument = Boolean(wordTemplate && config.Corpo_HTML.trim());

  const previewContact =
    contacts.find((c) => c.ID_Contato === previewContactId) || contacts[0] || null;

  const renderedPreview = useMemo(() => {
    if (!hasUploadedDocument) return null;
    if (previewContact) {
      return renderEmailForContact(config, previewContact);
    }
    return {
      subject: config.Assunto || '',
      bodyHtml: config.Corpo_HTML,
    };
  }, [config, hasUploadedDocument, previewContact]);

  const handleExcelFile = async (file: File | undefined) => {
    if (!file) return;
    setExcelError('');
    setExcelNotice('');
    try {
      const result = await parsePartnerExcelFile(file);
      onImportExcelResult(result);
      setPreviewContactId(result.contacts[0]?.ID_Contato || '');
      const pendingCount = result.contacts.filter((c) => c.Status === 'Pending').length;
      setExcelNotice(
        `Imported ${result.contacts.length} partner(s) from sheet "${result.sheetUsed}" (${pendingCount} pending send).`
      );
    } catch (err) {
      setExcelError(
        err instanceof Error
          ? err.message
          : 'Unable to read the Excel file. Please upload a valid .xlsx, .xls, or .csv file.'
      );
    } finally {
      if (excelInputRef.current) excelInputRef.current.value = '';
    }
  };

  const handleWordFile = async (file: File | undefined) => {
    if (!file) return;
    setWordError('');
    try {
      const { emailHtml, meta } = await parseWordDocxFile(file, false);
      onApplyWordTemplate(emailHtml, meta);
    } catch (err) {
      setWordError(
        err instanceof Error
          ? err.message
          : 'Unable to process the Word (.docx) document.'
      );
    } finally {
      if (wordInputRef.current) wordInputRef.current.value = '';
    }
  };

  const handleAddInlinePartner = (e: React.FormEvent) => {
    e.preventDefault();
    if (!newPartnerName.trim() || !newPartnerEmail.trim() || !newPartnerEmail.includes('@')) {
      return;
    }
    onAddContact(newPartnerName.trim(), newPartnerEmail.trim());
    setNewPartnerName('');
    setNewPartnerEmail('');
  };

  const buildAttachmentPayload = () => {
    if (!attachOriginalDocx || !wordTemplate?.rawDocxBase64) return null;
    return {
      fileName: wordTemplate.fileName,
      contentType:
        'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      contentBytesBase64: wordTemplate.rawDocxBase64,
    };
  };

  const handleDirectSendTest = async () => {
    setDeliveryFeedback(null);
    const trimmedEmail = testEmail.trim();
    if (!trimmedEmail || !trimmedEmail.includes('@')) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please enter a valid email address for the test send.',
      });
      return;
    }

    if (!authStatus.connected) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please connect your Outlook account above before sending a test email.',
      });
      return;
    }

    if (!hasUploadedDocument) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please upload a Word (.docx) newsletter document before sending a test email.',
      });
      return;
    }

    if (!config.Assunto.trim()) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please enter an email subject before sending.',
      });
      return;
    }

    setSendingTest(true);
    try {
      const selfContact: ContactRow = {
        ID_Contato: 'TEST',
        Nome: authStatus.user?.displayName || trimmedEmail.split('@')[0] || 'Partner',
        Email: trimmedEmail,
        Status: 'Pending',
        Data_Envio: '',
      };
      const rendered = renderEmailForContact(config, selfContact);

      const resp = await fetch('/api/mail/send', {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          campaign: config.Campanha || 'CAMPAIGN',
          enableTracking: enableLiveTracking,
          recipients: [
            {
              id: 'TEST',
              name: selfContact.Nome,
              email: trimmedEmail,
              subject: `[TEST] ${rendered.subject}`,
              htmlBody: rendered.bodyHtml,
            },
          ],
          attachment: buildAttachmentPayload(),
          saveToSentItems: true,
        }),
      });

      const data = (await resp.json()) as {
        sentCount?: number;
        errorCount?: number;
        sender?: string;
        results?: DeliveryItemResult[];
        error?: string;
      };

      if (!resp.ok) {
        throw new Error(data.error || `Send failed (HTTP ${resp.status}).`);
      }

      const ok = (data.sentCount || 0) > 0;
      setDeliveryFeedback({
        ok,
        sender: data.sender,
        items: data.results,
        message: ok
          ? `Test email sent via Outlook to ${trimmedEmail}. Check your inbox and Sent Items.`
          : `Outlook could not deliver to ${trimmedEmail}. See details below.`,
      });
    } catch (err) {
      setDeliveryFeedback({
        ok: false,
        message:
          err instanceof Error ? err.message : 'Error sending test email via Outlook.',
      });
    } finally {
      setSendingTest(false);
    }
  };

  const handleDirectSendToPartners = async () => {
    setDeliveryFeedback(null);

    if (!authStatus.connected) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please connect your Outlook account above before sending to partners.',
      });
      return;
    }

    if (!hasUploadedDocument) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please upload a Word (.docx) newsletter document before sending.',
      });
      return;
    }

    if (!config.Assunto.trim()) {
      setDeliveryFeedback({
        ok: false,
        message: 'Please enter an email subject before sending.',
      });
      return;
    }

    if (pendingContacts.length === 0) {
      setDeliveryFeedback({
        ok: false,
        message: 'There are no partners with "Pending" status in the queue.',
      });
      return;
    }

    setSendingBatch(true);
    try {
      const recipientsPayload = pendingContacts.map((contact) => {
        const rendered = renderEmailForContact(config, contact);
        return {
          id: contact.ID_Contato,
          name: contact.Nome,
          email: contact.Email,
          subject: rendered.subject,
          htmlBody: rendered.bodyHtml,
        };
      });

      const resp = await fetch('/api/mail/send', {
        method: 'POST',
        credentials: 'include',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          campaign: config.Campanha || 'CAMPAIGN',
          enableTracking: enableLiveTracking,
          recipients: recipientsPayload,
          attachment: buildAttachmentPayload(),
          saveToSentItems: true,
        }),
      });

      const data = (await resp.json()) as {
        sentCount?: number;
        errorCount?: number;
        sender?: string;
        results?: DeliveryItemResult[];
        error?: string;
      };

      if (!resp.ok) {
        throw new Error(data.error || `Batch send failed (HTTP ${resp.status}).`);
      }

      const timestamp = formatTimestamp();
      if (data.results?.length) {
        onApplyDirectSendResults(
          data.results.map((item) => ({
            id: item.id,
            status: item.status,
            timestamp,
          }))
        );
      }

      setDeliveryFeedback({
        ok: (data.errorCount || 0) === 0,
        sender: data.sender,
        items: data.results,
        message: `Direct Outlook dispatch complete: ${data.sentCount || 0} sent, ${data.errorCount || 0} failed.`,
      });
    } catch (err) {
      setDeliveryFeedback({
        ok: false,
        message:
          err instanceof Error ? err.message : 'Error sending newsletter via Outlook.',
      });
    } finally {
      setSendingBatch(false);
    }
  };

  return (
    <div className="space-y-8">
      {/* Header */}
      <section className="flex flex-col lg:flex-row lg:items-end justify-between gap-4 pb-6 border-b border-slate-200">
        <div className="space-y-1.5 max-w-3xl">
          <p className="text-xs font-medium text-slate-500">
            Excel Partner List · Word (.docx) Newsletter · Direct Outlook Delivery · Zero-PII Tracking
          </p>
          <h1 className="text-2xl font-bold tracking-tight text-slate-900">
            Send Newsletter to Partners
          </h1>
          <p className="text-sm text-slate-600 leading-relaxed">
            Connect your Microsoft Outlook account, upload your partner Excel sheet and formatted
            Word (<code className="text-slate-800">.docx</code>) newsletter, and send directly in
            one click with automatic open, click, and bounce tracking.
          </p>
        </div>

        <div className="flex items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={() => exportSampleWordTemplateDocx(config)}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Download Word Template (.docx)</span>
          </button>
        </div>
      </section>

      {/* Microsoft 365 Outlook Connection Card */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-3">
        <div className="flex flex-col md:flex-row md:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <Mail className="w-5 h-5 text-[#0F6CBD] shrink-0 mt-0.5" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Microsoft Outlook Connection
              </h2>
              {authLoading ? (
                <p className="text-xs text-slate-500 mt-0.5">
                  Checking Microsoft account connection...
                </p>
              ) : authStatus.connected && authStatus.user ? (
                <p className="text-xs text-emerald-700 font-medium mt-0.5">
                  Connected as {authStatus.user.displayName} (
                  <span className="font-mono">{authStatus.user.mail}</span>) — ready to send
                  directly.
                </p>
              ) : (
                <p className="text-xs text-slate-600 mt-0.5">
                  Sign in with your Microsoft Outlook account to send partner newsletters directly
                  and scan your inbox for bounced emails.
                </p>
              )}
            </div>
          </div>

          <div className="flex items-center gap-2.5 shrink-0">
            {authStatus.connected ? (
              <button
                type="button"
                onClick={handleDisconnectMicrosoft}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <LogOut className="w-3.5 h-3.5" />
                <span>Disconnect</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={handleConnectMicrosoft}
                disabled={connecting}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-[#0F6CBD] hover:bg-[#115EA3] disabled:bg-slate-400 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Mail className="w-3.5 h-3.5" />
                <span>{connecting ? 'Waiting for Microsoft sign-in...' : 'Connect Outlook Account'}</span>
              </button>
            )}
          </div>
        </div>

        {!authLoading && !authStatus.configured && (
          <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-md text-xs text-slate-700 leading-relaxed">
            <strong className="text-slate-900">One-time Azure setup required:</strong> Register the
            Redirect URI{' '}
            <code className="font-mono text-slate-900 break-all">{authStatus.redirectUri}</code>{' '}
            with delegated <code className="font-mono">Mail.Send</code>,{' '}
            <code className="font-mono">Mail.Read</code>, and{' '}
            <code className="font-mono">User.Read</code> permissions, then add{' '}
            <code className="font-mono">MICROSOFT_CLIENT_ID</code> and{' '}
            <code className="font-mono">MICROSOFT_CLIENT_SECRET</code> in{' '}
            <strong>Settings &gt; Secrets</strong>.
          </div>
        )}

        {authError && (
          <div className="flex items-start gap-2 text-xs text-red-800 bg-red-50 border border-red-200 rounded-md p-3">
            <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
            <span>{authError}</span>
          </div>
        )}
      </section>

      {/* Two-Column Upload Cards */}
      <section className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
        {/* Upload 1: Excel Partner Table */}
        <div className="bg-white border border-slate-200 rounded-lg p-6 flex flex-col justify-between space-y-5">
          <div className="space-y-4">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  01. Upload Partner Table (Excel)
                </h2>
                <p className="text-xs text-slate-600 mt-0.5">
                  Supports <code className="text-slate-800">.xlsx</code>,{' '}
                  <code className="text-slate-800">.xls</code>, or{' '}
                  <code className="text-slate-800">.csv</code> with Partner/Name and Email columns.
                  Anonymous tracking IDs (<code className="text-slate-800">P001</code>...) are
                  assigned automatically.
                </p>
              </div>
              <FileSpreadsheet className="w-5 h-5 text-emerald-700 shrink-0" />
            </div>

            <div
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                handleExcelFile(e.dataTransfer.files?.[0]);
              }}
              className="border border-dashed border-slate-300 hover:border-[#0F6CBD] rounded-lg p-5 bg-slate-50/70 transition-colors text-center space-y-3"
            >
              <input
                ref={excelInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={(e) => handleExcelFile(e.target.files?.[0])}
                className="hidden"
              />
              <div className="text-xs text-slate-600">
                Drag and drop your Excel partner file here, or browse from your computer
              </div>
              <button
                type="button"
                onClick={() => excelInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-slate-900 bg-white hover:bg-slate-100 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Select Excel File (.xlsx / .csv)</span>
              </button>
              {excelSourceName && (
                <div className="text-xs text-emerald-700 font-medium">
                  Active file: <span className="font-mono">{excelSourceName}</span>
                </div>
              )}
            </div>

            {excelNotice && (
              <div className="flex items-start gap-2 text-xs text-emerald-800 bg-emerald-50 border border-emerald-200 rounded-md p-3">
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                <span>{excelNotice}</span>
              </div>
            )}

            {excelError && (
              <div className="flex items-start gap-2 text-xs text-red-800 bg-red-50 border border-red-200 rounded-md p-3">
                <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                <span>{excelError}</span>
              </div>
            )}
          </div>

          <div className="pt-4 border-t border-slate-100 flex items-center justify-between text-xs text-slate-500">
            <span>
              Total loaded:{' '}
              <strong className="font-mono tabular-nums text-slate-900">{contacts.length}</strong>{' '}
              partners
            </span>
            <span>
              Ready to send:{' '}
              <strong className="font-mono tabular-nums text-amber-700">
                {pendingContacts.length} Pending
              </strong>
            </span>
          </div>
        </div>

        {/* Upload 2: Word (.docx) Newsletter */}
        <div className="bg-white border border-slate-200 rounded-lg p-6 flex flex-col justify-between space-y-5">
          <div className="space-y-4">
            <div className="flex items-start justify-between gap-3">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  02. Upload Newsletter (Word .docx)
                </h2>
                <p className="text-xs text-slate-600 mt-0.5">
                  Upload your formatted Microsoft Word document. Images, tables, headings, and links
                  are automatically formatted for Outlook, Gmail, and Apple Mail.
                </p>
              </div>
              <FileText className="w-5 h-5 text-[#0F6CBD] shrink-0" />
            </div>

            <div
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                handleWordFile(e.dataTransfer.files?.[0]);
              }}
              className="border border-dashed border-slate-300 hover:border-[#0F6CBD] rounded-lg p-5 bg-slate-50/70 transition-colors text-center space-y-3"
            >
              <input
                ref={wordInputRef}
                type="file"
                accept=".docx"
                onChange={(e) => handleWordFile(e.target.files?.[0])}
                className="hidden"
              />
              <div className="text-xs text-slate-600">
                Drag and drop your Word (.docx) newsletter here, or browse
              </div>
              <button
                type="button"
                onClick={() => wordInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-slate-900 bg-white hover:bg-slate-100 border border-slate-300 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                <span>Select Word Document (.docx)</span>
              </button>
              {wordTemplate && (
                <div className="flex items-center justify-center gap-3 text-xs">
                  <span className="text-[#0F6CBD] font-medium">
                    Active Word file: <span className="font-mono">{wordTemplate.fileName}</span>{' '}
                    <span className="text-slate-400">· {wordTemplate.uploadedAt}</span>
                  </span>
                  <button
                    type="button"
                    onClick={() => {
                      setAttachOriginalDocx(false);
                      onClearWordTemplate();
                    }}
                    className="text-slate-500 hover:text-red-600 underline cursor-pointer"
                  >
                    Clear
                  </button>
                </div>
              )}
            </div>

            {wordError && (
              <div className="flex items-start gap-2 text-xs text-red-800 bg-red-50 border border-red-200 rounded-md p-3">
                <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                <span>{wordError}</span>
              </div>
            )}
          </div>

          <div className="pt-4 border-t border-slate-100 space-y-2 text-xs text-slate-600">
            <label className="flex items-center gap-2 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={attachOriginalDocx}
                disabled={!wordTemplate?.rawDocxBase64}
                onChange={(e) => setAttachOriginalDocx(e.target.checked)}
                className="rounded border-slate-300 text-[#0F6CBD]"
              />
              <Paperclip className="w-3.5 h-3.5 text-slate-500 shrink-0" />
              <span>
                Also attach the original Word (<code className="font-mono">.docx</code>) file to
                each email
              </span>
            </label>
          </div>
        </div>
      </section>

      {/* Step 03: Configure & Send + Live Preview & Partner Queue */}
      <section className="grid grid-cols-1 xl:grid-cols-12 gap-6 items-start">
        <div className="xl:col-span-5 bg-white border border-slate-200 rounded-lg p-6 space-y-5">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              03. Configure &amp; Send via Outlook
            </h2>
            <p className="text-xs text-slate-600 mt-0.5">
              Set the campaign code and subject, run an optional test to yourself, or send directly
              to all pending partners.
            </p>
          </div>

          <div className="space-y-3.5">
            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Campaign Code
              </label>
              <input
                type="text"
                value={config.Campanha}
                onChange={(e) => onUpdateConfig({ ...config, Campanha: e.target.value })}
                placeholder="e.g. PARTNERS-2026-Q4"
                className="w-full px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400"
              />
            </div>

            <div>
              <label className="block text-xs font-semibold text-slate-700 mb-1">
                Email Subject (supports <code className="font-mono">{'{{Name}}'}</code>)
              </label>
              <input
                type="text"
                value={config.Assunto}
                onChange={(e) => onUpdateConfig({ ...config, Assunto: e.target.value })}
                placeholder="e.g. {{Name}}, Partner Newsletter Update"
                className="w-full px-3 py-2 text-xs bg-white border border-slate-300 rounded-md text-slate-900 placeholder:text-slate-400"
              />
            </div>

            <label className="flex items-start gap-2.5 pt-1 text-xs text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={enableLiveTracking}
                onChange={(e) => setEnableLiveTracking(e.target.checked)}
                className="mt-0.5 rounded border-slate-300 text-[#0F6CBD]"
              />
              <span>
                Track opens and link clicks in the Analytics Dashboard (zero PII — no email, IP, or
                browser metadata stored in tracking links)
              </span>
            </label>
          </div>

          {/* Self Test */}
          <div className="pt-4 border-t border-slate-100 space-y-2.5">
            <label className="block text-xs font-semibold text-slate-700">
              Send Test Email to Yourself
            </label>
            <div className="flex flex-col sm:flex-row gap-2">
              <input
                type="email"
                value={testEmail}
                onChange={(e) => setTestEmail(e.target.value)}
                placeholder="you@company.com"
                className="flex-1 px-3 py-2 text-xs font-mono bg-white border border-slate-300 rounded-md text-slate-900"
              />
              <button
                type="button"
                onClick={handleDirectSendTest}
                disabled={sendingTest || sendingBatch}
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2 text-xs font-medium text-slate-900 bg-white hover:bg-slate-50 border border-slate-300 disabled:opacity-50 rounded-md transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Mail className="w-3.5 h-3.5" />
                <span>{sendingTest ? 'Sending test...' : 'Send Test'}</span>
              </button>
            </div>
          </div>

          {/* Primary Send to Partners Button */}
          <div className="pt-2 space-y-3">
            <button
              type="button"
              onClick={handleDirectSendToPartners}
              disabled={
                sendingBatch || sendingTest || pendingContacts.length === 0 || !hasUploadedDocument
              }
              className="w-full inline-flex items-center justify-center gap-2 px-4 py-3 text-sm font-semibold text-white bg-[#0F6CBD] hover:bg-[#115EA3] disabled:bg-slate-300 disabled:cursor-not-allowed rounded-md transition-colors cursor-pointer"
            >
              <Send className="w-4 h-4" />
              <span>
                {sendingBatch
                  ? 'Sending via Outlook...'
                  : `Send Newsletter to Partners (${pendingContacts.length})`}
              </span>
            </button>

            {deliveryFeedback && (
              <div
                className={`p-3.5 rounded-md border text-xs space-y-2 ${
                  deliveryFeedback.ok
                    ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                    : 'bg-red-50 border-red-200 text-red-900'
                }`}
              >
                <div className="font-semibold flex items-start gap-1.5">
                  {deliveryFeedback.ok ? (
                    <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                  ) : (
                    <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
                  )}
                  <span>{deliveryFeedback.message}</span>
                </div>

                {deliveryFeedback.sender && (
                  <div className="text-xs opacity-90">
                    Sent from: <span className="font-mono">{deliveryFeedback.sender}</span>
                  </div>
                )}

                {deliveryFeedback.items && deliveryFeedback.items.length > 0 && (
                  <div className="pt-1.5 border-t border-black/10 space-y-1 max-h-36 overflow-y-auto font-mono">
                    {deliveryFeedback.items.map((item) => (
                      <div key={`${item.id}-${item.email}`} className="flex justify-between gap-2">
                        <span className="truncate">{item.email}</span>
                        <span className="shrink-0 font-semibold">
                          {item.status === 'Sent' ? 'Sent' : `Error: ${item.error || 'Failed'}`}
                        </span>
                      </div>
                    ))}
                  </div>
                )}

                <div className="pt-1.5">
                  <button
                    type="button"
                    onClick={() => onNavigate('dashboard')}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-slate-900 bg-white border border-slate-300 hover:bg-slate-50 rounded transition-colors cursor-pointer"
                  >
                    <span>Open Analytics Dashboard</span>
                  </button>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* Right: Live Email Preview + Partner Queue */}
        <div className="xl:col-span-7 space-y-6">
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-5 py-3.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  Newsletter Preview
                </h3>
                <p className="text-xs text-slate-500">
                  {hasUploadedDocument
                    ? 'Preview rendered from your uploaded Word document'
                    : 'Upload your Word (.docx) document to preview the email layout'}
                </p>
              </div>
              {hasUploadedDocument && contacts.length > 0 && (
                <select
                  aria-label="Select partner for preview"
                  value={previewContact?.ID_Contato || ''}
                  onChange={(e) => setPreviewContactId(e.target.value)}
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-md text-slate-800"
                >
                  {contacts.map((c) => (
                    <option key={c.ID_Contato} value={c.ID_Contato}>
                      {c.Nome} ({c.Status})
                    </option>
                  ))}
                </select>
              )}
            </div>

            {hasUploadedDocument && renderedPreview ? (
              <div className="p-5 space-y-3">
                {(previewContact || renderedPreview.subject || (attachOriginalDocx && wordTemplate)) && (
                  <div className="text-xs text-slate-600 flex flex-wrap gap-x-4 gap-y-1">
                    {previewContact && (
                      <span>
                        <span className="text-slate-400">To:</span>{' '}
                        <span className="font-mono text-slate-800">{previewContact.Email}</span>
                      </span>
                    )}
                    {renderedPreview.subject && (
                      <span>
                        <span className="text-slate-400">Subject:</span>{' '}
                        <strong className="text-slate-900">{renderedPreview.subject}</strong>
                      </span>
                    )}
                    {attachOriginalDocx && wordTemplate && (
                      <span>
                        <span className="text-slate-400">Attachment:</span>{' '}
                        <span className="font-mono text-slate-800">{wordTemplate.fileName}</span>
                      </span>
                    )}
                  </div>
                )}
                <iframe
                  title="Newsletter email preview"
                  sandbox=""
                  srcDoc={renderedPreview.bodyHtml}
                  className="w-full min-h-[340px] bg-white border border-slate-200 rounded-md"
                />
              </div>
            ) : (
              <div className="px-6 py-14 text-center space-y-2">
                <FileText className="w-7 h-7 text-slate-300 mx-auto" />
                <p className="text-sm font-medium text-slate-700">
                  No newsletter document uploaded
                </p>
                <p className="text-xs text-slate-500 max-w-md mx-auto">
                  Upload a formatted Word (<code className="font-mono">.docx</code>) file in Step
                  02 to preview your newsletter here before sending.
                </p>
              </div>
            )}
          </div>

          {/* Simplified Partner Queue */}
          <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
            <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex items-center gap-3">
                <span className="font-semibold text-slate-900">
                  Partner Queue ({contacts.length})
                </span>
                {contacts.length > 0 && (
                  <span className="text-slate-500 font-mono tabular-nums">
                    {pendingContacts.length} Pending ·{' '}
                    {contacts.filter((c) => c.Status === 'Sent').length} Sent
                  </span>
                )}
              </div>

              {contacts.length > 0 && (
                <div className="flex items-center gap-3">
                  {contacts.some((c) => c.Status !== 'Pending') && (
                    <button
                      type="button"
                      onClick={onResetAllPending}
                      className="inline-flex items-center gap-1 text-slate-600 hover:text-[#0F6CBD] font-medium cursor-pointer"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      <span>Mark all Pending</span>
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => {
                      setExcelNotice('');
                      setPreviewContactId('');
                      onClearContacts();
                    }}
                    className="text-slate-500 hover:text-red-600 font-medium cursor-pointer"
                  >
                    Clear list
                  </button>
                </div>
              )}
            </div>

            {contacts.length > 0 ? (
              <div className="overflow-x-auto max-h-64 overflow-y-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="sticky top-0 bg-white border-b border-slate-200 text-slate-500">
                    <tr>
                      <th className="py-2 px-4">Partner Name</th>
                      <th className="py-2 px-4">Email</th>
                      <th className="py-2 px-4">Status</th>
                      <th className="py-2 px-4 text-right">Remove</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {contacts.map((c) => (
                      <tr key={c.ID_Contato} className="hover:bg-slate-50">
                        <td className="py-2 px-4 text-slate-900">{c.Nome}</td>
                        <td className="py-2 px-4 font-mono text-slate-600">{c.Email}</td>
                        <td className="py-2 px-4">
                          <select
                            aria-label={`Status for ${c.Nome}`}
                            value={c.Status}
                            onChange={(e) =>
                              onUpdateContactStatus(c.ID_Contato, e.target.value as ContactStatus)
                            }
                            className={`text-xs bg-transparent border border-slate-200 rounded px-1.5 py-0.5 font-medium cursor-pointer ${
                              c.Status === 'Pending'
                                ? 'text-amber-700'
                                : c.Status === 'Sent'
                                ? 'text-emerald-700'
                                : c.Status === 'Error'
                                ? 'text-red-700'
                                : 'text-slate-500'
                            }`}
                          >
                            <option value="Pending">Pending</option>
                            <option value="Sent">Sent</option>
                            <option value="Error">Error</option>
                            <option value="Unsubscribed">Unsubscribed</option>
                          </select>
                        </td>
                        <td className="py-2 px-4 text-right">
                          <button
                            type="button"
                            onClick={() => onDeleteContact(c.ID_Contato)}
                            aria-label={`Remove ${c.Nome}`}
                            className="p-1 text-slate-400 hover:text-red-600 rounded transition-colors cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : (
              <div className="px-6 py-8 text-center space-y-1">
                <p className="text-xs font-medium text-slate-700">No partners loaded</p>
                <p className="text-xs text-slate-500">
                  Upload your Excel partner table in Step 01 or add a recipient below.
                </p>
              </div>
            )}

            <form
              onSubmit={handleAddInlinePartner}
              className="p-3 bg-slate-50 border-t border-slate-200 flex flex-col sm:flex-row items-stretch sm:items-center gap-2"
            >
              <input
                type="text"
                value={newPartnerName}
                onChange={(e) => setNewPartnerName(e.target.value)}
                placeholder="Partner name"
                className="flex-1 px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded text-slate-900 placeholder:text-slate-400"
              />
              <input
                type="email"
                value={newPartnerEmail}
                onChange={(e) => setNewPartnerEmail(e.target.value)}
                placeholder="partner@company.com"
                className="flex-1 px-2.5 py-1.5 text-xs font-mono bg-white border border-slate-300 rounded text-slate-900 placeholder:text-slate-400"
              />
              <button
                type="submit"
                className="inline-flex items-center justify-center gap-1 px-3 py-1.5 text-xs font-medium text-white bg-slate-900 hover:bg-slate-800 rounded transition-colors whitespace-nowrap shrink-0 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Add Partner</span>
              </button>
            </form>
          </div>
        </div>
      </section>
    </div>
  );
}
