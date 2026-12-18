export type ContactStatus = 'Pending' | 'Sent' | 'Error' | 'Unsubscribed';

export interface ContactRow {
  ID_Contato: string;
  Nome: string;
  Email: string;
  Status: ContactStatus;
  Data_Envio: string;
}

export interface CampaignConfig {
  Campanha: string;
  Assunto: string;
  Link_Destino: string;
  Texto_Link: string;
  Corpo_HTML: string;
}

export type NavSectionId = 'dispatch' | 'dashboard';

export interface AnalyticsRecipientRow {
  key: string;
  id: string;
  campaign: string;
  name: string;
  email: string;
  status: 'Sent' | 'Bounced' | 'Error' | 'Unsubscribed';
  sentAt: string;
  errorReason?: string;
  bounceReason?: string;
  bouncedAt?: string;
  firstOpenedAt?: string;
  lastOpenedAt?: string;
  openCount: number;
  clickCount: number;
  clickedUrls: string[];
  unsubscribedAt?: string;
}

export interface AnalyticsEventRow {
  id: string;
  timestamp: string;
  campaign: string;
  contactId: string;
  event: 'open' | 'click' | 'unsubscribe' | 'bounce';
  detail: string;
}

export interface AnalyticsDashboardResponse {
  trackingEndpoint: string;
  campaigns: string[];
  metrics: {
    totalAttempted: number;
    deliveredCount: number;
    bouncedCount: number;
    erroredCount: number;
    failedTotal: number;
    uniqueOpens: number;
    totalOpens: number;
    uniqueClicks: number;
    totalClicks: number;
    unsubscribedCount: number;
    deliveryRate: number;
    bounceRate: number;
    openRate: number;
    clickRate: number;
    clickToOpenRate: number;
    unsubscribeRate: number;
    avgTimeToFirstOpenMinutes: number | null;
  };
  topLinks: {
    url: string;
    totalClicks: number;
    uniqueClickers: number;
  }[];
  recipients: AnalyticsRecipientRow[];
  recentEvents: AnalyticsEventRow[];
}

export interface WordTemplateMeta {
  fileName: string;
  uploadedAt: string;
  detectedPlaceholders: string[];
  warnings: string[];
  rawWordHtml: string;
  autoAppendedFooter: boolean;
  rawDocxBase64?: string;
  fileSizeBytes?: number;
}
