import { CampaignConfig, ContactRow } from '../types/m365';

export const INITIAL_CONFIG: CampaignConfig = {
  Campanha: '',
  Assunto: '',
  Link_Destino: '',
  Texto_Link: '',
  Corpo_HTML: '',
};

export const INITIAL_CONTACTS: ContactRow[] = [];

export function formatTimestamp(date: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, '0');
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())} ${pad(
    date.getHours()
  )}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
}

export function renderEmailForContact(config: CampaignConfig, contact: ContactRow) {
  const subject = config.Assunto
    .replaceAll('{{Name}}', contact.Nome)
    .replaceAll('{{Nome}}', contact.Nome);

  const unsubscribeHref = `mailto:${contact.Email}?subject=${encodeURIComponent(
    `Unsubscribe - ${config.Campanha}`
  )}`;

  const bodyHtml = config.Corpo_HTML
    .replaceAll('{{Name}}', contact.Nome)
    .replaceAll('{{Nome}}', contact.Nome)
    .replaceAll('{{LINK_RASTREADO}}', config.Link_Destino)
    .replaceAll('{{TRACKED_LINK}}', config.Link_Destino)
    .replaceAll('{{TEXTO_LINK}}', config.Texto_Link)
    .replaceAll('{{LINK_TEXT}}', config.Texto_Link)
    .replaceAll('{{LINK_DESCADASTRO}}', unsubscribeHref)
    .replaceAll('{{UNSUBSCRIBE_LINK}}', unsubscribeHref);

  return {
    subject,
    bodyHtml,
  };
}
