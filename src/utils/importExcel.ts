import * as XLSX from 'xlsx';
import { CampaignConfig, ContactRow, ContactStatus } from '../types/m365';

export interface ExcelImportResult {
  fileName: string;
  sheetUsed: string;
  contacts: ContactRow[];
  importedConfig?: Partial<CampaignConfig>;
  skippedRows: number;
}

function normalizeHeader(raw: string): string {
  return raw
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function normalizeStatus(raw: unknown): ContactStatus {
  const val = String(raw ?? '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');

  if (val === 'enviado' || val === 'sent') return 'Sent';
  if (val === 'erro' || val === 'error' || val === 'failed' || val === 'bounce' || val === 'bounced') {
    return 'Error';
  }
  if (val === 'descadastrado' || val === 'unsubscribed' || val === 'optout') {
    return 'Unsubscribed';
  }
  return 'Pending';
}

function pickField(record: Record<string, unknown>, candidates: string[]): string {
  for (const key of Object.keys(record)) {
    const normalized = normalizeHeader(key);
    if (candidates.includes(normalized)) {
      const value = record[key];
      if (value !== undefined && value !== null && String(value).trim() !== '') {
        return String(value).trim();
      }
    }
  }
  return '';
}

export async function parsePartnerExcelFile(file: File): Promise<ExcelImportResult> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });

  if (!workbook.SheetNames.length) {
    throw new Error('The uploaded Excel file does not contain any sheets.');
  }

  const contactSheetName =
    workbook.SheetNames.find((name) => {
      const n = normalizeHeader(name);
      return (
        n.includes('partner') ||
        n.includes('contact') ||
        n.includes('contato') ||
        n.includes('parceiro') ||
        n.includes('client') ||
        n.includes('customer') ||
        n.includes('recipient')
      );
    }) || workbook.SheetNames[0];

  const contactSheet = workbook.Sheets[contactSheetName];
  const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(contactSheet, {
    defval: '',
  });

  if (!rawRows.length) {
    throw new Error(`The sheet "${contactSheetName}" is empty.`);
  }

  const contacts: ContactRow[] = [];
  const usedIds = new Set<string>();
  let skippedRows = 0;

  rawRows.forEach((row, index) => {
    const email = pickField(row, [
      'email',
      'emailaddress',
      'corporateemail',
      'partneremail',
      'emailcorporativo',
      'emailparceiro',
      'mail',
    ]);
    const nome = pickField(row, [
      'name',
      'fullname',
      'partner',
      'partnername',
      'customer',
      'client',
      'company',
      'nome',
      'parceiro',
      'cliente',
      'contato',
      'empresa',
    ]);

    if (!email && !nome) {
      skippedRows += 1;
      return;
    }

    let id = pickField(row, [
      'id',
      'partnerid',
      'contactid',
      'customerid',
      'idcontato',
      'uid',
      'code',
      'codigo',
    ]);
    if (!id || usedIds.has(id)) {
      let counter = index + 1;
      do {
        id = `P${String(counter).padStart(3, '0')}`;
        counter += 1;
      } while (usedIds.has(id));
    }
    usedIds.add(id);

    const statusRaw = pickField(row, ['status', 'state', 'situacao', 'estado']);
    const dataEnvio = pickField(row, ['sentat', 'sentdate', 'dataenvio', 'datasent']);

    contacts.push({
      ID_Contato: id,
      Nome: nome || email.split('@')[0] || `Partner ${id}`,
      Email: email || '',
      Status: normalizeStatus(statusRaw),
      Data_Envio: dataEnvio,
    });
  });

  if (!contacts.length) {
    throw new Error(
      'No valid rows with Name or Email columns were found. Please check your spreadsheet headers.'
    );
  }

  let importedConfig: Partial<CampaignConfig> | undefined;
  const configSheetName = workbook.SheetNames.find((n) =>
    normalizeHeader(n).includes('config')
  );
  if (configSheetName) {
    const configRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(
      workbook.Sheets[configSheetName],
      { defval: '' }
    );
    if (configRows.length > 0) {
      const r = configRows[0];
      const nextCfg: Partial<CampaignConfig> = {};
      const campanha = pickField(r, ['campaign', 'campanha', 'cid']);
      const assunto = pickField(r, ['subject', 'assunto']);
      const linkDestino = pickField(r, ['targeturl', 'linkdestino', 'url']);
      const textoLink = pickField(r, ['linktext', 'textolink']);

      if (campanha) nextCfg.Campanha = campanha;
      if (assunto) nextCfg.Assunto = assunto;
      if (linkDestino) nextCfg.Link_Destino = linkDestino;
      if (textoLink) nextCfg.Texto_Link = textoLink;

      if (Object.keys(nextCfg).length > 0) {
        importedConfig = nextCfg;
      }
    }
  }

  return {
    fileName: file.name,
    sheetUsed: contactSheetName,
    contacts,
    importedConfig,
    skippedRows,
  };
}
