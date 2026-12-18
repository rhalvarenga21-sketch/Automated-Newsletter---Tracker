import * as XLSX from 'xlsx';
import { CampaignConfig, ContactRow } from '../types/m365';

export function exportSamplePartnersXlsx(
  contacts: ContactRow[],
  config: CampaignConfig
): void {
  const wb = XLSX.utils.book_new();

  const partnersAoA: string[][] = [
    ['Partner_ID', 'Name', 'Email', 'Status', 'Sent_At'],
    ...contacts.map((c) => [c.ID_Contato, c.Nome, c.Email, c.Status, c.Data_Envio || '']),
  ];

  const wsPartners = XLSX.utils.aoa_to_sheet(partnersAoA);
  wsPartners['!cols'] = [
    { wch: 14 },
    { wch: 24 },
    { wch: 34 },
    { wch: 16 },
    { wch: 22 },
  ];
  XLSX.utils.book_append_sheet(wb, wsPartners, 'Partners');

  XLSX.writeFile(wb, `Partner_List_${config.Campanha || 'Template'}.xlsx`);
}
