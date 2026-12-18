import { Document, HeadingLevel, Packer, Paragraph, TextRun } from 'docx';
import mammoth from 'mammoth';
import { formatTimestamp } from '../data/initialWorkbook';
import { CampaignConfig, WordTemplateMeta } from '../types/m365';

const TRACKED_PLACEHOLDERS = [
  '{{Name}}',
  '{{Nome}}',
  '{{TRACKED_LINK}}',
  '{{LINK_TEXT}}',
  '{{UNSUBSCRIBE_LINK}}',
];

function wrapWordHtmlForEmail(
  rawHtml: string,
  autoAppendTrackingFooter: boolean
): { finalEmailHtml: string; autoAppendedFooter: boolean } {
  const hasTrackedLink =
    rawHtml.includes('{{TRACKED_LINK}}') || rawHtml.includes('{{LINK_RASTREADO}}');
  const hasUnsubscribe =
    rawHtml.includes('{{UNSUBSCRIBE_LINK}}') || rawHtml.includes('{{LINK_DESCADASTRO}}');

  let extraBlocks = '';
  let autoAppendedFooter = false;

  if (autoAppendTrackingFooter) {
    if (!hasTrackedLink) {
      extraBlocks += `
  <p style="margin: 24px 0;">
    <a href="{{TRACKED_LINK}}" style="background-color: #0f6cbd; color: #ffffff; padding: 12px 20px; text-decoration: none; border-radius: 4px; font-weight: 600; display: inline-block;">
      {{LINK_TEXT}}
    </a>
  </p>`;
      autoAppendedFooter = true;
    }

    if (!hasUnsubscribe) {
      extraBlocks += `
  <hr style="border: none; border-top: 1px solid #e2e8f0; margin: 28px 0 16px;" />
  <p style="font-size: 12px; color: #64748b;">
    Sent securely via Microsoft 365 with privacy-first anonymous analytics.<br />
    No longer wish to receive these updates? <a href="{{UNSUBSCRIBE_LINK}}" style="color: #475569; text-decoration: underline;">Unsubscribe</a>.
  </p>`;
      autoAppendedFooter = true;
    }
  }

  const styledBody = rawHtml
    .replaceAll('<p>', '<p style="margin: 0 0 14px 0;">')
    .replaceAll('<h1>', '<h1 style="color: #0f6cbd; font-size: 22px; margin: 0 0 14px 0;">')
    .replaceAll('<h2>', '<h2 style="color: #0f6cbd; font-size: 18px; margin: 18px 0 10px 0;">')
    .replaceAll('<h3>', '<h3 style="color: #0f172a; font-size: 15px; margin: 16px 0 8px 0;">')
    .replaceAll(
      '<table>',
      '<table style="width: 100%; border-collapse: collapse; margin: 16px 0;">'
    )
    .replaceAll('<td>', '<td style="border: 1px solid #e2e8f0; padding: 8px 10px;">')
    .replaceAll(
      '<th>',
      '<th style="border: 1px solid #e2e8f0; padding: 8px 10px; background: #f8fafc; text-align: left;">'
    );

  const finalEmailHtml = `<div style="font-family: 'Segoe UI', Arial, sans-serif; color: #1e293b; max-width: 640px; margin: 0 auto; line-height: 1.6; font-size: 14px;">
  ${styledBody}${extraBlocks}
</div>`;

  return { finalEmailHtml, autoAppendedFooter };
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

export async function parseWordDocxFile(
  file: File,
  autoAppendTrackingFooter: boolean
): Promise<{ emailHtml: string; meta: WordTemplateMeta }> {
  const lower = file.name.toLowerCase();
  if (!lower.endsWith('.docx')) {
    throw new Error('Please upload a Microsoft Word document in .docx format.');
  }

  const arrayBuffer = await file.arrayBuffer();
  const result = await mammoth.convertToHtml({ arrayBuffer });

  if (!result.value || !result.value.trim()) {
    throw new Error('The uploaded Word (.docx) document does not contain readable content.');
  }

  const { finalEmailHtml, autoAppendedFooter } = wrapWordHtmlForEmail(
    result.value,
    autoAppendTrackingFooter
  );

  const detectedPlaceholders = TRACKED_PLACEHOLDERS.filter((token) =>
    finalEmailHtml.includes(token)
  );

  const warnings = result.messages
    .filter((m) => m.type === 'warning')
    .map((m) => m.message)
    .slice(0, 5);

  const rawDocxBase64 = arrayBufferToBase64(arrayBuffer);

  return {
    emailHtml: finalEmailHtml,
    meta: {
      fileName: file.name,
      uploadedAt: formatTimestamp(),
      detectedPlaceholders,
      warnings,
      rawWordHtml: result.value,
      autoAppendedFooter,
      rawDocxBase64,
      fileSizeBytes: file.size,
    },
  };
}

export async function exportSampleWordTemplateDocx(config: CampaignConfig): Promise<void> {
  const doc = new Document({
    sections: [
      {
        properties: {},
        children: [
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [
              new TextRun({
                text: `Partner Portfolio Update — ${config.Campanha || 'Campaign'}`,
                bold: true,
              }),
            ],
          }),
          new Paragraph({
            spacing: { after: 200 },
            children: [
              new TextRun({ text: 'Hello ' }),
              new TextRun({ text: '{{Name}}', bold: true }),
              new TextRun({ text: ',' }),
            ],
          }),
          new Paragraph({
            spacing: { after: 200 },
            children: [
              new TextRun({
                text: 'We are pleased to share our latest partner newsletter featuring key portfolio highlights, upcoming milestones, and updated resources.',
              }),
            ],
          }),
          new Paragraph({
            heading: HeadingLevel.HEADING_2,
            children: [new TextRun({ text: 'Key Highlights', bold: true })],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({
                text: 'Updated commercial materials and quarterly performance insights.',
              }),
            ],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({
                text: 'Any links or images added directly in this Word document are automatically formatted and tracked on send.',
              }),
            ],
          }),
          new Paragraph({
            spacing: { before: 240 },
            children: [new TextRun({ text: 'Best regards,' })],
          }),
          new Paragraph({
            children: [new TextRun({ text: 'Partner Relations Team', bold: true })],
          }),
        ],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `Partner_Newsletter_Template_${config.Campanha || 'M365'}.docx`;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
