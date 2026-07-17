import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  BorderStyle,
  ImageRun,
} from 'docx';
import { renderDoughnutChart, renderBarChart } from './charts.js';

const BRAND = '2563eb';

function heading(text, level = HeadingLevel.HEADING_1) {
  return new Paragraph({
    heading: level,
    spacing: { before: 240, after: 120 },
    children: [new TextRun({ text, color: level === HeadingLevel.HEADING_1 ? BRAND : '111827' })],
  });
}

function body(text) {
  return new Paragraph({
    spacing: { after: 120 },
    children: [new TextRun({ text: text || '', size: 22 })],
  });
}

function cell(text, { bold = false, fill } = {}) {
  return new TableCell({
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    shading: fill ? { fill } : undefined,
    children: [
      new Paragraph({
        children: [new TextRun({ text: String(text), bold, size: 20, color: fill ? 'FFFFFF' : '111827' })],
      }),
    ],
  });
}

function metricTable(rows) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
      bottom: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
      left: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
      right: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: 'E5E7EB' },
      insideVertical: { style: BorderStyle.SINGLE, size: 1, color: 'E5E7EB' },
    },
    rows: [
      new TableRow({
        tableHeader: true,
        children: [cell('Metric', { bold: true, fill: BRAND }), cell('Value', { bold: true, fill: BRAND })],
      }),
      ...rows.map((r) => new TableRow({ children: [cell(r[0]), cell(r[1])] })),
    ],
  });
}

function imageParagraph(buffer) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 120, after: 200 },
    children: [
      new ImageRun({
        data: buffer,
        transformation: { width: 500, height: 271 },
      }),
    ],
  });
}

const THIN_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
  bottom: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
  left: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
  right: { style: BorderStyle.SINGLE, size: 1, color: 'D1D5DB' },
  insideHorizontal: { style: BorderStyle.SINGLE, size: 1, color: 'E5E7EB' },
  insideVertical: { style: BorderStyle.SINGLE, size: 1, color: 'E5E7EB' },
};

function truncate(str, n) {
  const t = (str || '').replace(/\s+/g, ' ').trim();
  return t.length > n ? `${t.slice(0, n - 1)}\u2026` : t;
}

function headerCell(text, widthPct) {
  return new TableCell({
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: { fill: BRAND },
    margins: { top: 50, bottom: 50, left: 80, right: 80 },
    children: [new Paragraph({ children: [new TextRun({ text, bold: true, size: 16, color: 'FFFFFF' })] })],
  });
}

function smallCell(text, { widthPct, color = '111827' } = {}) {
  return new TableCell({
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    margins: { top: 50, bottom: 50, left: 80, right: 80 },
    children: [new Paragraph({ children: [new TextRun({ text: String(text), size: 16, color })] })],
  });
}

/** Detailed ticket listing: ID, subject, description, requester email, status, created. */
function detailsTable(details) {
  const header = new TableRow({
    tableHeader: true,
    children: [
      headerCell('ID', 6),
      headerCell('Subject', 19),
      headerCell('Description', 25),
      headerCell('Opened By', 18),
      headerCell('On-site / Remote', 12),
      headerCell('Status', 10),
      headerCell('Created', 10),
    ],
  });
  const rows = details.map(
    (t) =>
      new TableRow({
        children: [
          smallCell(`#${t.id}`),
          smallCell(truncate(t.subject, 70)),
          smallCell(truncate(t.description, 160)),
          smallCell(t.email || 'unknown'),
          smallCell(t.location || '-'),
          smallCell(t.status),
          smallCell(new Date(t.created_at).toISOString().slice(0, 10)),
        ],
      })
  );
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: THIN_BORDERS,
    rows: [header, ...rows],
  });
}

/**
 * Builds the complete .docx report and returns it as a Buffer.
 */
export async function buildReport({ customerName, periodLabel, metrics, insights }) {
  const { total, open, pending, hold, solved, closed, byStatus, byPriority, details } = metrics;

  // Render charts (skip gracefully if no data).
  const statusChart = Object.keys(byStatus).length
    ? await renderDoughnutChart('Tickets by Status', byStatus)
    : null;
  const priorityChart = Object.keys(byPriority).length
    ? await renderBarChart('Tickets by Priority', byPriority)
    : null;

  const children = [
    // Title page.
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 2400, after: 120 },
      children: [new TextRun({ text: 'Support Ticket Report', bold: true, size: 56, color: BRAND })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: customerName, size: 36, color: '111827' })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [new TextRun({ text: periodLabel, size: 26, color: '6B7280' })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 3600 },
      children: [new TextRun({ text: `Generated ${new Date().toISOString().slice(0, 10)}`, size: 18, color: '9CA3AF' })],
    }),
    new Paragraph({ pageBreakBefore: true, children: [] }),

    // Executive summary.
    heading('Executive Summary'),
    body(insights.executiveSummary),

    // Ticket summary counts.
    heading('Ticket Summary'),
    metricTable([
      ['Total Tickets', total],
      ['Open', open],
      ['Pending', pending],
      ['On Hold', hold],
      ['Solved', solved],
      ['Closed', closed],
    ]),
  ];

  if (statusChart) {
    children.push(heading('Status Breakdown', HeadingLevel.HEADING_2));
    children.push(imageParagraph(statusChart));
  }

  if (priorityChart) {
    children.push(heading('Priority Breakdown', HeadingLevel.HEADING_2));
    children.push(imageParagraph(priorityChart));
  }

  children.push(heading('Ticket Details'));
  children.push(
    details.length ? detailsTable(details) : body('No tickets were logged in this period.')
  );

  if (insights.recommendations) {
    children.push(heading('Recommendations'));
    children.push(body(insights.recommendations));
  }

  const doc = new Document({
    creator: 'ITSM CSP Ticket Report',
    title: `${customerName} - ${periodLabel}`,
    styles: {
      default: {
        document: { run: { font: 'Calibri' } },
      },
    },
    sections: [{ properties: {}, children }],
  });

  return Packer.toBuffer(doc);
}
