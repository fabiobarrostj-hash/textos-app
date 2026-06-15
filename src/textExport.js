import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import XLSX from 'xlsx-js-style';
import { refreshTableFormulas, upgradeEditorTable } from './tableFormula.js';

const sanitizeFilename = (name) =>
  String(name || 'texto')
    .replace(/[<>:"/\\|?*]+/g, '-')
    .trim() || 'texto';

const formatExportValue = (value) => {
  const normalized = String(value ?? '').trim();

  if (!normalized) {
    return '';
  }

  const parsed = Number(normalized.replace(',', '.'));

  if (Number.isFinite(parsed) && /^-?\d+(?:[.,]\d+)?$/.test(normalized.replace(/\s/g, ''))) {
    return Number.isInteger(parsed) ? String(parsed) : parsed.toFixed(2).replace('.', ',');
  }

  return normalized;
};

const getCellExportValue = (cell) => {
  if (cell.dataset.value !== undefined && cell.dataset.value !== '') {
    return formatExportValue(cell.dataset.value);
  }

  return cell.textContent.replace(/\u00a0/g, ' ').trim();
};

const createExportContainer = (htmlContent) => {
  const container = document.createElement('div');
  container.innerHTML = htmlContent;
  return container;
};

export const prepareDocumentHtmlForExport = (htmlContent) => {
  const container = createExportContainer(htmlContent);

  container.querySelectorAll('table.editor-table, table').forEach((table) => {
    table.classList.add('editor-table');
    upgradeEditorTable(table);
    refreshTableFormulas(table);

    table.querySelector('thead')?.remove();
    table.querySelectorAll('th.row-header, th.table-corner, th.column-header').forEach((header) => {
      header.remove();
    });

    table.querySelectorAll('td.formula-cell, tbody td').forEach((cell) => {
      cell.textContent = getCellExportValue(cell);
      cell.removeAttribute('data-formula');
      cell.removeAttribute('data-value');
      cell.classList.remove(
        'has-formula',
        'is-numeric',
        'is-formula-editing',
        'formula-reference-picked',
        'formula-cell',
      );
    });

    table.classList.remove('editor-table', 'is-picking-cells');
    table.classList.add('export-table');
  });

  return container.innerHTML;
};

export const getTextExportBlocks = (htmlContent) => {
  const preparedHtml = prepareDocumentHtmlForExport(htmlContent);
  const container = createExportContainer(preparedHtml);
  const blocks = [];

  container.childNodes.forEach((node) => {
    if (node.nodeType !== Node.ELEMENT_NODE) {
      const text = node.textContent?.trim();

      if (text) {
        blocks.push({ type: 'paragraph', text });
      }

      return;
    }

    if (node.tagName === 'TABLE') {
      const rows = [];

      node.querySelectorAll('tbody tr, tr').forEach((row) => {
        const cells = Array.from(row.querySelectorAll('td')).map((cell) => cell.textContent.trim());

        if (cells.length > 0) {
          rows.push(cells);
        }
      });

      if (rows.length > 0) {
        blocks.push({ type: 'table', rows });
      }

      return;
    }

    const text = node.textContent?.trim();

    if (text) {
      blocks.push({
        type: 'paragraph',
        text,
        tag: node.tagName.toLowerCase(),
      });
    }
  });

  return { preparedHtml, blocks };
};

export const getTextExportData = (document, htmlContent) => {
  const { preparedHtml, blocks } = getTextExportBlocks(htmlContent);

  return {
    title: document.title || 'Texto',
    html: preparedHtml,
    blocks,
  };
};

const borderThin = {
  top: { style: 'thin', color: { rgb: '94A3B8' } },
  bottom: { style: 'thin', color: { rgb: '94A3B8' } },
  left: { style: 'thin', color: { rgb: '94A3B8' } },
  right: { style: 'thin', color: { rgb: '94A3B8' } },
};

const excelStyles = {
  title: {
    font: { bold: true, sz: 16, color: { rgb: '111827' } },
  },
  paragraph: {
    font: { sz: 11, color: { rgb: '111827' } },
    alignment: { vertical: 'top', wrapText: true },
  },
  cell: {
    border: borderThin,
    alignment: { vertical: 'center', wrapText: true },
  },
  cellEven: {
    border: borderThin,
    fill: { fgColor: { rgb: 'F8FAFC' } },
    alignment: { vertical: 'center', wrapText: true },
  },
};

const applyCellStyle = (worksheet, row, column, style) => {
  const address = XLSX.utils.encode_cell({ r: row, c: column });

  if (!worksheet[address]) {
    worksheet[address] = { t: 's', v: '' };
  }

  worksheet[address].s = style;
};

const writePdfBlocks = (pdf, blocks, startY = 14) => {
  let cursorY = startY;

  blocks.forEach((block) => {
    if (block.type === 'paragraph') {
      pdf.setFont('helvetica', block.tag?.startsWith('h') ? 'bold' : 'normal');
      pdf.setFontSize(block.tag === 'h1' ? 16 : block.tag === 'h2' ? 14 : block.tag === 'h3' ? 12 : 11);
      const lines = pdf.splitTextToSize(block.text, 180);

      lines.forEach((line) => {
        if (cursorY > 280) {
          pdf.addPage();
          cursorY = 14;
        }

        pdf.text(line, 14, cursorY);
        cursorY += block.tag?.startsWith('h') ? 8 : 6;
      });

      cursorY += 4;
      return;
    }

    if (block.type === 'table') {
      if (cursorY > 250) {
        pdf.addPage();
        cursorY = 14;
      }

      autoTable(pdf, {
        body: block.rows,
        startY: cursorY,
        styles: { fontSize: 9, cellPadding: 3 },
        headStyles: { fillColor: [226, 232, 240], textColor: [30, 41, 59] },
        theme: 'grid',
      });

      cursorY = pdf.lastAutoTable.finalY + 8;
    }
  });
};

export const exportTextPdf = (document, htmlContent) => {
  const { title, blocks } = getTextExportData(document, htmlContent);
  const pdf = new jsPDF();
  let cursorY = 14;

  if (title) {
    pdf.setFont('helvetica', 'bold');
    pdf.setFontSize(18);
    pdf.text(title, 14, cursorY);
    cursorY += 12;
  }

  writePdfBlocks(pdf, blocks, cursorY);
  pdf.save(`${sanitizeFilename(title)}.pdf`);
};

export const exportTextExcel = (document, htmlContent) => {
  const { title, blocks } = getTextExportData(document, htmlContent);
  const worksheetData = [];
  let maxColumns = 1;

  if (title) {
    worksheetData.push([title], []);
  }

  blocks.forEach((block) => {
    if (block.type === 'paragraph') {
      worksheetData.push([block.text]);
      return;
    }

    if (block.type === 'table') {
      block.rows.forEach((row) => {
        worksheetData.push(row);
        maxColumns = Math.max(maxColumns, row.length);
      });
      worksheetData.push([]);
    }
  });

  const worksheet = XLSX.utils.aoa_to_sheet(worksheetData);
  let currentRow = 0;

  if (title) {
    applyCellStyle(worksheet, currentRow, 0, excelStyles.title);
    currentRow += 2;
  }

  blocks.forEach((block) => {
    if (block.type === 'paragraph') {
      applyCellStyle(worksheet, currentRow, 0, excelStyles.paragraph);

      if (maxColumns > 1) {
        worksheet['!merges'] = [
          ...(worksheet['!merges'] ?? []),
          { s: { r: currentRow, c: 0 }, e: { r: currentRow, c: maxColumns - 1 } },
        ];
      }

      currentRow += 1;
      return;
    }

    if (block.type === 'table') {
      block.rows.forEach((row, rowIndex) => {
        row.forEach((value, columnIndex) => {
          applyCellStyle(
            worksheet,
            currentRow,
            columnIndex,
            rowIndex % 2 === 1 ? excelStyles.cellEven : excelStyles.cell,
          );
        });
        currentRow += 1;
      });
      currentRow += 1;
    }
  });

  worksheet['!cols'] = Array.from({ length: maxColumns }, () => ({ wch: 18 }));

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Texto');
  XLSX.writeFile(workbook, `${sanitizeFilename(title)}.xlsx`);
};
