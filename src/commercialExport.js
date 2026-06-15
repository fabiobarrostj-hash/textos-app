import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import XLSX from 'xlsx-js-style';

const getVisibleColumns = (commercialData, commercialColumns) =>
  commercialColumns.filter((column) => commercialData.visibleColumns.includes(column.key));

const getUnitPriceNumber = (value) => Number(String(value).replace(',', '.')) || 0;

const getRowValues = (row, visibleColumns, formatCurrency, getCommercialTotal) =>
  visibleColumns.map((column) => {
    if (column.key === 'total') {
      return formatCurrency(getCommercialTotal(row));
    }

    if (column.key === 'unitPrice') {
      return formatCurrency(getUnitPriceNumber(row.unitPrice));
    }

    return row[column.key] ?? '';
  });

const getExcelRowValues = (row, visibleColumns, getCommercialTotal) =>
  visibleColumns.map((column) => {
    if (column.key === 'total') {
      return getCommercialTotal(row);
    }

    if (column.key === 'unitPrice') {
      return getUnitPriceNumber(row.unitPrice);
    }

    if (column.key === 'quantity') {
      return Number(String(row.quantity).replace(',', '.')) || 0;
    }

    return row[column.key] ?? '';
  });

const getCompanyDetailLines = (companyDetails) =>
  String(companyDetails ?? '')
    .split('\n')
    .map((line) => line.trim())
    .filter(Boolean);

const borderThin = {
  top: { style: 'thin', color: { rgb: '94A3B8' } },
  bottom: { style: 'thin', color: { rgb: '94A3B8' } },
  left: { style: 'thin', color: { rgb: '94A3B8' } },
  right: { style: 'thin', color: { rgb: '94A3B8' } },
};

const excelStyles = {
  company: {
    font: { bold: true, sz: 16, color: { rgb: '111827' } },
  },
  title: {
    font: { bold: true, sz: 12, color: { rgb: '111827' } },
  },
  details: {
    font: { sz: 10, color: { rgb: '64748B' } },
  },
  header: {
    font: { bold: true, sz: 10, color: { rgb: '1E293B' } },
    fill: { fgColor: { rgb: 'E2E8F0' } },
    border: borderThin,
    alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
  },
  body: {
    border: borderThin,
    alignment: { vertical: 'center', wrapText: true },
  },
  bodyEven: {
    border: borderThin,
    fill: { fgColor: { rgb: 'F8FAFC' } },
    alignment: { vertical: 'center', wrapText: true },
  },
  number: {
    border: borderThin,
    alignment: { horizontal: 'right', vertical: 'center' },
  },
  currency: {
    border: borderThin,
    alignment: { horizontal: 'right', vertical: 'center' },
    numFmt: '"R$" #,##0.00',
  },
  totalLabel: {
    font: { bold: true, color: { rgb: '111827' } },
    border: borderThin,
    fill: { fgColor: { rgb: 'ECFDF5' } },
    alignment: { vertical: 'center' },
  },
  totalValue: {
    font: { bold: true, color: { rgb: '166534' } },
    border: borderThin,
    fill: { fgColor: { rgb: 'ECFDF5' } },
    alignment: { horizontal: 'right', vertical: 'center' },
    numFmt: '"R$" #,##0.00',
  },
};

const applyCellStyle = (worksheet, row, column, style) => {
  const address = XLSX.utils.encode_cell({ r: row, c: column });

  if (!worksheet[address]) {
    worksheet[address] = { t: 's', v: '' };
  }

  worksheet[address].s = style;
};

const getColumnWidth = (columnKey) => {
  if (columnKey === 'description') {
    return { wch: 30 };
  }

  if (columnKey === 'code' || columnKey === 'unit') {
    return { wch: 8 };
  }

  if (columnKey === 'quantity') {
    return { wch: 10 };
  }

  if (columnKey === 'unitPrice' || columnKey === 'total') {
    return { wch: 14 };
  }

  return { wch: 12 };
};

export const getCommercialPreviewData = (
  document,
  commercialColumns,
  formatCurrency,
  getCommercialTotal,
) => {
  const { commercialData, title } = document;
  const visibleColumns = getVisibleColumns(commercialData, commercialColumns);
  const rows = commercialData.rows.map((row) =>
    getRowValues(row, visibleColumns, formatCurrency, getCommercialTotal),
  );
  const total = commercialData.rows.reduce((sum, row) => sum + getCommercialTotal(row), 0);
  const companyDetailLines = getCompanyDetailLines(commercialData.companyDetails);

  return { commercialData, title, visibleColumns, rows, total, companyDetailLines };
};

export const exportCommercialExcel = (
  document,
  commercialColumns,
  formatCurrency,
  getCommercialTotal,
) => {
  const { commercialData, title } = document;
  const visibleColumns = getVisibleColumns(commercialData, commercialColumns);
  const headers = visibleColumns.map((column) => column.label);
  const rows = commercialData.rows.map((row) =>
    getExcelRowValues(row, visibleColumns, getCommercialTotal),
  );
  const total = commercialData.rows.reduce((sum, row) => sum + getCommercialTotal(row), 0);
  const companyDetailLines = getCompanyDetailLines(commercialData.companyDetails);

  const worksheetData = [
    [commercialData.companyName],
    ...(title ? [[title]] : []),
    ...companyDetailLines.map((line) => [line]),
    [],
    headers,
    ...rows,
    [],
    [
      'Total geral',
      ...Array.from({ length: Math.max(headers.length - 2, 0) }, () => ''),
      total,
    ].slice(0, headers.length),
  ];

  const worksheet = XLSX.utils.aoa_to_sheet(worksheetData);
  let currentRow = 0;

  applyCellStyle(worksheet, currentRow, 0, excelStyles.company);
  currentRow += 1;

  if (title) {
    applyCellStyle(worksheet, currentRow, 0, excelStyles.title);
    currentRow += 1;
  }

  companyDetailLines.forEach(() => {
    applyCellStyle(worksheet, currentRow, 0, excelStyles.details);
    currentRow += 1;
  });

  const headerRowIndex = currentRow + 1;
  const firstDataRowIndex = headerRowIndex + 1;
  const totalRowIndex = headerRowIndex + 1 + rows.length + 1;

  visibleColumns.forEach((column, columnIndex) => {
    applyCellStyle(worksheet, headerRowIndex, columnIndex, excelStyles.header);
  });

  rows.forEach((rowValues, rowIndex) => {
    rowValues.forEach((value, columnIndex) => {
      const columnKey = visibleColumns[columnIndex].key;
      const isEvenRow = rowIndex % 2 === 1;
      let style = isEvenRow ? excelStyles.bodyEven : excelStyles.body;

      if (columnKey === 'unitPrice' || columnKey === 'total') {
        style = {
          ...(isEvenRow ? excelStyles.bodyEven : excelStyles.body),
          ...excelStyles.currency,
        };
      } else if (columnKey === 'quantity') {
        style = {
          ...(isEvenRow ? excelStyles.bodyEven : excelStyles.body),
          ...excelStyles.number,
        };
      }

      applyCellStyle(worksheet, firstDataRowIndex + rowIndex, columnIndex, style);

      const address = XLSX.utils.encode_cell({
        r: firstDataRowIndex + rowIndex,
        c: columnIndex,
      });

      if (typeof value === 'number') {
        worksheet[address].t = 'n';
        worksheet[address].v = value;
      }
    });
  });

  applyCellStyle(worksheet, totalRowIndex, 0, excelStyles.totalLabel);

  if (headers.length > 1) {
    for (let columnIndex = 1; columnIndex < headers.length - 1; columnIndex += 1) {
      applyCellStyle(worksheet, totalRowIndex, columnIndex, excelStyles.totalLabel);
    }
  }

  const totalColumnIndex = Math.max(headers.length - 1, 0);
  applyCellStyle(worksheet, totalRowIndex, totalColumnIndex, excelStyles.totalValue);

  const totalAddress = XLSX.utils.encode_cell({ r: totalRowIndex, c: totalColumnIndex });
  worksheet[totalAddress].t = 'n';
  worksheet[totalAddress].v = total;

  worksheet['!cols'] = visibleColumns.map((column) => getColumnWidth(column.key));

  if (headers.length > 1) {
    worksheet['!merges'] = [
      ...(worksheet['!merges'] ?? []),
      { s: { r: 0, c: 0 }, e: { r: 0, c: headers.length - 1 } },
      ...(title ? [{ s: { r: 1, c: 0 }, e: { r: 1, c: headers.length - 1 } }] : []),
    ];
  }

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Orçamento');
  XLSX.writeFile(workbook, `${title || 'orcamento'}.xlsx`);
};

export const exportCommercialPdf = (
  document,
  commercialColumns,
  formatCurrency,
  getCommercialTotal,
) => {
  const { commercialData, title } = document;
  const visibleColumns = getVisibleColumns(commercialData, commercialColumns);
  const pdf = new jsPDF();
  const companyDetailLines = getCompanyDetailLines(commercialData.companyDetails);
  let cursorY = 14;

  if (commercialData.logoImage) {
    pdf.addImage(commercialData.logoImage, 'PNG', 14, cursorY, 48, 18);
    cursorY += 24;
  }

  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(15);
  pdf.text(commercialData.companyName || 'Empresa', 14, cursorY);
  cursorY += 8;

  if (companyDetailLines.length > 0) {
    pdf.setFont('helvetica', 'normal');
    pdf.setFontSize(9);
    companyDetailLines.forEach((line) => {
      pdf.text(line, 14, cursorY);
      cursorY += 5;
    });
    cursorY += 3;
  }

  const head = [visibleColumns.map((column) => column.label)];
  const body = commercialData.rows.map((row) =>
    getRowValues(row, visibleColumns, formatCurrency, getCommercialTotal),
  );
  const total = commercialData.rows.reduce((sum, row) => sum + getCommercialTotal(row), 0);

  autoTable(pdf, {
    head,
    body,
    startY: cursorY + 4,
    styles: { fontSize: 9, cellPadding: 3 },
    headStyles: { fillColor: [79, 70, 229] },
  });

  const finalY = pdf.lastAutoTable.finalY + 8;
  pdf.setFont('helvetica', 'bold');
  pdf.setFontSize(11);
  pdf.text(`Total geral: ${formatCurrency(total)}`, 14, finalY);
  pdf.save(`${title || 'orcamento'}.pdf`);
};
