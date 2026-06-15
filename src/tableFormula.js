export const isFormula = (value) => String(value ?? '').trim().startsWith('=');

export const getCellRawText = (cell) =>
  String(cell?.textContent ?? '')
    .replace(/\u00a0/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

export const isNumericText = (value) => {
  const cleaned = String(value ?? '')
    .replace(/\u00a0/g, ' ')
    .trim()
    .replace(/\s/g, '');

  if (!cleaned) {
    return false;
  }

  return /^-?\d+(?:[.,]\d+)?$/.test(cleaned) || /^-?\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(cleaned);
};

const parseNumber = (value) => {
  const cleaned = String(value ?? '')
    .replace(/\u00a0/g, ' ')
    .trim()
    .replace(/\s/g, '');

  if (!cleaned) {
    return 0;
  }

  if (/^-?\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(cleaned)) {
    const normalized = cleaned.replace(/\./g, '').replace(',', '.');
    const parsed = Number(normalized);
    return Number.isFinite(parsed) ? parsed : 0;
  }

  const normalized = cleaned.replace(',', '.');
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : 0;
};

export const isIncompleteFormula = (formula) => {
  const expression = String(formula ?? '').trim().slice(1);

  if (!expression) {
    return true;
  }

  if (/[A-ZÁÉÍÓÚÀÃÕÇ]+\([^)]*$/i.test(expression)) {
    return true;
  }

  const openParentheses = (expression.match(/\(/g) ?? []).length;
  const closeParentheses = (expression.match(/\)/g) ?? []).length;

  return openParentheses > closeParentheses;
};

const getDataCells = (row) => Array.from(row.querySelectorAll('td.formula-cell, td:not(.row-header)'));
const indexToColumnLetter = (index) => {
  let result = '';
  let number = index + 1;

  while (number > 0) {
    const remainder = (number - 1) % 26;
    result = String.fromCharCode(65 + remainder) + result;
    number = Math.floor((number - 1) / 26);
  }

  return result;
};

const columnLetterToIndex = (letters) =>
  letters
    .toUpperCase()
    .split('')
    .reduce((total, letter) => total * 26 + (letter.charCodeAt(0) - 64), 0) - 1;

const getDataRows = (table) => Array.from(table.querySelectorAll('tbody tr'));

export const buildEditorTableHtml = (rowCount, columnCount) => {
  const columnHeaders = Array.from({ length: columnCount }, (_, columnIndex) => {
    const letter = indexToColumnLetter(columnIndex);
    return `<th class="column-header" contenteditable="false">${letter}</th>`;
  }).join('');

  const bodyRows = Array.from({ length: rowCount }, (_, rowIndex) => {
    const cells = Array.from({ length: columnCount }, () => '<td class="formula-cell"><br></td>').join('');
    return `<tr><th class="row-header" contenteditable="false">${rowIndex + 1}</th>${cells}</tr>`;
  }).join('');

  return `<table class="editor-table"><thead><tr><th class="table-corner" contenteditable="false"></th>${columnHeaders}</tr></thead><tbody>${bodyRows}</tbody></table><p><br></p>`;
};

export const getTableCellPosition = (cell) => {
  const row = cell.closest('tr');
  const table = cell.closest('table');

  if (!row || !table || !cell.matches('td.formula-cell, tbody td:not(.row-header)')) {
    return { rowIndex: 0, colIndex: 0 };
  }

  const dataCells = getDataCells(row);

  return {
    rowIndex: getDataRows(table).indexOf(row),
    colIndex: dataCells.indexOf(cell),
  };
};

const getTableCell = (table, rowIndex, columnIndex) => {
  const row = getDataRows(table)[rowIndex];

  if (!row) {
    return null;
  }

  return getDataCells(row)[columnIndex] ?? null;
};

const getTableCellNumericValue = (cell, table, visited) => {
  if (!cell) {
    return 0;
  }

  const storedFormula = cell.dataset.formula;

  if (storedFormula && isFormula(storedFormula)) {
    return evaluateTableFormula(storedFormula, table, visited);
  }

  if (cell.dataset.value !== undefined && cell.dataset.value !== '') {
    return parseNumber(cell.dataset.value);
  }

  return parseNumber(getCellRawText(cell));
};
const resolveFormulaArgument = (argument, table, visited) => {
  const trimmedArgument = argument.trim();

  if (!trimmedArgument) {
    return 0;
  }

  const cellMatch = trimmedArgument.match(/^([A-Z]+)(\d+)$/i);

  if (cellMatch) {
    const columnIndex = columnLetterToIndex(cellMatch[1]);
    const rowIndex = Number(cellMatch[2]) - 1;
    const cell = getTableCell(table, rowIndex, columnIndex);

    return getTableCellNumericValue(cell, table, visited);
  }

  if (isFormula(trimmedArgument)) {
    return evaluateTableFormula(trimmedArgument, table, visited);
  }

  return parseNumber(trimmedArgument);
};

const expandFunctionCalls = (expression, table, visited) =>
  expression.replace(
    /(SOMA|SUM|M[ÉE]DIA|MEDIA|AVERAGE|M[ÍI]N|MIN|M[ÁA]X|MAX|PROD|PRODUCT)\(([^()]*)\)/gi,
    (_, functionName, rawArguments) => {
      const values = rawArguments
        .split(/[;,]/)
        .map((argument) => resolveFormulaArgument(argument, table, visited))
        .filter((value) => Number.isFinite(value));

      if (values.length === 0) {
        return '0';
      }

      const normalizedName = functionName
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toUpperCase();

      if (normalizedName === 'SOMA' || normalizedName === 'SUM') {
        return String(values.reduce((sum, value) => sum + value, 0));
      }

      if (normalizedName === 'MEDIA' || normalizedName === 'AVERAGE') {
        return String(values.reduce((sum, value) => sum + value, 0) / values.length);
      }

      if (normalizedName === 'MIN') {
        return String(Math.min(...values));
      }

      if (normalizedName === 'MAX') {
        return String(Math.max(...values));
      }

      if (normalizedName === 'PROD' || normalizedName === 'PRODUCT') {
        return String(values.reduce((product, value) => product * value, 1));
      }

      return '0';
    },
  );

const replaceCellReferences = (expression, table, visited) =>
  expression.replace(/\b([A-Z]+)(\d+)\b/gi, (_, columnLetters, rowNumber) => {
    const columnIndex = columnLetterToIndex(columnLetters);
    const rowIndex = Number(rowNumber) - 1;
    const cell = getTableCell(table, rowIndex, columnIndex);

    return String(getTableCellNumericValue(cell, table, visited));
  });

export const evaluateTableFormula = (formula, table, visited = new Set()) => {
  const normalizedFormula = String(formula ?? '').trim();

  if (!table || !isFormula(normalizedFormula)) {
    return parseNumber(normalizedFormula);
  }

  const cacheKey = normalizedFormula;

  if (visited.has(cacheKey)) {
    return 0;
  }

  visited.add(cacheKey);

  let expression = normalizedFormula.slice(1).trim();

  for (let index = 0; index < 8; index += 1) {
    const nextExpression = expandFunctionCalls(expression, table, visited);

    if (nextExpression === expression) {
      break;
    }

    expression = nextExpression;
  }

  expression = replaceCellReferences(expression, table, visited);

  if (!/^[\d\s+\-*/().]+$/.test(expression)) {
    visited.delete(cacheKey);
    return 0;
  }

  try {
    const result = Function(`"use strict"; return (${expression})`)();
    visited.delete(cacheKey);
    return Number(result) || 0;
  } catch {
    visited.delete(cacheKey);
    return 0;
  }
};

const formatTableResult = (value) => {
  if (!Number.isFinite(value)) {
    return '0';
  }

  return Number.isInteger(value) ? String(value) : value.toFixed(2).replace('.', ',');
};

const normalizeNumericCell = (cell, rawText) => {
  if (!isNumericText(rawText)) {
    delete cell.dataset.value;
    cell.classList.remove('is-numeric');
    delete cell.dataset.formula;
    cell.classList.remove('has-formula');
    return;
  }

  const numericValue = parseNumber(rawText);

  delete cell.dataset.formula;
  cell.classList.remove('has-formula');
  cell.classList.add('is-numeric');
  cell.dataset.value = String(numericValue);
  cell.textContent = formatTableResult(numericValue);
};

export const commitTableCellFormula = (cell) => {
  if (!cell) {
    return;
  }

  applyTableCellFormula(cell);

  const table = cell.closest('table');

  if (table) {
    refreshTableFormulas(table);
    updateFormulaPickMode(table, null);
  }
};

export const applyTableCellFormula = (cell) => {
  const rawText = getCellRawText(cell);

  if (!isFormula(rawText)) {
    normalizeNumericCell(cell, rawText);
    return;
  }

  const table = cell.closest('table');

  if (!table) {
    return;
  }

  cell.dataset.formula = rawText;
  cell.classList.add('has-formula');
  cell.classList.add('is-numeric');

  if (isIncompleteFormula(rawText)) {
    cell.textContent = rawText;
    return;
  }

  const result = evaluateTableFormula(rawText, table);
  cell.dataset.value = String(result);
  cell.textContent = formatTableResult(result);
};

export const processTableCellPaste = (cell) => {
  if (!cell) {
    return;
  }

  applyTableCellFormula(cell);

  const table = cell.closest('table');

  if (table) {
    refreshTableFormulas(table);
  }
};
export const prepareTableCellForEdit = (cell) => {
  if (cell.dataset.formula) {
    cell.textContent = cell.dataset.formula;
  }
};

export const refreshTableFormulas = (table) => {
  table.querySelectorAll('td[data-formula]').forEach((cell) => {
    const formula = cell.dataset.formula;

    if (!formula || isIncompleteFormula(formula)) {
      return;
    }

    const result = evaluateTableFormula(formula, table);
    cell.dataset.value = String(result);
    cell.textContent = formatTableResult(result);
    cell.classList.add('is-numeric');
  });
};
export const excelFunctions = [
  {
    id: 'sum',
    label: 'SOMA',
    description: 'Soma valores. Ex.: =SOMA(A1;A2)',
    template: 'SOMA(',
  },
  {
    id: 'average',
    label: 'MÉDIA',
    description: 'Média de valores. Ex.: =MÉDIA(A1;A2)',
    template: 'MÉDIA(',
  },
  {
    id: 'min',
    label: 'MÍN',
    description: 'Menor valor. Ex.: =MÍN(A1;A2)',
    template: 'MÍN(',
  },
  {
    id: 'max',
    label: 'MÁX',
    description: 'Maior valor. Ex.: =MÁX(A1;A2)',
    template: 'MÁX(',
  },
  {
    id: 'product',
    label: 'PROD',
    description: 'Multiplica valores. Ex.: =PROD(A1;B1)',
    template: 'PROD(',
  },
  {
    id: 'multiply-cells',
    label: 'Multiplicar células',
    description: 'Multiplica duas células da linha',
    template: 'A{row}*B{row}',
  },
];

export const getFormulaSuggestions = (text) => {
  const normalizedText = String(text ?? '').trim();

  if (!normalizedText.startsWith('=') || !isIncompleteFormula(normalizedText)) {
    return [];
  }

  const expression = normalizedText.slice(1);
  const partialFunctionMatch = expression.match(/[A-ZÁÉÍÓÚÀÃÕÇ]+$/i);
  const query = (partialFunctionMatch?.[0] ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase();

  if (!query) {
    return excelFunctions;
  }

  return excelFunctions.filter((formulaItem) =>
    formulaItem.label
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .toUpperCase()
      .startsWith(query),
  );
};

export const upgradeEditorTable = (table) => {
  if (!table?.classList?.contains('editor-table')) {
    return;
  }

  if (table.querySelector('thead .column-header')) {
    table.querySelectorAll('tbody td:not(.row-header)').forEach((cell) => {
      cell.classList.add('formula-cell');
    });
    return;
  }

  const legacyRows = Array.from(table.querySelectorAll(':scope > tbody > tr, :scope > tr'));
  const rowData = legacyRows.map((row) =>
    Array.from(row.querySelectorAll('td')).map((cell) => ({
      html: cell.innerHTML,
      formula: cell.dataset.formula ?? '',
      hasFormula: cell.classList.contains('has-formula'),
    })),
  );
  const columnCount = Math.max(1, ...rowData.map((row) => row.length));
  const rowCount = Math.max(1, rowData.length);

  const columnHeaders = Array.from({ length: columnCount }, (_, columnIndex) => {
    const letter = indexToColumnLetter(columnIndex);
    return `<th class="column-header" contenteditable="false">${letter}</th>`;
  }).join('');

  const bodyRows = Array.from({ length: rowCount }, (_, rowIndex) => {
    const cells = Array.from({ length: columnCount }, (_, columnIndex) => {
      const cellData = rowData[rowIndex]?.[columnIndex];
      const formulaAttr = cellData?.formula ? ` data-formula="${cellData.formula.replace(/"/g, '&quot;')}"` : '';
      const className = cellData?.hasFormula || cellData?.formula ? ' class="formula-cell has-formula"' : ' class="formula-cell"';
      const content = cellData?.html ?? '<br>';

      return `<td${className}${formulaAttr}>${content}</td>`;
    }).join('');

    return `<tr><th class="row-header" contenteditable="false">${rowIndex + 1}</th>${cells}</tr>`;
  }).join('');

  table.innerHTML = `<thead><tr><th class="table-corner" contenteditable="false"></th>${columnHeaders}</tr></thead><tbody>${bodyRows}</tbody>`;
};

export const getCellReference = (cell) => {
  const { rowIndex, colIndex } = getTableCellPosition(cell);
  return `${indexToColumnLetter(colIndex)}${rowIndex + 1}`;
};

export const canPickCellReference = (formulaText) => {
  const text = String(formulaText ?? '').trim();
  return isFormula(text) && isIncompleteFormula(text);
};

export const insertCellReferenceInFormula = (formulaCell, targetCell) => {
  if (!formulaCell || !targetCell || formulaCell === targetCell) {
    return null;
  }

  const formulaTable = formulaCell.closest('table');
  const targetTable = targetCell.closest('table');

  if (!formulaTable || formulaTable !== targetTable) {
    return null;
  }

  const currentFormula = getCellRawText(formulaCell);

  if (!canPickCellReference(currentFormula)) {
    return null;
  }

  const reference = getCellReference(targetCell);
  const expression = currentFormula.slice(1).trim();
  const endsWithReference = /[A-Z]+\d+$/i.test(expression);
  const endsWithSeparator = /[(;,+\-*/]$/.test(expression);
  let nextFormula = currentFormula;

  if (endsWithReference) {
    nextFormula = `${currentFormula};${reference}`;
  } else if (!endsWithSeparator && expression.length > 0) {
    nextFormula = `${currentFormula};${reference}`;
  } else {
    nextFormula = `${currentFormula}${reference}`;
  }

  formulaCell.textContent = nextFormula;
  formulaCell.dataset.formula = nextFormula;
  formulaCell.classList.add('has-formula');
  formulaCell.classList.remove('is-numeric');

  targetCell.classList.add('formula-reference-picked');
  window.setTimeout(() => targetCell.classList.remove('formula-reference-picked'), 700);

  return nextFormula;
};

export const setFormulaCellCaretAtEnd = (cell) => {
  if (!cell) {
    return;
  }

  cell.focus();
  const range = document.createRange();
  range.selectNodeContents(cell);
  range.collapse(false);
  const selection = window.getSelection();
  selection?.removeAllRanges();
  selection?.addRange(range);
};

export const updateFormulaPickMode = (table, formulaCell) => {
  if (!table) {
    return;
  }

  const isPicking = Boolean(formulaCell && canPickCellReference(getCellRawText(formulaCell)));

  table.classList.toggle('is-picking-cells', isPicking);
  table.querySelectorAll('td.is-formula-editing').forEach((cell) => {
    cell.classList.remove('is-formula-editing');
  });

  if (isPicking) {
    formulaCell.classList.add('is-formula-editing');
  }
};

export const applyFormulaSuggestion = (cell, formulaItem, currentText) => {
  const { rowIndex, colIndex } = getTableCellPosition(cell);
  const columnLetter = indexToColumnLetter(colIndex);
  const template = formulaItem.template
    .replaceAll('{row}', String(rowIndex + 1))
    .replaceAll('{col}', columnLetter);
  const normalizedText = String(currentText ?? '').trim();
  const expression = normalizedText.startsWith('=') ? normalizedText.slice(1) : '';
  const partialFunctionMatch = expression.match(/[A-ZÁÉÍÓÚÀÃÕÇ]+$/i);
  const nextFormula = partialFunctionMatch
    ? `=${expression.slice(0, -partialFunctionMatch[0].length)}${template}`
    : `=${template}`;

  cell.textContent = nextFormula;
  applyTableCellFormula(cell);

  const table = cell.closest('table');

  if (table) {
    refreshTableFormulas(table);
  }

  updateFormulaPickMode(table, cell);

  return nextFormula;
};
export const getActiveTableCell = (editor, storedCell) => {
  if (storedCell && editor?.contains(storedCell) && storedCell.matches('td.formula-cell, table.editor-table tbody td')) {
    return storedCell;
  }

  const selection = window.getSelection();

  if (!selection || selection.rangeCount === 0 || !editor) {
    return null;
  }

  const anchorNode = selection.anchorNode;

  if (!anchorNode || !editor.contains(anchorNode)) {
    return null;
  }

  const element = anchorNode.nodeType === Node.TEXT_NODE ? anchorNode.parentElement : anchorNode;

  return element?.closest?.('td.formula-cell, table.editor-table tbody td') ?? null;
};

export const getColumnLetterForCell = (cell) => {
  const { colIndex } = getTableCellPosition(cell);
  return indexToColumnLetter(colIndex);
};
