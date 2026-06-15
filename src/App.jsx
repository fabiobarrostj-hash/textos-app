import { useEffect, useMemo, useRef, useState } from 'react';
import CommercialPreview from './CommercialPreview.jsx';
import TextPreview from './TextPreview.jsx';
import { exportCommercialExcel, exportCommercialPdf } from './commercialExport.js';
import { exportTextExcel, exportTextPdf, getTextExportData } from './textExport.js';
import {
  applyFormulaSuggestion,
  applyTableCellFormula,
  buildEditorTableHtml,
  canPickCellReference,
  commitTableCellFormula,
  excelFunctions,
  getActiveTableCell,
  getCellRawText,
  getColumnLetterForCell,
  getFormulaSuggestions,
  getTableCellPosition,
  insertCellReferenceInFormula,
  isFormula,
  isIncompleteFormula,
  prepareTableCellForEdit,
  processTableCellPaste,
  refreshTableFormulas,
  setFormulaCellCaretAtEnd,
  updateFormulaPickMode,
  upgradeEditorTable,
} from './tableFormula.js';

const emptyFormulaSuggestions = {
  open: false,
  items: [],
  activeIndex: 0,
  top: 0,
  left: 0,
  width: 0,
};

const STORAGE_KEY = 'textos-app-documents';
const TEMPLATES_STORAGE_KEY = 'textos-app-budget-templates';
const DESCRIPTIONS_STORAGE_KEY = 'textos-app-budget-descriptions';
const LOGO_IDEAL_WIDTH = 400;
const LOGO_IDEAL_HEIGHT = 120;

const commercialColumns = [
  { key: 'code', label: 'Cód.' },
  { key: 'description', label: 'Descrição' },
  { key: 'unit', label: 'UN' },
  { key: 'quantity', label: 'Quantia' },
  { key: 'unitPrice', label: 'Preço' },
  { key: 'total', label: 'Valor total' },
];

const getInputSize = (value, min = 2, max = 20) =>
  Math.min(max, Math.max(min, String(value ?? '').length + 1));

const pages = [
  {
    id: 'text',
    title: 'Textos',
    description: 'Crie documentos com editor completo, formatação e tabelas.',
    buttonLabel: 'Abrir textos',
  },
  {
    id: 'note',
    title: 'Notas',
    description: 'Registre notas rápidas em um espaço simples e direto.',
    buttonLabel: 'Abrir notas',
  },
  {
    id: 'budget',
    title: 'Orçamentos',
    description: 'Monte orçamentos com itens, quantidades e totais automáticos.',
    buttonLabel: 'Abrir orçamentos',
  },
  {
    id: 'order',
    title: 'Pedidos',
    description: 'Organize pedidos com tabela de itens e cálculo de valores.',
    buttonLabel: 'Abrir pedidos',
  },
];

const pageLabels = {
  text: 'Textos',
  note: 'Notas',
  budget: 'Orçamentos',
  order: 'Pedidos',
};

const createLabels = {
  text: 'Novo texto',
  note: 'Nova nota',
  budget: 'Novo orçamento',
  order: 'Novo pedido',
};

const historyLabels = {
  text: 'Histórico de textos',
  note: 'Histórico de notas',
  budget: 'Histórico de orçamentos',
  order: 'Histórico de pedidos',
};

const createCommercialRow = () => ({
  id: crypto.randomUUID(),
  code: '',
  description: '',
  unit: '',
  quantity: '',
  unitPrice: '0.00',
});

const createCommercialData = () => ({
  logoText: 'LOGO',
  logoImage: null,
  companyName: 'Nome da Empresa',
  companyDetails: '',
  visibleColumns: commercialColumns.map((column) => column.key),
  rows: [createCommercialRow()],
});

const createBudgetTemplate = ({ name, logoText, logoImage, companyName, companyDetails }) => ({
  id: crypto.randomUUID(),
  name,
  logoText,
  logoImage,
  companyName,
  companyDetails,
  updatedAt: new Date().toISOString(),
});

const normalizeSavedDescription = (item) => ({
  id: item.id ?? crypto.randomUUID(),
  description: String(item.description ?? '').trim(),
  code: item.code ?? '',
  unit: item.unit ?? '',
  unitPrice: item.unitPrice ?? '0.00',
  updatedAt: item.updatedAt ?? new Date().toISOString(),
});

const createRowsFromSavedDescriptions = (items) =>
  items.map((item) => ({
    ...createCommercialRow(),
    description: item.description,
    code: item.code,
    unit: item.unit,
    unitPrice: normalizeUnitPrice(item.unitPrice),
  }));

const createDocument = (type = 'text') => ({
  id: crypto.randomUUID(),
  type,
  title:
    type === 'note'
      ? 'Nova nota'
      : type === 'budget'
        ? 'Novo orçamento'
        : type === 'order'
          ? 'Novo pedido'
          : 'Texto sem titulo',
  content: '',
  commercialData: type === 'budget' || type === 'order' ? createCommercialData() : null,
  saved: !needsExplicitSave(type),
  reminderDate: null,
  updatedAt: new Date().toISOString(),
});

const formatDate = (date) =>
  new Intl.DateTimeFormat('pt-BR', {
    dateStyle: 'short',
    timeStyle: 'short',
  }).format(new Date(date));

const formatMonth = (date) =>
  new Intl.DateTimeFormat('pt-BR', {
    month: 'long',
    year: 'numeric',
  }).format(date);

const formatReminderDate = (date) =>
  new Intl.DateTimeFormat('pt-BR', {
    dateStyle: 'medium',
  }).format(new Date(`${date}T00:00:00`));

const toDateInputValue = (date) => date.toISOString().split('T')[0];

const getMonthDays = (date) => {
  const year = date.getFullYear();
  const month = date.getMonth();
  const firstDay = new Date(year, month, 1);
  const lastDay = new Date(year, month + 1, 0);
  const startingBlankDays = firstDay.getDay();

  return [
    ...Array.from({ length: startingBlankDays }, () => null),
    ...Array.from({ length: lastDay.getDate() }, (_, index) => index + 1),
  ];
};

const getPlainText = (htmlContent) => {
  const temporaryElement = document.createElement('div');
  temporaryElement.innerHTML = htmlContent;
  return temporaryElement.textContent ?? '';
};

const formatCurrency = (value) =>
  new Intl.NumberFormat('pt-BR', {
    style: 'currency',
    currency: 'BRL',
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(Number(value) || 0);

const getUnitPriceNumber = (value) => Number(String(value).replace(',', '.')) || 0;

const formatUnitPrice = (value) => formatCurrency(getUnitPriceNumber(value));

const normalizeUnitPrice = (value) => getUnitPriceNumber(value).toFixed(2);

const serializeBudgetDocument = (document) =>
  JSON.stringify({
    title: document.title,
    commercialData: document.commercialData,
  });

const serializeEditorDocument = (document) =>
  JSON.stringify({
    title: document.title,
    content: document.content,
    reminderDate: document.reminderDate,
  });

const needsExplicitSave = (type) =>
  type === 'budget' || type === 'text' || type === 'note' || type === 'order';

const getCommercialTotal = (row) => {
  const quantity = Number(String(row.quantity).replace(',', '.')) || 0;
  const unitPrice = getUnitPriceNumber(row.unitPrice);

  return quantity * unitPrice;
};

const fontOptions = [
  'Arial',
  'Calibri',
  'Cambria',
  'Courier New',
  'Georgia',
  'Helvetica',
  'Impact',
  'Lucida Console',
  'Tahoma',
  'Times New Roman',
  'Trebuchet MS',
  'Verdana',
];

const fontSizeOptions = [8, 10, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48, 60, 72];

function App() {
  const [documents, setDocuments] = useState(() => {
    const savedDocuments = localStorage.getItem(STORAGE_KEY);

    if (!savedDocuments) {
      return [];
    }

    try {
      const parsedDocuments = JSON.parse(savedDocuments);
      const normalizedDocuments = parsedDocuments.map((document) => ({
        ...document,
        type: document.type ?? 'text',
        reminderDate: document.reminderDate ?? null,
        commercialData:
          document.type === 'budget' || document.type === 'order'
            ? { ...createCommercialData(), ...document.commercialData }
            : null,
        saved: needsExplicitSave(document.type) ? (document.saved ?? true) : true,
      }));

      return normalizedDocuments;
    } catch {
      return [];
    }
  });
  const [currentPage, setCurrentPage] = useState('home');
  const [selectedId, setSelectedId] = useState(null);
  const [tableRows, setTableRows] = useState(3);
  const [tableColumns, setTableColumns] = useState(3);
  const [showTableTools, setShowTableTools] = useState(false);
  const [showFormulaPicker, setShowFormulaPicker] = useState(false);
  const [formulaSuggestions, setFormulaSuggestions] = useState(emptyFormulaSuggestions);
  const activeTableCellRef = useRef(null);
  const formulaEditingCellRef = useRef(null);
  const formulaSuggestionsRef = useRef(emptyFormulaSuggestions);
  const [showReminderPicker, setShowReminderPicker] = useState(false);
  const [reminderDraft, setReminderDraft] = useState(toDateInputValue(new Date()));
  const [searchTerm, setSearchTerm] = useState('');
  const [showHistory, setShowHistory] = useState(false);
  const [showBudgetPreview, setShowBudgetPreview] = useState(false);
  const [showTextPreview, setShowTextPreview] = useState(false);
  const [textExportData, setTextExportData] = useState(null);
  const [showTemplatePicker, setShowTemplatePicker] = useState(false);
  const [showSaveTemplateModal, setShowSaveTemplateModal] = useState(false);
  const [templateNameDraft, setTemplateNameDraft] = useState('');
  const [budgetTemplates, setBudgetTemplates] = useState(() => {
    const savedTemplates = localStorage.getItem(TEMPLATES_STORAGE_KEY);

    if (!savedTemplates) {
      return [];
    }

    try {
      return JSON.parse(savedTemplates);
    } catch {
      return [];
    }
  });
  const [savedDescriptions, setSavedDescriptions] = useState(() => {
    const storedDescriptions = localStorage.getItem(DESCRIPTIONS_STORAGE_KEY);

    if (!storedDescriptions) {
      return [];
    }

    try {
      return JSON.parse(storedDescriptions).map(normalizeSavedDescription);
    } catch {
      return [];
    }
  });
  const [showDescriptionPicker, setShowDescriptionPicker] = useState(false);
  const [descriptionPickerMode, setDescriptionPickerMode] = useState('insert');
  const [selectedDescriptionIds, setSelectedDescriptionIds] = useState([]);
  const [budgetBaseline, setBudgetBaseline] = useState('');
  const [editorBaseline, setEditorBaseline] = useState('');
  const [editingUnitPriceId, setEditingUnitPriceId] = useState(null);
  const [unitPriceDraft, setUnitPriceDraft] = useState('');
  const [formatStates, setFormatStates] = useState({
    bold: false,
    italic: false,
    underline: false,
    unorderedList: false,
    orderedList: false,
  });
  const editorRef = useRef(null);
  const logoInputRef = useRef(null);
  const commercialTableRef = useRef(null);
  const [codeColumnWidth, setCodeColumnWidth] = useState(0);
  const today = useMemo(() => new Date(), []);
  const currentMonthDays = useMemo(() => getMonthDays(today), [today]);

  const pageDocuments = useMemo(
    () => (currentPage === 'home' ? [] : documents.filter((document) => document.type === currentPage)),
    [currentPage, documents],
  );
  const selectedDocument = useMemo(
    () => pageDocuments.find((document) => document.id === selectedId) ?? null,
    [pageDocuments, selectedId],
  );
  const isNote = selectedDocument?.type === 'note';
  const isBudget = selectedDocument?.type === 'budget';
  const isCommercial = selectedDocument?.type === 'budget' || selectedDocument?.type === 'order';
  const savedPageDocuments = useMemo(
    () => pageDocuments.filter((document) => !needsExplicitSave(document.type) || document.saved),
    [pageDocuments],
  );

  const filteredDocuments = useMemo(() => {
    const normalizedSearch = searchTerm.trim().toLocaleLowerCase('pt-BR');

    return savedPageDocuments.filter((document) => {
      if (!normalizedSearch) {
        return true;
      }

      let searchableText = `${document.title} ${getPlainText(document.content)}`;

      if (document.commercialData) {
        searchableText += ` ${document.commercialData.companyName} ${document.commercialData.companyDetails ?? ''}`;
        searchableText += ` ${document.commercialData.rows.map((row) => row.description).join(' ')}`;
      }

      return searchableText.toLocaleLowerCase('pt-BR').includes(normalizedSearch);
    });
  }, [savedPageDocuments, searchTerm]);

  useEffect(() => {
    const persistedDocuments = documents.filter(
      (document) => !needsExplicitSave(document.type) || document.saved,
    );
    localStorage.setItem(STORAGE_KEY, JSON.stringify(persistedDocuments));
  }, [documents]);

  useEffect(() => {
    localStorage.setItem(TEMPLATES_STORAGE_KEY, JSON.stringify(budgetTemplates));
  }, [budgetTemplates]);

  useEffect(() => {
    localStorage.setItem(DESCRIPTIONS_STORAGE_KEY, JSON.stringify(savedDescriptions));
  }, [savedDescriptions]);

  useEffect(() => {
    if (selectedDocument?.type === 'budget' || selectedDocument?.type === 'order') {
      setBudgetBaseline(serializeBudgetDocument(selectedDocument));
      setEditorBaseline('');
      return;
    }

    if (selectedDocument?.type === 'text' || selectedDocument?.type === 'note') {
      setEditorBaseline(serializeEditorDocument(selectedDocument));
      setBudgetBaseline('');
      return;
    }

    setBudgetBaseline('');
    setEditorBaseline('');
  }, [selectedDocument?.id]);

  useEffect(() => {
    if (selectedDocument && editorRef.current) {
      editorRef.current.innerHTML = selectedDocument.content;
    }
  }, [selectedDocument?.id]);

  useEffect(() => {
    setShowReminderPicker(false);
    setReminderDraft(selectedDocument?.reminderDate ?? toDateInputValue(new Date()));
    setEditingUnitPriceId(null);
    setUnitPriceDraft('');
    setFormatStates({
      bold: false,
      italic: false,
      underline: false,
      unorderedList: false,
      orderedList: false,
    });
    setShowTableTools(false);
    setShowFormulaPicker(false);
    setFormulaSuggestions(emptyFormulaSuggestions);
    formulaSuggestionsRef.current = emptyFormulaSuggestions;
    activeTableCellRef.current = null;
    formulaEditingCellRef.current = null;
  }, [selectedDocument?.id, selectedDocument?.reminderDate]);

  const updateFormatStates = () => {
    const editor = editorRef.current;
    const selection = window.getSelection();

    if (!editor || !selection || selection.rangeCount === 0) {
      setFormatStates({
        bold: false,
        italic: false,
        underline: false,
        unorderedList: false,
        orderedList: false,
      });
      return;
    }

    const { anchorNode, focusNode } = selection;

    if (
      !anchorNode ||
      !focusNode ||
      !editor.contains(anchorNode) ||
      !editor.contains(focusNode)
    ) {
      setFormatStates({
        bold: false,
        italic: false,
        underline: false,
        unorderedList: false,
        orderedList: false,
      });
      return;
    }

    setFormatStates({
      bold: document.queryCommandState('bold'),
      italic: document.queryCommandState('italic'),
      underline: document.queryCommandState('underline'),
      unorderedList: document.queryCommandState('insertUnorderedList'),
      orderedList: document.queryCommandState('insertOrderedList'),
    });
  };

  useEffect(() => {
    const editor = editorRef.current;

    if (!editor || isNote || isCommercial) {
      return undefined;
    }

    const handleSelectionUpdate = () => {
      updateFormatStates();
    };

    document.addEventListener('selectionchange', handleSelectionUpdate);
    editor.addEventListener('keyup', handleSelectionUpdate);
    editor.addEventListener('mouseup', handleSelectionUpdate);
    editor.addEventListener('focus', handleSelectionUpdate);

    return () => {
      document.removeEventListener('selectionchange', handleSelectionUpdate);
      editor.removeEventListener('keyup', handleSelectionUpdate);
      editor.removeEventListener('mouseup', handleSelectionUpdate);
      editor.removeEventListener('focus', handleSelectionUpdate);
    };
  }, [selectedDocument?.id, isNote, isCommercial]);

  const updateSelectedDocument = (updates) => {
    if (!selectedDocument) {
      return;
    }

    setDocuments((currentDocuments) =>
      currentDocuments.map((document) =>
        document.id === selectedDocument.id
          ? {
              ...document,
              ...updates,
              ...(needsExplicitSave(document.type) ? {} : { updatedAt: new Date().toISOString() }),
            }
          : document,
      ),
    );
  };

  const handleCreateDocument = (type = 'text', budgetTemplate = null) => {
    const newDocument = createDocument(type);

    if (budgetTemplate && type === 'budget') {
      newDocument.commercialData = {
        ...newDocument.commercialData,
        logoText: budgetTemplate.logoText,
        logoImage: budgetTemplate.logoImage,
        companyName: budgetTemplate.companyName,
        companyDetails: budgetTemplate.companyDetails,
      };
    }

    setDocuments((currentDocuments) => [newDocument, ...currentDocuments]);
    setCurrentPage(type);
    setSearchTerm('');
    setShowHistory(false);
    setSelectedId(newDocument.id);
  };

  const handleRequestNewBudget = () => {
    if (currentPage === 'budget' && !confirmDocumentLeave()) {
      return;
    }

    setShowTemplatePicker(true);
  };

  const handleRequestNewDocument = () => {
    if (!confirmDocumentLeave()) {
      return;
    }

    handleCreateDocument(currentPage);
  };

  const handleCreateBudgetWithTemplate = (budgetTemplate = null) => {
    handleCreateDocument('budget', budgetTemplate);
    setShowTemplatePicker(false);
  };

  const discardCommercialChanges = () => {
    if (!selectedDocument || (selectedDocument.type !== 'budget' && selectedDocument.type !== 'order')) {
      return;
    }

    if (!selectedDocument.saved) {
      setDocuments((currentDocuments) =>
        currentDocuments.filter((document) => document.id !== selectedDocument.id),
      );
      return;
    }

    const baselineDocument = JSON.parse(budgetBaseline);

    setDocuments((currentDocuments) =>
      currentDocuments.map((document) =>
        document.id === selectedDocument.id
          ? {
              ...document,
              title: baselineDocument.title,
              commercialData: baselineDocument.commercialData,
            }
          : document,
      ),
    );
  };

  const discardEditorChanges = () => {
    if (!selectedDocument || (selectedDocument.type !== 'text' && selectedDocument.type !== 'note')) {
      return;
    }

    if (!selectedDocument.saved) {
      setDocuments((currentDocuments) =>
        currentDocuments.filter((document) => document.id !== selectedDocument.id),
      );
      return;
    }

    if (!editorBaseline) {
      return;
    }

    const baselineDocument = JSON.parse(editorBaseline);

    setDocuments((currentDocuments) =>
      currentDocuments.map((document) =>
        document.id === selectedDocument.id
          ? {
              ...document,
              title: baselineDocument.title,
              content: baselineDocument.content,
              reminderDate: baselineDocument.reminderDate,
            }
          : document,
      ),
    );

    if (editorRef.current) {
      editorRef.current.innerHTML = baselineDocument.content ?? '';
    }
  };

  const isDocumentDirty = () => {
    if (!selectedDocument) {
      return false;
    }

    if (selectedDocument.type === 'budget' || selectedDocument.type === 'order') {
      return serializeBudgetDocument(selectedDocument) !== budgetBaseline;
    }

    if (selectedDocument.type === 'text' || selectedDocument.type === 'note') {
      const currentSnapshot = JSON.stringify({
        title: selectedDocument.title,
        content: editorRef.current?.innerHTML ?? selectedDocument.content,
        reminderDate: selectedDocument.reminderDate,
      });

      return currentSnapshot !== editorBaseline;
    }

    return false;
  };

  const confirmDocumentLeave = () => {
    if (!selectedDocument || !needsExplicitSave(selectedDocument.type)) {
      return true;
    }

    if (!isDocumentDirty()) {
      if (!selectedDocument.saved) {
        if (selectedDocument.type === 'text' || selectedDocument.type === 'note') {
          discardEditorChanges();
        } else {
          discardCommercialChanges();
        }
      }

      return true;
    }

    if (!window.confirm('Deseja sair sem salvar as alterações?')) {
      return false;
    }

    if (selectedDocument.type === 'text' || selectedDocument.type === 'note') {
      discardEditorChanges();
    } else {
      discardCommercialChanges();
    }

    return true;
  };

  const handleOpenPageHistory = (pageId) => {
    if (currentPage !== 'home' && !confirmDocumentLeave()) {
      return;
    }

    setCurrentPage(pageId);
    setShowHistory(true);
    setSearchTerm('');
    setSelectedId(null);
  };

  const handleRequestNewFromHome = (pageId) => {
    if (!confirmDocumentLeave()) {
      return;
    }

    if (pageId === 'budget') {
      setCurrentPage('budget');
      setShowHistory(false);
      setShowTemplatePicker(true);
      return;
    }

    handleCreateDocument(pageId);
  };

  const handleSaveTemplate = () => {
    const name = templateNameDraft.trim();

    if (!name) {
      window.alert('Informe um nome para o modelo.');
      return;
    }

    if (!selectedDocument?.commercialData) {
      return;
    }

    const { logoText, logoImage, companyName, companyDetails } = selectedDocument.commercialData;
    const newTemplate = createBudgetTemplate({
      name,
      logoText,
      logoImage,
      companyName,
      companyDetails,
    });

    setBudgetTemplates((currentTemplates) => [newTemplate, ...currentTemplates]);
    setTemplateNameDraft('');
    setShowSaveTemplateModal(false);
  };

  const upsertSavedDescriptionsFromRows = (rows) => {
    const descriptionsToSave = rows
      .map((row) => ({
        description: String(row.description ?? '').trim(),
        code: row.code ?? '',
        unit: row.unit ?? '',
        unitPrice: row.unitPrice ?? '0.00',
      }))
      .filter((row) => row.description);

    if (descriptionsToSave.length === 0) {
      return 0;
    }

    setSavedDescriptions((currentDescriptions) => {
      const nextDescriptions = [...currentDescriptions];

      descriptionsToSave.forEach((row) => {
        const existingIndex = nextDescriptions.findIndex(
          (item) =>
            item.description.toLocaleLowerCase('pt-BR') ===
            row.description.toLocaleLowerCase('pt-BR'),
        );
        const nextItem = normalizeSavedDescription({
          ...(existingIndex >= 0 ? nextDescriptions[existingIndex] : {}),
          ...row,
        });

        if (existingIndex >= 0) {
          nextDescriptions[existingIndex] = nextItem;
        } else {
          nextDescriptions.unshift(nextItem);
        }
      });

      return nextDescriptions;
    });

    return descriptionsToSave.length;
  };

  const handleSaveDescriptionsFromBudget = () => {
    if (!selectedDocument?.commercialData) {
      return;
    }

    const savedCount = upsertSavedDescriptionsFromRows(selectedDocument.commercialData.rows);

    if (savedCount === 0) {
      window.alert('Não há descrições para salvar.');
      return;
    }

    window.alert(`${savedCount} descrição(ões) salva(s).`);
  };

  const openDescriptionPicker = (mode) => {
    setDescriptionPickerMode(mode);
    setSelectedDescriptionIds([]);
    setShowDescriptionPicker(true);
  };

  const toggleDescriptionSelection = (descriptionId) => {
    setSelectedDescriptionIds((currentIds) =>
      currentIds.includes(descriptionId)
        ? currentIds.filter((id) => id !== descriptionId)
        : [...currentIds, descriptionId],
    );
  };

  const handleDeleteSavedDescription = (descriptionId) => {
    setSavedDescriptions((currentDescriptions) =>
      currentDescriptions.filter((item) => item.id !== descriptionId),
    );
    setSelectedDescriptionIds((currentIds) => currentIds.filter((id) => id !== descriptionId));
  };

  const handleCreateBudgetWithSavedDescriptions = (items) => {
    const newDocument = createDocument('budget');
    newDocument.commercialData.rows = createRowsFromSavedDescriptions(items);

    setDocuments((currentDocuments) => [newDocument, ...currentDocuments]);
    setCurrentPage('budget');
    setSearchTerm('');
    setShowHistory(false);
    setSelectedId(newDocument.id);
    setShowTemplatePicker(false);
    setShowDescriptionPicker(false);
    setSelectedDescriptionIds([]);
  };

  const handleInsertSelectedDescriptions = () => {
    const selectedItems = savedDescriptions.filter((item) =>
      selectedDescriptionIds.includes(item.id),
    );

    if (selectedItems.length === 0) {
      window.alert('Selecione pelo menos uma descrição.');
      return;
    }

    if (descriptionPickerMode === 'create') {
      if (!confirmDocumentLeave()) {
        return;
      }

      handleCreateBudgetWithSavedDescriptions(selectedItems);
      return;
    }

    if (!selectedDocument?.commercialData) {
      return;
    }

    const currentRows = selectedDocument.commercialData.rows.filter(
      (row) => row.description || row.code || row.quantity || row.unit,
    );

    updateCommercialData({
      rows: [...currentRows, ...createRowsFromSavedDescriptions(selectedItems)],
    });
    setShowDescriptionPicker(false);
    setSelectedDescriptionIds([]);
  };

  const applySavedDescriptionToRow = (rowId, descriptionValue) => {
    const normalizedDescription = String(descriptionValue ?? '').trim();
    const matchedDescription = savedDescriptions.find(
      (item) => item.description === normalizedDescription,
    );

    if (!matchedDescription || !selectedDocument?.commercialData) {
      return;
    }

    const updatedRows = selectedDocument.commercialData.rows.map((row) =>
      row.id === rowId
        ? {
            ...row,
            description: matchedDescription.description,
            code: matchedDescription.code,
            unit: matchedDescription.unit,
            unitPrice: normalizeUnitPrice(matchedDescription.unitPrice),
          }
        : row,
    );

    updateCommercialData({ rows: updatedRows });
  };

  const handleCreateNote = () => {
    handleCreateDocument('note');
  };

  const handleCreateCommercialDocument = (type) => {
    handleCreateDocument(type);
  };

  const handleSaveCommercial = () => {
    if (!selectedDocument || (selectedDocument.type !== 'budget' && selectedDocument.type !== 'order')) {
      return;
    }

    const savedDocument = {
      ...selectedDocument,
      saved: true,
      updatedAt: new Date().toISOString(),
    };

    setDocuments((currentDocuments) =>
      currentDocuments.map((document) =>
        document.id === selectedDocument.id ? savedDocument : document,
      ),
    );
    setBudgetBaseline(serializeBudgetDocument(savedDocument));
  };

  const handleToggleHistory = () => {
    if (!showHistory && needsExplicitSave(currentPage)) {
      if (!confirmDocumentLeave()) {
        return;
      }

      setSelectedId(null);
      setSearchTerm('');
      setShowHistory(true);
      return;
    }

    setShowHistory((isOpen) => {
      const nextState = !isOpen;

      if (nextState) {
        setSearchTerm('');
      }

      return nextState;
    });
  };

  const handleBackToHome = () => {
    if (!confirmDocumentLeave()) {
      return;
    }

    setCurrentPage('home');
    setShowHistory(false);
    setSearchTerm('');
    setSelectedId(null);
  };

  const handleSelectDocument = (documentId) => {
    if (documentId === selectedId) {
      return;
    }

    if (!confirmDocumentLeave()) {
      return;
    }

    setSelectedId(documentId);
  };

  const handleSaveBudget = () => {
    handleSaveCommercial();
  };

  const handleSave = () => {
    if (!selectedDocument || (selectedDocument.type !== 'text' && selectedDocument.type !== 'note')) {
      return;
    }

    const content = editorRef.current?.innerHTML ?? '';
    const savedDocument = {
      ...selectedDocument,
      content,
      saved: true,
      updatedAt: new Date().toISOString(),
    };

    setDocuments((currentDocuments) =>
      currentDocuments.map((document) =>
        document.id === selectedDocument.id ? savedDocument : document,
      ),
    );
    setEditorBaseline(serializeEditorDocument(savedDocument));
  };

  const handleSetReminder = () => {
    updateSelectedDocument({
      content: editorRef.current?.innerHTML ?? '',
      reminderDate: reminderDraft,
    });
    setShowReminderPicker(false);
  };

  const updateCommercialData = (updates) => {
    updateSelectedDocument({
      commercialData: {
        ...selectedDocument.commercialData,
        ...updates,
      },
    });
  };

  const updateCommercialRow = (rowId, field, value) => {
    const updatedRows = selectedDocument.commercialData.rows.map((row) =>
      row.id === rowId ? { ...row, [field]: value } : row,
    );

    updateCommercialData({ rows: updatedRows });
  };

  const handleAddCommercialRow = () => {
    updateCommercialData({
      rows: [...selectedDocument.commercialData.rows, createCommercialRow()],
    });
  };

  const handleRemoveCommercialColumn = (columnKey) => {
    updateCommercialData({
      visibleColumns: selectedDocument.commercialData.visibleColumns.filter(
        (visibleColumn) => visibleColumn !== columnKey,
      ),
    });
  };

  const handleRestoreCommercialColumns = () => {
    updateCommercialData({
      visibleColumns: commercialColumns.map((column) => column.key),
    });
  };

  const handleLogoUpload = (event) => {
    const file = event.target.files?.[0];

    if (!file) {
      return;
    }

    if (!file.type.startsWith('image/')) {
      window.alert('Selecione uma imagem PNG, JPG ou WebP.');
      return;
    }

    const reader = new FileReader();

    reader.onload = (loadEvent) => {
      const image = new Image();

      image.onload = () => {
        const scale = Math.min(
          LOGO_IDEAL_WIDTH / image.width,
          LOGO_IDEAL_HEIGHT / image.height,
          1,
        );
        const canvas = document.createElement('canvas');
        canvas.width = Math.round(image.width * scale);
        canvas.height = Math.round(image.height * scale);

        const context = canvas.getContext('2d');
        context.drawImage(image, 0, 0, canvas.width, canvas.height);

        updateCommercialData({
          logoImage: canvas.toDataURL('image/png', 0.92),
        });
      };

      image.src = loadEvent.target.result;
    };

    reader.readAsDataURL(file);
    event.target.value = '';
  };

  const handleRemoveLogo = () => {
    updateCommercialData({ logoImage: null });
  };

  const handleExportExcel = () => {
    exportCommercialExcel(selectedDocument, commercialColumns, formatCurrency, getCommercialTotal);
    setShowBudgetPreview(false);
  };

  const handleExportPdf = () => {
    exportCommercialPdf(selectedDocument, commercialColumns, formatCurrency, getCommercialTotal);
  };

  const handleOpenBudgetPreview = () => {
    setShowBudgetPreview(true);
  };

  const getTextHtmlForExport = () => {
    const editor = editorRef.current;

    if (editor) {
      editor.querySelectorAll('table.editor-table').forEach((table) => {
        upgradeEditorTable(table);
        refreshTableFormulas(table);
      });
    }

    return editor?.innerHTML ?? selectedDocument?.content ?? '';
  };

  const buildTextExportData = () => getTextExportData(selectedDocument, getTextHtmlForExport());

  const handleOpenTextPreview = () => {
    setTextExportData(buildTextExportData());
    setShowTextPreview(true);
  };

  const handleExportTextPdf = () => {
    exportTextPdf(selectedDocument, getTextHtmlForExport());
    setShowTextPreview(false);
  };

  const handleExportTextExcel = () => {
    exportTextExcel(selectedDocument, getTextHtmlForExport());
    setShowTextPreview(false);
  };

  const hasCodeBeforeDescription =
    isCommercial &&
    selectedDocument?.commercialData.visibleColumns.includes('code') &&
    selectedDocument?.commercialData.visibleColumns.includes('description');

  useEffect(() => {
    if (!commercialTableRef.current || !hasCodeBeforeDescription) {
      setCodeColumnWidth(0);
      return undefined;
    }

    const codeHeader = commercialTableRef.current.querySelector('th.column-code');

    if (!codeHeader) {
      return undefined;
    }

    const updateWidth = () => {
      setCodeColumnWidth(codeHeader.getBoundingClientRect().width);
    };

    updateWidth();

    const observer = new ResizeObserver(updateWidth);
    observer.observe(codeHeader);

    return () => observer.disconnect();
  }, [
    hasCodeBeforeDescription,
    selectedDocument?.id,
    selectedDocument?.commercialData?.rows,
    selectedDocument?.commercialData?.visibleColumns,
  ]);

  const handleDeleteDocument = (documentId) => {
    const documentToDelete = documents.find((document) => document.id === documentId);

    if (!documentToDelete) {
      return;
    }

    if (!window.confirm(`Excluir "${documentToDelete.title}"?`)) {
      return;
    }

    const remainingDocuments = documents.filter((document) => document.id !== documentId);
    setDocuments(remainingDocuments);

    if (selectedId !== documentId) {
      return;
    }

    const samePageRemaining = remainingDocuments.filter(
      (document) =>
        document.type === documentToDelete.type &&
        (!needsExplicitSave(document.type) || document.saved),
    );

    setSelectedId(samePageRemaining[0]?.id ?? null);
  };

  const handleDelete = () => {
    if (!selectedDocument) {
      return;
    }

    handleDeleteDocument(selectedDocument.id);
  };

  const applyFormat = (command, value = null) => {
    editorRef.current?.focus();
    document.execCommand(command, false, value);
    requestAnimationFrame(() => {
      updateFormatStates();
    });
  };

  const applyFontSize = (size) => {
    editorRef.current?.focus();
    document.execCommand('fontSize', false, '7');

    editorRef.current?.querySelectorAll('font[size="7"]').forEach((fontElement) => {
      fontElement.removeAttribute('size');
      fontElement.style.fontSize = `${size}px`;
    });
  };

  const handleInsertTable = () => {
    const rows = Math.max(1, Math.min(Number(tableRows) || 1, 12));
    const columns = Math.max(1, Math.min(Number(tableColumns) || 1, 8));

    applyFormat('insertHTML', buildEditorTableHtml(rows, columns));
  };

  const applySuggestionToCell = (cell, formulaItem) => {
    if (!cell) {
      return;
    }

    applyFormulaSuggestion(cell, formulaItem, cell.textContent);
    activeTableCellRef.current = cell;
    formulaEditingCellRef.current = cell;
    setFormulaSuggestions(emptyFormulaSuggestions);
    formulaSuggestionsRef.current = emptyFormulaSuggestions;

    const table = cell.closest('table');

    if (table) {
      refreshTableFormulas(table);
      updateFormulaPickMode(table, cell);
    }

    requestAnimationFrame(() => {
      setFormulaCellCaretAtEnd(cell);
      editorRef.current?.focus();
    });
  };

  const updateFormulaSuggestions = (cell) => {
    if (!cell) {
      setFormulaSuggestions(emptyFormulaSuggestions);
      formulaSuggestionsRef.current = emptyFormulaSuggestions;
      return;
    }

    const suggestions = getFormulaSuggestions(cell.textContent);

    if (suggestions.length === 0) {
      setFormulaSuggestions(emptyFormulaSuggestions);
      formulaSuggestionsRef.current = emptyFormulaSuggestions;
      return;
    }

    const rect = cell.getBoundingClientRect();
    const nextSuggestions = {
      open: true,
      items: suggestions,
      activeIndex: 0,
      top: rect.bottom + 4,
      left: rect.left,
      width: Math.max(rect.width, 220),
    };

    setFormulaSuggestions(nextSuggestions);
    formulaSuggestionsRef.current = nextSuggestions;
  };

  const handleInsertTextTableFunction = (formulaItem) => {
    const editor = editorRef.current;
    const cell = getActiveTableCell(editor, activeTableCellRef.current);

    if (!cell || !editor?.contains(cell)) {
      window.alert('Selecione uma célula da tabela primeiro.');
      return;
    }

    applySuggestionToCell(cell, formulaItem);
    setShowFormulaPicker(false);
  };

  useEffect(() => {
    const editor = editorRef.current;

    if (!editor || isNote || isCommercial) {
      return undefined;
    }

    editor.querySelectorAll('table.editor-table').forEach((table) => {
      upgradeEditorTable(table);
      table.querySelectorAll('tbody td.formula-cell, tbody td:not(.row-header)').forEach((cell) => {
        if (!cell.dataset.formula) {
          applyTableCellFormula(cell);
        }
      });
      refreshTableFormulas(table);
    });

    const getTableDataCell = (target) =>
      target.closest('td.formula-cell, table.editor-table tbody td:not(.row-header)');

    const handlePointerUp = (event) => {
      const cell = getTableDataCell(event.target);

      if (!cell || !editor.contains(cell)) {
        return;
      }

      if (formulaEditingCellRef.current && formulaEditingCellRef.current !== cell) {
        return;
      }

      activeTableCellRef.current = cell;
      updateFormulaSuggestions(cell);
    };

    const handleMouseDown = (event) => {
      const clickedCell = getTableDataCell(event.target);

      if (!clickedCell || !editor.contains(clickedCell)) {
        return;
      }

      const editingCell = formulaEditingCellRef.current;

      if (!editingCell || editingCell === clickedCell || !editor.contains(editingCell)) {
        return;
      }

      if (!canPickCellReference(getCellRawText(editingCell))) {
        return;
      }

      event.preventDefault();
      event.stopPropagation();

      insertCellReferenceInFormula(editingCell, clickedCell);
      activeTableCellRef.current = editingCell;
      updateFormulaPickMode(editingCell.closest('table'), editingCell);

      requestAnimationFrame(() => {
        setFormulaCellCaretAtEnd(editingCell);
        editor.focus();
        updateFormulaSuggestions(editingCell);
      });
    };

    const handleSelectionChange = () => {
      const cell = getActiveTableCell(editor, null);

      if (cell) {
        activeTableCellRef.current = cell;
        updateFormulaSuggestions(cell);
      }
    };

    const handleInput = () => {
      const cell = getActiveTableCell(editor, activeTableCellRef.current);

      if (!cell) {
        setFormulaSuggestions(emptyFormulaSuggestions);
        return;
      }

      activeTableCellRef.current = cell;
      formulaEditingCellRef.current = cell;
      updateFormulaPickMode(cell.closest('table'), cell);
      updateFormulaSuggestions(cell);
    };

    const handleKeyDown = (event) => {
      const currentSuggestions = formulaSuggestionsRef.current;
      const cell = getActiveTableCell(editor, activeTableCellRef.current);

      if (event.key === 'Enter' && cell) {
        event.preventDefault();

        const rawText = getCellRawText(cell);

        if (isFormula(rawText) && !isIncompleteFormula(rawText)) {
          commitTableCellFormula(cell);
          formulaEditingCellRef.current = null;
          setFormulaSuggestions(emptyFormulaSuggestions);
          formulaSuggestionsRef.current = emptyFormulaSuggestions;
          return;
        }

        if (currentSuggestions.open && currentSuggestions.items.length > 0) {
          const selectedSuggestion = currentSuggestions.items[currentSuggestions.activeIndex];

          if (selectedSuggestion) {
            applySuggestionToCell(cell, selectedSuggestion);
          }

          return;
        }

        commitTableCellFormula(cell);
        formulaEditingCellRef.current = null;
        setFormulaSuggestions(emptyFormulaSuggestions);
        formulaSuggestionsRef.current = emptyFormulaSuggestions;
        return;
      }

      if (!currentSuggestions.open) {
        return;
      }

      if (event.key === 'ArrowDown') {
        event.preventDefault();
        setFormulaSuggestions((current) => {
          const next = {
            ...current,
            activeIndex: (current.activeIndex + 1) % current.items.length,
          };
          formulaSuggestionsRef.current = next;
          return next;
        });
        return;
      }

      if (event.key === 'ArrowUp') {
        event.preventDefault();
        setFormulaSuggestions((current) => {
          const next = {
            ...current,
            activeIndex: (current.activeIndex - 1 + current.items.length) % current.items.length,
          };
          formulaSuggestionsRef.current = next;
          return next;
        });
        return;
      }

      if (event.key === 'Escape') {
        event.preventDefault();
        setFormulaSuggestions(emptyFormulaSuggestions);
        formulaSuggestionsRef.current = emptyFormulaSuggestions;
        return;
      }

      if (event.key === 'Enter' || event.key === 'Tab') {
        event.preventDefault();
        const selectedSuggestion = currentSuggestions.items[currentSuggestions.activeIndex];

        if (cell && selectedSuggestion) {
          applySuggestionToCell(cell, selectedSuggestion);
        }
      }
    };

    const handleFocusIn = (event) => {
      const cell = getTableDataCell(event.target);

      if (!cell || !editor.contains(cell)) {
        return;
      }

      activeTableCellRef.current = cell;
      formulaEditingCellRef.current = cell;
      prepareTableCellForEdit(cell);
      updateFormulaPickMode(cell.closest('table'), cell);
      updateFormulaSuggestions(cell);
    };

    const handleFocusOut = (event) => {
      const relatedTarget = event.relatedTarget;
      const cell = getTableDataCell(event.target);

      if (!cell || !editor.contains(cell)) {
        return;
      }

      if (relatedTarget?.closest?.('.table-tools') || relatedTarget?.closest?.('.formula-suggestions')) {
        return;
      }

      if (formulaEditingCellRef.current === cell && relatedTarget) {
        const relatedCell = getTableDataCell(relatedTarget);

        if (relatedCell && relatedCell !== cell && canPickCellReference(getCellRawText(cell))) {
          return;
        }
      }

      applyTableCellFormula(cell);

      const table = cell.closest('table');

      if (table) {
        refreshTableFormulas(table);
      }

      formulaEditingCellRef.current = null;
      updateFormulaPickMode(table, null);

      setFormulaSuggestions(emptyFormulaSuggestions);
      formulaSuggestionsRef.current = emptyFormulaSuggestions;
    };

    const handlePaste = (event) => {
      const cell = getTableDataCell(event.target);

      if (!cell || !editor.contains(cell)) {
        return;
      }

      requestAnimationFrame(() => {
        processTableCellPaste(cell);
        activeTableCellRef.current = cell;
      });
    };

    editor.addEventListener('mousedown', handleMouseDown, true);
    editor.addEventListener('mouseup', handlePointerUp);
    editor.addEventListener('input', handleInput);
    editor.addEventListener('keydown', handleKeyDown, true);
    editor.addEventListener('focusin', handleFocusIn);
    editor.addEventListener('focusout', handleFocusOut);
    editor.addEventListener('paste', handlePaste);
    document.addEventListener('selectionchange', handleSelectionChange);

    return () => {
      editor.removeEventListener('mousedown', handleMouseDown, true);
      editor.removeEventListener('mouseup', handlePointerUp);
      editor.removeEventListener('input', handleInput);
      editor.removeEventListener('keydown', handleKeyDown, true);
      editor.removeEventListener('focusin', handleFocusIn);
      editor.removeEventListener('focusout', handleFocusOut);
      editor.removeEventListener('paste', handlePaste);
      document.removeEventListener('selectionchange', handleSelectionChange);
    };
  }, [selectedDocument?.id, isNote, isCommercial]);

  const shouldShowPersistedEditor =
    selectedDocument &&
    needsExplicitSave(selectedDocument.type) &&
    (!showHistory || selectedDocument.saved);
  const shouldShowEditor =
    selectedDocument &&
    (!needsExplicitSave(selectedDocument.type) || shouldShowPersistedEditor);
  const showHistoryEmpty =
    showHistory &&
    needsExplicitSave(currentPage) &&
    !shouldShowEditor;

  return (
    <main className={`app ${currentPage === 'home' ? 'app-home' : ''}`}>
      <section className="hero">
        <div>
          <p className="eyebrow">Textos App</p>
          <h1>
            {currentPage === 'home' ? 'Início' : pageLabels[currentPage]}
          </h1>
          {currentPage === 'home' && (
            <p className="hero-subtitle">Textos, notas, orçamentos e pedidos.</p>
          )}
        </div>
        {currentPage !== 'home' && (
          <div className="page-actions">
            <button className="secondary-action-button" onClick={handleBackToHome}>
              Voltar
            </button>
            <button className="history-button" onClick={handleToggleHistory} type="button">
              {showHistory ? 'Fechar histórico' : 'Histórico'}
            </button>
            <button
              className="primary-button"
              onClick={() =>
                currentPage === 'budget' ? handleRequestNewBudget() : handleRequestNewDocument()
              }
              type="button"
            >
              Novo
            </button>
          </div>
        )}
      </section>

      {currentPage === 'home' ? (
        <section className="home-layout">
          <div className="month-calendar" aria-label="Calendario do mes atual">
            <strong>{formatMonth(today)}</strong>
            <div className="week-days">
              {['D', 'S', 'T', 'Q', 'Q', 'S', 'S'].map((day, index) => (
                <span key={`${day}-${index}`}>{day}</span>
              ))}
            </div>
            <div className="month-days">
              {currentMonthDays.map((day, index) => (
                <span
                  className={day === today.getDate() ? 'selected-day' : ''}
                  key={`${day ?? 'blank'}-${index}`}
                >
                  {day}
                </span>
              ))}
            </div>
          </div>

          <div className="home-cards">
            {pages.map((page) => (
              <article className={`home-card ${page.id}`} key={page.id}>
                <span>{page.title}</span>
                <strong>
                  {
                    documents.filter(
                      (document) => document.type === page.id && document.saved,
                    ).length
                  }
                </strong>
                <p>{page.description}</p>
                <div className="home-card-actions">
                  <button onClick={() => handleOpenPageHistory(page.id)} type="button">
                    Histórico
                  </button>
                  <button onClick={() => handleRequestNewFromHome(page.id)} type="button">
                    Novo
                  </button>
                </div>
              </article>
            ))}
          </div>
        </section>
      ) : (
      <section className={`workspace ${showHistory ? '' : 'workspace-single'}`}>
        {showHistory && (
        <aside className="documents-panel">
          <div className="panel-header">
            <h2>{historyLabels[currentPage]}</h2>
            <span>{filteredDocuments.length}</span>
          </div>

          <div className="search-panel">
            <label>
              Pesquisar no histórico
              <input
                onChange={(event) => setSearchTerm(event.target.value)}
                placeholder="Digite uma palavra"
                type="search"
                value={searchTerm}
              />
            </label>
          </div>

          <div className="documents-list">
            {filteredDocuments.map((document) => (
              <article
                className={`document-card ${document.id === selectedDocument?.id ? 'active' : ''}`}
                key={document.id}
              >
                <button
                  className="document-card-body"
                  onClick={() => handleSelectDocument(document.id)}
                  type="button"
                >
                  <strong>{document.title}</strong>
                  <span className={`document-type ${document.type}`}>
                    {document.type === 'note'
                      ? 'Nota'
                      : document.type === 'budget'
                        ? 'Orçamento'
                        : document.type === 'order'
                          ? 'Pedido'
                          : 'Texto'}
                  </span>
                  {document.reminderDate && (
                    <small className="reminder-label">
                      Lembrete: {formatReminderDate(document.reminderDate)}
                    </small>
                  )}
                  <small>Atualizado em {formatDate(document.updatedAt)}</small>
                </button>
                <button
                  className="document-card-delete"
                  onClick={() => handleDeleteDocument(document.id)}
                  type="button"
                >
                  Excluir
                </button>
              </article>
            ))}

            {filteredDocuments.length === 0 && (
              <p className="empty-search">Nenhum item encontrado no histórico.</p>
            )}
          </div>
        </aside>
        )}

        {shouldShowEditor ? (
        <section className={`editor-panel ${isCommercial ? 'commercial-panel' : ''}`}>
          <label className="title-field">
            {isNote
              ? 'Titulo da nota'
              : selectedDocument?.type === 'budget'
                ? 'Titulo do orçamento'
                : selectedDocument?.type === 'order'
                  ? 'Titulo do pedido'
                  : 'Titulo do texto'}
            <input
              type="text"
              value={selectedDocument?.title ?? ''}
              onChange={(event) => updateSelectedDocument({ title: event.target.value })}
              placeholder={isNote ? 'Digite o titulo da nota' : 'Digite um titulo'}
            />
          </label>

          {isCommercial ? (
            <div className="commercial-document">
              <div className="commercial-header">
                <div className="logo-picker">
                  <button
                    className="logo-upload"
                    onClick={() => logoInputRef.current?.click()}
                    type="button"
                  >
                    {selectedDocument.commercialData.logoImage ? (
                      <img
                        alt="Logo da empresa"
                        className="logo-preview"
                        src={selectedDocument.commercialData.logoImage}
                      />
                    ) : (
                      <span className="logo-placeholder">
                        {selectedDocument.commercialData.logoText}
                      </span>
                    )}
                  </button>
                  <input
                    accept="image/png,image/jpeg,image/webp"
                    hidden
                    onChange={handleLogoUpload}
                    ref={logoInputRef}
                    type="file"
                  />
                  <small>Tamanho ideal: 400×120 px</small>
                  <div className="logo-actions">
                    <button onClick={() => logoInputRef.current?.click()} type="button">
                      Escolher imagem
                    </button>
                    {selectedDocument.commercialData.logoImage && (
                      <button onClick={handleRemoveLogo} type="button">
                        Remover
                      </button>
                    )}
                  </div>
                  {!selectedDocument.commercialData.logoImage && (
                    <input
                      aria-label="Texto da logo"
                      className="logo-text-input"
                      onChange={(event) => updateCommercialData({ logoText: event.target.value })}
                      placeholder="Texto da logo"
                      value={selectedDocument.commercialData.logoText}
                    />
                  )}
                </div>
                <input
                  aria-label="Nome da empresa"
                  className="company-input"
                  onChange={(event) => updateCommercialData({ companyName: event.target.value })}
                  value={selectedDocument.commercialData.companyName}
                />
                <label className="company-details-field">
                  Dados adicionais da empresa
                  <textarea
                    onChange={(event) =>
                      updateCommercialData({ companyDetails: event.target.value })
                    }
                    placeholder="CNPJ, endereço, telefone, e-mail..."
                    rows={3}
                    value={selectedDocument.commercialData.companyDetails ?? ''}
                  />
                </label>
              </div>

              <div
                className={`commercial-table-wrapper sticky-description ${
                  hasCodeBeforeDescription ? 'has-code-before-description' : ''
                }`}
                ref={commercialTableRef}
                style={
                  hasCodeBeforeDescription
                    ? { '--code-col-width': `${codeColumnWidth}px` }
                    : undefined
                }
              >
                <table className="commercial-table">
                  <thead>
                    <tr>
                      {commercialColumns
                        .filter((column) =>
                          selectedDocument.commercialData.visibleColumns.includes(column.key),
                        )
                        .map((column) => (
                          <th
                            className={`column-${column.key}${
                              column.key === 'description' ? ' sticky-col-description' : ''
                            }${column.key === 'code' ? ' sticky-col-code' : ''}`}
                            key={column.key}
                          >
                            <span>{column.label}</span>
                            <button
                              onClick={() => handleRemoveCommercialColumn(column.key)}
                              title={`Excluir coluna ${column.label}`}
                              type="button"
                            >
                              Excluir
                            </button>
                          </th>
                        ))}
                    </tr>
                  </thead>
                  <tbody>
                    {selectedDocument.commercialData.rows.map((row) => (
                      <tr key={row.id}>
                        {selectedDocument.commercialData.visibleColumns.includes('code') && (
                          <td className="column-code sticky-col-code">
                            <input
                              className="cell-input cell-compact"
                              onChange={(event) =>
                                updateCommercialRow(row.id, 'code', event.target.value)
                              }
                              size={getInputSize(row.code, 3, 10)}
                              type="text"
                              value={row.code}
                            />
                          </td>
                        )}
                        {selectedDocument.commercialData.visibleColumns.includes('description') && (
                          <td className="column-description sticky-col-description">
                            {selectedDocument?.type === 'budget' && savedDescriptions.length > 0 && (
                              <datalist id="budget-saved-descriptions">
                                {savedDescriptions.map((item) => (
                                  <option key={item.id} value={item.description} />
                                ))}
                              </datalist>
                            )}
                            <input
                              className="cell-input cell-expand"
                              list={
                                selectedDocument?.type === 'budget' && savedDescriptions.length > 0
                                  ? 'budget-saved-descriptions'
                                  : undefined
                              }
                              onBlur={(event) =>
                                applySavedDescriptionToRow(row.id, event.target.value)
                              }
                              onChange={(event) =>
                                updateCommercialRow(row.id, 'description', event.target.value)
                              }
                              size={getInputSize(row.description, 12, 40)}
                              type="text"
                              value={row.description}
                            />
                          </td>
                        )}
                        {selectedDocument.commercialData.visibleColumns.includes('unit') && (
                          <td className="column-unit">
                            <select
                              className="cell-input cell-compact"
                              onChange={(event) =>
                                updateCommercialRow(row.id, 'unit', event.target.value)
                              }
                              value={row.unit}
                            >
                              <option value=""></option>
                              <option value="UN">UN</option>
                              <option value="CX">CX</option>
                              <option value="KG">KG</option>
                              <option value="M">M</option>
                              <option value="M2">M²</option>
                              <option value="L">L</option>
                            </select>
                          </td>
                        )}
                        {selectedDocument.commercialData.visibleColumns.includes('quantity') && (
                          <td className="column-quantity">
                            <input
                              className="cell-input cell-compact cell-number"
                              min="0"
                              onChange={(event) =>
                                updateCommercialRow(row.id, 'quantity', event.target.value)
                              }
                              placeholder="0"
                              size={getInputSize(row.quantity, 2, 8)}
                              type="number"
                              value={row.quantity}
                            />
                          </td>
                        )}
                        {selectedDocument.commercialData.visibleColumns.includes('unitPrice') && (
                          <td className="column-unitPrice">
                            <input
                              className="cell-input cell-compact cell-currency"
                              inputMode="decimal"
                              onBlur={() => {
                                updateCommercialRow(
                                  row.id,
                                  'unitPrice',
                                  normalizeUnitPrice(unitPriceDraft),
                                );
                                setEditingUnitPriceId(null);
                                setUnitPriceDraft('');
                              }}
                              onChange={(event) => setUnitPriceDraft(event.target.value)}
                              onFocus={() => {
                                setEditingUnitPriceId(row.id);
                                setUnitPriceDraft(
                                  normalizeUnitPrice(row.unitPrice).replace('.', ','),
                                );
                              }}
                              placeholder="R$ 0,00"
                              type="text"
                              value={
                                editingUnitPriceId === row.id
                                  ? unitPriceDraft
                                  : formatUnitPrice(row.unitPrice)
                              }
                            />
                          </td>
                        )}
                        {selectedDocument.commercialData.visibleColumns.includes('total') && (
                          <td className="column-total total-cell">
                            {formatCurrency(getCommercialTotal(row))}
                          </td>
                        )}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="commercial-summary">
                {isCommercial && (
                  <div className="export-actions">
                    <button className="primary-button budget-save-button" onClick={handleSaveCommercial} type="button">
                      Salvar
                    </button>
                    {selectedDocument?.type === 'budget' && (
                      <>
                        <button className="export-button preview" onClick={handleOpenBudgetPreview} type="button">
                          Visualizar
                        </button>
                        <button className="export-button" onClick={handleExportPdf} type="button">
                          Salvar PDF
                        </button>
                        <button className="export-button excel" onClick={handleExportExcel} type="button">
                          Salvar Excel
                        </button>
                        <button
                          className="export-button template"
                          onClick={() => setShowSaveTemplateModal(true)}
                          type="button"
                        >
                          Salvar modelo
                        </button>
                        <button
                          className="export-button descriptions"
                          onClick={handleSaveDescriptionsFromBudget}
                          type="button"
                        >
                          Salvar descrições
                        </button>
                        <button
                          className="export-button descriptions"
                          onClick={() => openDescriptionPicker('insert')}
                          type="button"
                        >
                          Inserir descrições
                        </button>
                      </>
                    )}
                  </div>
                )}
                <button onClick={handleAddCommercialRow} type="button">
                  Adicionar linha
                </button>
                <button onClick={handleRestoreCommercialColumns} type="button">
                  Restaurar colunas
                </button>
                <strong>
                  Total geral:{' '}
                  {formatCurrency(
                    selectedDocument.commercialData.rows.reduce(
                      (sum, row) => sum + getCommercialTotal(row),
                      0,
                    ),
                  )}
                </strong>
              </div>
            </div>
          ) : (
            <>
              {!isNote && (
            <div className="toolbar" aria-label="Ferramentas de formatacao">
              <div className="toolbar-group">
                <label>
                  Fonte
                  <select onChange={(event) => applyFormat('fontName', event.target.value)}>
                    {fontOptions.map((font) => (
                      <option key={font} value={font}>
                        {font}
                      </option>
                    ))}
                  </select>
                </label>

                <label>
                  Tamanho
                  <select defaultValue="16" onChange={(event) => applyFontSize(event.target.value)}>
                    {fontSizeOptions.map((size) => (
                      <option key={size} value={size}>
                        {size}px
                      </option>
                    ))}
                  </select>
                </label>

                <label>
                  Estilo
                  <select onChange={(event) => applyFormat('formatBlock', event.target.value)}>
                    <option value="<p>">Paragrafo</option>
                    <option value="<h1>">Titulo grande</option>
                    <option value="<h2>">Titulo</option>
                    <option value="<h3>">Subtitulo</option>
                    <option value="<blockquote>">Citacao</option>
                  </select>
                </label>

                <label className="color-field">
                  Cor
                  <input
                    defaultValue="#111827"
                    onChange={(event) => applyFormat('foreColor', event.target.value)}
                    type="color"
                  />
                </label>
              </div>

              <div className="toolbar-group">
                <button
                  aria-pressed={formatStates.bold}
                  className={formatStates.bold ? 'active' : ''}
                  onClick={() => applyFormat('bold')}
                  type="button"
                >
                  Negrito
                </button>
                <button
                  aria-pressed={formatStates.italic}
                  className={formatStates.italic ? 'active' : ''}
                  onClick={() => applyFormat('italic')}
                  type="button"
                >
                  Italico
                </button>
                <button
                  aria-pressed={formatStates.underline}
                  className={formatStates.underline ? 'active' : ''}
                  onClick={() => applyFormat('underline')}
                  type="button"
                >
                  Sublinhado
                </button>
                <button
                  aria-pressed={formatStates.unorderedList}
                  className={formatStates.unorderedList ? 'active' : ''}
                  onClick={() => applyFormat('insertUnorderedList')}
                  type="button"
                >
                  Marcadores
                </button>
                <button
                  aria-pressed={formatStates.orderedList}
                  className={formatStates.orderedList ? 'active' : ''}
                  onClick={() => applyFormat('insertOrderedList')}
                  type="button"
                >
                  Lista numerada
                </button>
              </div>

              <div className="toolbar-group table-tools">
                {!showTableTools ? (
                  <button onClick={() => setShowTableTools(true)} type="button">
                    Criar tabela
                  </button>
                ) : (
                  <>
                    <label>
                      Linhas
                      <input
                        max="12"
                        min="1"
                        onChange={(event) => setTableRows(event.target.value)}
                        type="number"
                        value={tableRows}
                      />
                    </label>
                    <label>
                      Colunas
                      <input
                        max="8"
                        min="1"
                        onChange={(event) => setTableColumns(event.target.value)}
                        type="number"
                        value={tableColumns}
                      />
                    </label>
                    <button onClick={handleInsertTable} type="button">
                      Inserir tabela
                    </button>
                    <button onClick={() => setShowFormulaPicker((isOpen) => !isOpen)} type="button">
                      Inserir função
                    </button>
                    {showFormulaPicker &&
                      excelFunctions.map((formulaItem) => (
                        <button
                          className="formula-option"
                          key={formulaItem.id}
                          onMouseDown={(event) => event.preventDefault()}
                          onClick={() => handleInsertTextTableFunction(formulaItem)}
                          type="button"
                        >
                          <strong>{formulaItem.label}</strong>
                          <span>{formulaItem.description}</span>
                        </button>
                      ))}
                    <button
                      className="table-tools-cancel"
                      onClick={() => {
                        setShowTableTools(false);
                        setShowFormulaPicker(false);
                      }}
                      type="button"
                    >
                      Cancelar
                    </button>
                  </>
                )}
              </div>

            </div>
              )}

              <div
                aria-label="Editor de texto"
                className={`editor ${isNote ? 'note-editor' : ''}`}
                contentEditable
                ref={editorRef}
                suppressContentEditableWarning
              />

              {formulaSuggestions.open && (
                <ul
                  className="formula-suggestions"
                  onMouseDown={(event) => event.preventDefault()}
                  style={{
                    top: formulaSuggestions.top,
                    left: formulaSuggestions.left,
                    width: formulaSuggestions.width,
                  }}
                >
                  {formulaSuggestions.items.map((formulaItem, index) => (
                    <li
                      className={index === formulaSuggestions.activeIndex ? 'active' : ''}
                      key={formulaItem.id}
                      onClick={() => {
                        const cell = getActiveTableCell(editorRef.current, activeTableCellRef.current);

                        if (cell) {
                          applySuggestionToCell(cell, formulaItem);
                        }
                      }}
                    >
                      <strong>{formulaItem.label}</strong>
                      <span>{formulaItem.description}</span>
                    </li>
                  ))}
                </ul>
              )}
            </>
          )}

          <div className="actions">
            {selectedDocument?.type === 'text' && (
              <div className="text-export-actions">
                <button className="export-button preview" onClick={handleOpenTextPreview} type="button">
                  Visualizar
                </button>
                <button className="export-button" onClick={handleExportTextPdf} type="button">
                  Salvar PDF
                </button>
                <button className="export-button excel" onClick={handleExportTextExcel} type="button">
                  Salvar Excel
                </button>
              </div>
            )}
            {isNote && (
              <button
                className="reminder-button"
                onClick={() => setShowReminderPicker((isOpen) => !isOpen)}
                type="button"
              >
                Lembrete
              </button>
            )}
            <button className="secondary-button" onClick={handleDelete} type="button">
              Excluir
            </button>
            <button className="primary-button" onClick={handleSave} type="button">
              {isNote ? 'Salvar nota' : 'Salvar texto'}
            </button>
          </div>

          {isNote && showReminderPicker && (
            <div className="reminder-panel">
              <label>
                Data do lembrete
                <input
                  onChange={(event) => setReminderDraft(event.target.value)}
                  type="date"
                  value={reminderDraft}
                />
              </label>
              <button className="reminder-button" onClick={handleSetReminder} type="button">
                Definir
              </button>
            </div>
          )}
        </section>
        ) : showHistoryEmpty ? (
        <section className="editor-panel empty-editor">
          <p>
            {currentPage === 'budget'
              ? 'Selecione um orçamento no histórico ou crie um novo.'
              : currentPage === 'note'
                ? 'Selecione uma nota no histórico ou crie uma nova.'
                : currentPage === 'order'
                  ? 'Selecione um pedido no histórico ou crie um novo.'
                  : currentPage === 'text'
                    ? 'Selecione um texto no histórico ou crie um novo.'
                    : 'Selecione um item no histórico ou crie um novo.'}
          </p>
        </section>
        ) : null}
      </section>
      )}
      {showTextPreview && textExportData && selectedDocument?.type === 'text' && (
        <TextPreview
          exportData={textExportData}
          onClose={() => setShowTextPreview(false)}
          onExportExcel={handleExportTextExcel}
          onExportPdf={handleExportTextPdf}
        />
      )}

      {showBudgetPreview && selectedDocument?.type === 'budget' && (
        <CommercialPreview
          commercialColumns={commercialColumns}
          document={selectedDocument}
          formatCurrency={formatCurrency}
          getCommercialTotal={getCommercialTotal}
          onClose={() => setShowBudgetPreview(false)}
          onExportExcel={handleExportExcel}
          onExportPdf={handleExportPdf}
        />
      )}

      {showTemplatePicker && (
        <div className="preview-overlay" onClick={() => setShowTemplatePicker(false)} role="presentation">
          <section
            aria-labelledby="template-picker-title"
            className="preview-modal template-modal"
            onClick={(event) => event.stopPropagation()}
            role="dialog"
          >
            <header className="preview-header">
              <div>
                <p className="preview-eyebrow">Novo orçamento</p>
                <h2 id="template-picker-title">Selecionar modelo</h2>
              </div>
              <button className="preview-close" onClick={() => setShowTemplatePicker(false)} type="button">
                Fechar
              </button>
            </header>

            <div className="template-picker-list">
              <button
                className="template-option blank"
                onClick={() => handleCreateBudgetWithTemplate(null)}
                type="button"
              >
                <strong>Em branco</strong>
                <span>Começar sem modelo</span>
              </button>

              {budgetTemplates.map((template) => (
                <button
                  className="template-option"
                  key={template.id}
                  onClick={() => handleCreateBudgetWithTemplate(template)}
                  type="button"
                >
                  <strong>{template.name}</strong>
                  <span>{template.companyName}</span>
                </button>
              ))}

              {budgetTemplates.length === 0 && (
                <p className="template-empty">Nenhum modelo salvo ainda. Use &quot;Salvar modelo&quot; no editor.</p>
              )}

              {savedDescriptions.length > 0 && (
                <div className="template-descriptions-section">
                  <p className="template-section-title">Descrições salvas</p>
                  <button
                    className="template-option descriptions"
                    onClick={() => openDescriptionPicker('create')}
                    type="button"
                  >
                    <strong>Usar descrições salvas</strong>
                    <span>{savedDescriptions.length} descrição(ões) disponível(is)</span>
                  </button>
                </div>
              )}
            </div>
          </section>
        </div>
      )}

      {showDescriptionPicker && (
        <div className="preview-overlay" onClick={() => setShowDescriptionPicker(false)} role="presentation">
          <section
            aria-labelledby="description-picker-title"
            className="preview-modal template-modal description-picker-modal"
            onClick={(event) => event.stopPropagation()}
            role="dialog"
          >
            <header className="preview-header">
              <div>
                <p className="preview-eyebrow">Descrições salvas</p>
                <h2 id="description-picker-title">
                  {descriptionPickerMode === 'create'
                    ? 'Criar orçamento com descrições'
                    : 'Inserir descrições'}
                </h2>
              </div>
              <button className="preview-close" onClick={() => setShowDescriptionPicker(false)} type="button">
                Fechar
              </button>
            </header>

            <div className="description-picker-list">
              {savedDescriptions.length === 0 && (
                <p className="template-empty">Nenhuma descrição salva ainda.</p>
              )}

              {savedDescriptions.map((item) => (
                <label className="description-picker-item" key={item.id}>
                  <input
                    checked={selectedDescriptionIds.includes(item.id)}
                    onChange={() => toggleDescriptionSelection(item.id)}
                    type="checkbox"
                  />
                  <span className="description-picker-content">
                    <strong>{item.description}</strong>
                    <span>
                      {[item.code, item.unit, item.unitPrice !== '0.00' ? formatUnitPrice(item.unitPrice) : '']
                        .filter(Boolean)
                        .join(' · ') || 'Sem código/unidade/preço'}
                    </span>
                  </span>
                  <button
                    className="description-picker-delete"
                    onClick={() => handleDeleteSavedDescription(item.id)}
                    type="button"
                  >
                    Excluir
                  </button>
                </label>
              ))}
            </div>

            <footer className="preview-actions preview-actions-three">
              <button className="secondary-action-button" onClick={() => setShowDescriptionPicker(false)} type="button">
                Cancelar
              </button>
              <button
                className="export-button descriptions"
                onClick={() => setSelectedDescriptionIds(savedDescriptions.map((item) => item.id))}
                type="button"
              >
                Selecionar todas
              </button>
              <button className="primary-button" onClick={handleInsertSelectedDescriptions} type="button">
                {descriptionPickerMode === 'create' ? 'Criar orçamento' : 'Inserir selecionadas'}
              </button>
            </footer>
          </section>
        </div>
      )}

      {showSaveTemplateModal && (
        <div className="preview-overlay" onClick={() => setShowSaveTemplateModal(false)} role="presentation">
          <section
            aria-labelledby="save-template-title"
            className="preview-modal template-modal"
            onClick={(event) => event.stopPropagation()}
            role="dialog"
          >
            <header className="preview-header">
              <div>
                <p className="preview-eyebrow">Modelo de orçamento</p>
                <h2 id="save-template-title">Salvar modelo</h2>
              </div>
              <button className="preview-close" onClick={() => setShowSaveTemplateModal(false)} type="button">
                Fechar
              </button>
            </header>

            <div className="template-save-form">
              <p>Serão salvos: logo, nome da empresa e dados adicionais.</p>
              <label>
                Nome do modelo
                <input
                  onChange={(event) => setTemplateNameDraft(event.target.value)}
                  placeholder="Ex.: Empresa principal"
                  type="text"
                  value={templateNameDraft}
                />
              </label>
            </div>

            <footer className="preview-actions preview-actions-three">
              <button className="secondary-action-button" onClick={() => setShowSaveTemplateModal(false)} type="button">
                Cancelar
              </button>
              <button className="export-button template" onClick={handleSaveTemplate} type="button">
                Salvar modelo
              </button>
            </footer>
          </section>
        </div>
      )}
    </main>
  );
}

export default App;
