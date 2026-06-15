import { useEffect, useMemo, useRef, useState } from 'react';
import CommercialPreview from './CommercialPreview.jsx';
import { exportCommercialExcel, exportCommercialPdf } from './commercialExport.js';

const STORAGE_KEY = 'textos-app-documents';
const TEMPLATES_STORAGE_KEY = 'textos-app-budget-templates';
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
  saved: type !== 'budget',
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
      return [createDocument()];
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
        saved: document.type === 'budget' ? (document.saved ?? true) : true,
      }));

      return normalizedDocuments.length > 0 ? normalizedDocuments : [createDocument()];
    } catch {
      return [createDocument()];
    }
  });
  const [currentPage, setCurrentPage] = useState('home');
  const [selectedId, setSelectedId] = useState(() => documents[0]?.id);
  const [tableRows, setTableRows] = useState(3);
  const [tableColumns, setTableColumns] = useState(3);
  const [showReminderPicker, setShowReminderPicker] = useState(false);
  const [reminderDraft, setReminderDraft] = useState(toDateInputValue(new Date()));
  const [searchTerm, setSearchTerm] = useState('');
  const [showHistory, setShowHistory] = useState(false);
  const [showBudgetPreview, setShowBudgetPreview] = useState(false);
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
  const [editingUnitPriceId, setEditingUnitPriceId] = useState(null);
  const [unitPriceDraft, setUnitPriceDraft] = useState('');
  const [budgetBaseline, setBudgetBaseline] = useState('');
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
    () => pageDocuments.filter((document) => document.type !== 'budget' || document.saved),
    [pageDocuments],
  );
  const isBudgetDirty = useMemo(() => {
    if (!isBudget || !selectedDocument) {
      return false;
    }

    return serializeBudgetDocument(selectedDocument) !== budgetBaseline;
  }, [isBudget, selectedDocument, budgetBaseline]);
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
      (document) => document.type !== 'budget' || document.saved,
    );
    localStorage.setItem(STORAGE_KEY, JSON.stringify(persistedDocuments));
  }, [documents]);

  useEffect(() => {
    localStorage.setItem(TEMPLATES_STORAGE_KEY, JSON.stringify(budgetTemplates));
  }, [budgetTemplates]);

  useEffect(() => {
    if (selectedDocument?.type === 'budget') {
      setBudgetBaseline(serializeBudgetDocument(selectedDocument));
      return;
    }

    setBudgetBaseline('');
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
  }, [selectedDocument?.id, selectedDocument?.reminderDate]);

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
              ...(document.type === 'budget' ? {} : { updatedAt: new Date().toISOString() }),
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
    if (currentPage === 'budget' && !confirmBudgetLeave()) {
      return;
    }

    setShowTemplatePicker(true);
  };

  const handleCreateBudgetWithTemplate = (budgetTemplate = null) => {
    handleCreateDocument('budget', budgetTemplate);
    setShowTemplatePicker(false);
  };

  const discardBudgetChanges = () => {
    if (!selectedDocument || selectedDocument.type !== 'budget') {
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

  const confirmBudgetLeave = () => {
    if (!selectedDocument || selectedDocument.type !== 'budget') {
      return true;
    }

    if (!isBudgetDirty) {
      if (!selectedDocument.saved) {
        discardBudgetChanges();
      }

      return true;
    }

    if (!window.confirm('Deseja sair sem salvar as alterações?')) {
      return false;
    }

    discardBudgetChanges();
    return true;
  };

  const handleOpenBudgetHistory = () => {
    setCurrentPage('budget');
    setShowHistory(true);
    setSearchTerm('');
    setSelectedId(null);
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

  const handleCreateNote = () => {
    handleCreateDocument('note');
  };

  const handleCreateCommercialDocument = (type) => {
    handleCreateDocument(type);
  };

  const handleOpenPage = (pageId) => {
    handleCreateDocument(pageId);
  };

  const handleToggleHistory = () => {
    if (!showHistory && currentPage === 'budget') {
      if (!confirmBudgetLeave()) {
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
    if (!confirmBudgetLeave()) {
      return;
    }

    setCurrentPage('home');
    setShowHistory(false);
    setSearchTerm('');
  };

  const handleSelectDocument = (documentId) => {
    if (documentId === selectedId) {
      return;
    }

    if (!confirmBudgetLeave()) {
      return;
    }

    setSelectedId(documentId);
  };

  const handleSaveBudget = () => {
    if (!selectedDocument || selectedDocument.type !== 'budget') {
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

  const handleSave = () => {
    updateSelectedDocument({
      content: editorRef.current?.innerHTML ?? '',
    });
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
        document.type === documentToDelete.type && (document.type !== 'budget' || document.saved),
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
    const cells = Array.from({ length: columns }, () => '<td><br></td>').join('');
    const tableBody = Array.from({ length: rows }, () => `<tr>${cells}</tr>`).join('');

    applyFormat('insertHTML', `<table><tbody>${tableBody}</tbody></table><p><br></p>`);
  };

  const shouldShowBudgetEditor =
    selectedDocument?.type === 'budget' && (!showHistory || selectedDocument.saved);
  const shouldShowEditor =
    selectedDocument && (selectedDocument.type !== 'budget' || shouldShowBudgetEditor);
  const showBudgetHistoryEmpty = currentPage === 'budget' && showHistory && !shouldShowBudgetEditor;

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
                currentPage === 'budget' ? handleRequestNewBudget() : handleCreateDocument(currentPage)
              }
            >
              {currentPage === 'budget' ? 'Novo' : createLabels[currentPage]}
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
            {pages.map((page) =>
              page.id === 'budget' ? (
                <article className="home-card budget" key={page.id}>
                  <span>{page.title}</span>
                  <strong>
                    {documents.filter((document) => document.type === 'budget' && document.saved).length}
                  </strong>
                  <p>{page.description}</p>
                  <div className="home-card-actions">
                    <button onClick={handleOpenBudgetHistory} type="button">
                      Histórico
                    </button>
                    <button onClick={handleRequestNewBudget} type="button">
                      Novo
                    </button>
                  </div>
                </article>
              ) : (
                <button className={`home-card ${page.id}`} key={page.id} onClick={() => handleOpenPage(page.id)}>
                  <span>{page.title}</span>
                  <strong>{documents.filter((document) => document.type === page.id).length}</strong>
                  <p>{page.description}</p>
                  <small>{page.buttonLabel}</small>
                </button>
              ),
            )}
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
                            <input
                              className="cell-input cell-expand"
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
                {selectedDocument?.type === 'budget' && (
                  <div className="export-actions">
                    <button className="primary-button budget-save-button" onClick={handleSaveBudget} type="button">
                      Salvar
                    </button>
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
                <button onClick={() => applyFormat('bold')} type="button">
                  Negrito
                </button>
                <button onClick={() => applyFormat('italic')} type="button">
                  Italico
                </button>
                <button onClick={() => applyFormat('underline')} type="button">
                  Sublinhado
                </button>
                <button onClick={() => applyFormat('insertUnorderedList')} type="button">
                  Marcadores
                </button>
                <button onClick={() => applyFormat('insertOrderedList')} type="button">
                  Lista numerada
                </button>
              </div>

              <div className="toolbar-group table-tools">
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
                  Criar tabela
                </button>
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
            </>
          )}

          <div className="actions">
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
        ) : showBudgetHistoryEmpty ? (
        <section className="editor-panel empty-editor">
          <p>Selecione um orçamento no histórico ou crie um novo.</p>
        </section>
        ) : null}
      </section>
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
            </div>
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
