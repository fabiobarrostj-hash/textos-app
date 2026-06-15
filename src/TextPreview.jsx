function TextPreview({ exportData, onClose, onExportExcel, onExportPdf }) {
  return (
    <div className="preview-overlay" onClick={onClose} role="presentation">
      <section
        aria-labelledby="text-preview-title"
        className="preview-modal text-preview-modal"
        onClick={(event) => event.stopPropagation()}
        role="dialog"
      >
        <header className="preview-header">
          <div>
            <p className="preview-eyebrow">Visualização do texto</p>
            <h2 id="text-preview-title">Pré-visualização</h2>
          </div>
          <button className="preview-close" onClick={onClose} type="button">
            Fechar
          </button>
        </header>

        <div className="preview-document text-preview-document">
          {exportData.title && <h3 className="text-preview-title">{exportData.title}</h3>}
          <div
            className="text-preview-content"
            dangerouslySetInnerHTML={{ __html: exportData.html }}
          />
        </div>

        <footer className="preview-actions preview-actions-three">
          <button className="secondary-button" onClick={onClose} type="button">
            Fechar
          </button>
          <button className="export-button" onClick={onExportPdf} type="button">
            Salvar PDF
          </button>
          <button className="export-button excel" onClick={onExportExcel} type="button">
            Salvar Excel
          </button>
        </footer>
      </section>
    </div>
  );
}

export default TextPreview;
