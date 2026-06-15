import { getCommercialPreviewData } from './commercialExport.js';

function CommercialPreview({
  document,
  commercialColumns,
  formatCurrency,
  getCommercialTotal,
  onClose,
  onExportExcel,
  onExportPdf,
}) {
  const preview = getCommercialPreviewData(
    document,
    commercialColumns,
    formatCurrency,
    getCommercialTotal,
  );

  return (
    <div className="preview-overlay" onClick={onClose} role="presentation">
      <section
        aria-labelledby="budget-preview-title"
        className="preview-modal"
        onClick={(event) => event.stopPropagation()}
        role="dialog"
      >
        <header className="preview-header">
          <div>
            <p className="preview-eyebrow">Visualização do orçamento</p>
            <h2 id="budget-preview-title">Pré-visualização</h2>
          </div>
          <button className="preview-close" onClick={onClose} type="button">
            Fechar
          </button>
        </header>

        <div className="preview-document">
          <div className="preview-brand">
            {preview.commercialData.logoImage ? (
              <img
                alt="Logo"
                className="preview-logo"
                src={preview.commercialData.logoImage}
              />
            ) : (
              <span className="preview-logo-text">{preview.commercialData.logoText}</span>
            )}
            <strong>{preview.commercialData.companyName}</strong>
            {preview.companyDetailLines.length > 0 && (
              <div className="preview-company-details">
                {preview.companyDetailLines.map((line) => (
                  <p key={line}>{line}</p>
                ))}
              </div>
            )}
          </div>

          <div className="preview-table-wrapper">
            <table className="preview-table">
              <thead>
                <tr>
                  {preview.visibleColumns.map((column) => (
                    <th key={column.key}>{column.label}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {preview.rows.map((row, index) => (
                  <tr key={`preview-row-${index}`}>
                    {row.map((value, cellIndex) => (
                      <td key={`preview-cell-${index}-${cellIndex}`}>{value || '—'}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr>
                  {preview.visibleColumns.length > 1 ? (
                    <>
                      <td colSpan={preview.visibleColumns.length - 1}>Total geral</td>
                      <td>{formatCurrency(preview.total)}</td>
                    </>
                  ) : (
                    <td>Total geral: {formatCurrency(preview.total)}</td>
                  )}
                </tr>
              </tfoot>
            </table>
          </div>
        </div>

        <footer className="preview-actions preview-actions-three">
          <button className="secondary-action-button" onClick={onClose} type="button">
            Voltar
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

export default CommercialPreview;
