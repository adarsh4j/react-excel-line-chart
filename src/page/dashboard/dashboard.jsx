import React, { useEffect, useRef, useState } from "react";
import { Link } from "react-router-dom";
import * as XLSX from "xlsx";
import ReactApexChart from "react-apexcharts";
import "./dashboard.css";

const isNumeric = (value) => {
  if (typeof value === "string" && value.trim() === "") return false;
  return value !== null && value !== undefined && Number.isFinite(Number(value));
};

const buildChartData = ({ fileName, sheet, categoryKey, seriesKeys }) => {
  if (!sheet || !categoryKey || seriesKeys.length === 0) {
    throw new Error("Choose a label column and at least one numeric series to create a chart.");
  }

  const chartRows = sheet.rows.filter(
    (row) =>
      row[categoryKey] !== "" &&
      row[categoryKey] !== null &&
      seriesKeys.some((key) => isNumeric(row[key])),
  );

  if (chartRows.length < 2) {
    throw new Error("The selected columns need at least two rows with labels and numeric values.");
  }

  const categories = chartRows.map((row) => String(row[categoryKey]));
  const series = seriesKeys.map((key) => ({
    name: key,
    data: chartRows.map((row) => (isNumeric(row[key]) ? Number(row[key]) : null)),
  }));

  return {
    categories,
    series,
    fileName,
    sheetName: sheet.name,
    categoryKey,
    seriesKeys,
    options: {
      chart: {
        type: "line",
        height: 380,
        toolbar: {
          show: true,
          tools: { download: true },
          export: { png: { filename: "spreadsheet-line-chart" } },
        },
        zoom: { enabled: false },
        fontFamily: '"Segoe UI", "Aptos", system-ui, sans-serif',
        foreColor: "#667085",
      },
      colors: ["#6759e8", "#107c41", "#f59e0b", "#ec6284", "#3298dc"],
      stroke: { curve: "smooth", width: 3, lineCap: "round" },
      markers: {
        size: 4,
        strokeWidth: 0,
        hover: { size: 6 },
      },
      dataLabels: { enabled: false },
      grid: {
        borderColor: "#edf0f5",
        strokeDashArray: 4,
        padding: { left: 12, right: 18 },
      },
      xaxis: {
        categories,
        axisBorder: { show: false },
        axisTicks: { show: false },
        labels: { rotate: -35, trim: true, hideOverlappingLabels: true },
      },
      yaxis: {
        labels: {
          formatter: (value) => Number(value).toLocaleString(),
        },
      },
      legend: {
        position: "top",
        horizontalAlign: "right",
        fontSize: "13px",
        markers: { radius: 8 },
      },
      tooltip: { shared: true, intersect: false },
      noData: { text: "No chart data available" },
    },
  };
};

const Dashboard = () => {
  const [workbookData, setWorkbookData] = useState(null);
  const [selectedSheetName, setSelectedSheetName] = useState("");
  const [categoryKey, setCategoryKey] = useState("");
  const [selectedSeriesKeys, setSelectedSeriesKeys] = useState([]);
  const [chartData, setChartData] = useState(null);
  const [isDataPreviewOpen, setIsDataPreviewOpen] = useState(false);
  const [error, setError] = useState("");
  const [isLoading, setIsLoading] = useState(false);
  const previewDialogRef = useRef(null);
  const previewTriggerRef = useRef(null);
  const selectedSheet = workbookData?.sheets.find((sheet) => sheet.name === selectedSheetName);
  const seriesOptions = selectedSheet
    ? selectedSheet.numericKeys.filter((key) => key !== categoryKey)
    : [];
  const availableSeries = seriesOptions.filter((key) => selectedSeriesKeys.includes(key));

  useEffect(() => {
    if (!isDataPreviewOpen) return undefined;

    const previousOverflow = document.body.style.overflow;
    const previouslyFocused = document.activeElement;
    document.body.style.overflow = "hidden";
    previewDialogRef.current?.focus();

    const handleDialogKeys = (event) => {
      if (event.key === "Escape") {
        setError("");
        setIsDataPreviewOpen(false);
        return;
      }

      if (event.key !== "Tab" || !previewDialogRef.current) return;

      const focusable = previewDialogRef.current.querySelectorAll(
        'button:not(:disabled), select:not(:disabled), input:not(:disabled), a[href]',
      );
      if (focusable.length === 0) {
        event.preventDefault();
        return;
      }

      const first = focusable[0];
      const last = focusable[focusable.length - 1];
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };

    document.addEventListener("keydown", handleDialogKeys);
    return () => {
      document.body.style.overflow = previousOverflow;
      document.removeEventListener("keydown", handleDialogKeys);
      if (previouslyFocused instanceof HTMLElement) previouslyFocused.focus();
    };
  }, [isDataPreviewOpen]);

  const handleFileUpload = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setError("");
    setWorkbookData(null);
    setSelectedSheetName("");
    setCategoryKey("");
    setSelectedSeriesKeys([]);
    setChartData(null);
    setIsDataPreviewOpen(false);
    setIsLoading(true);

    try {
      const workbook = XLSX.read(await file.arrayBuffer(), { type: "array" });
      if (workbook.SheetNames.length === 0) {
        throw new Error("The workbook does not contain any worksheets.");
      }

      const sheets = workbook.SheetNames.map((name) => {
        const sheet = workbook.Sheets[name];
        const rows = sheet ? XLSX.utils.sheet_to_json(sheet, { defval: "", raw: true }) : [];
        const headers = rows.length > 0 ? Object.keys(rows[0]) : [];
        const numericKeys = headers.filter((key) =>
          rows.some((row) => isNumeric(row[key])),
        );

        return { name, rows, headers, numericKeys };
      });
      const firstSheet =
        sheets.find((sheet) => sheet.headers.length > 1 && sheet.numericKeys.length > 0) ?? sheets[0];
      const firstCategory = firstSheet.headers[0] ?? "";
      const firstSeries = firstSheet.numericKeys.filter((key) => key !== firstCategory);

      setWorkbookData({ fileName: file.name, sheets });
      setSelectedSheetName(firstSheet.name);
      setCategoryKey(firstCategory);
      setSelectedSeriesKeys(firstSeries);

      try {
        setChartData(buildChartData({
          fileName: file.name,
          sheet: firstSheet,
          categoryKey: firstCategory,
          seriesKeys: firstSeries,
        }));
      } catch (chartError) {
        setError(
          chartError instanceof Error
            ? chartError.message
            : "Review the worksheet to choose chart data.",
        );
        setIsDataPreviewOpen(true);
      }
    } catch (uploadError) {
      setWorkbookData(null);
      setIsDataPreviewOpen(false);
      setError(
        uploadError instanceof Error
          ? uploadError.message
          : "We couldn't read this workbook. Please check the file and try again.",
      );
    } finally {
      setIsLoading(false);
      event.target.value = "";
    }
  };

  const handleSheetChange = (event) => {
    const nextSheet = workbookData?.sheets.find((sheet) => sheet.name === event.target.value);
    if (!nextSheet) return;

    const nextCategory = nextSheet.headers[0] ?? "";
    setSelectedSheetName(nextSheet.name);
    setCategoryKey(nextCategory);
    setSelectedSeriesKeys(nextSheet.numericKeys.filter((key) => key !== nextCategory));
    setError("");
  };

  const handleCategoryChange = (event) => {
    setCategoryKey(event.target.value);
    setError("");
  };

  const handleSeriesChange = (key, isSelected) => {
    setSelectedSeriesKeys((currentKeys) =>
      isSelected ? [...currentKeys, key] : currentKeys.filter((currentKey) => currentKey !== key),
    );
    setError("");
  };

  const openDataPreview = () => {
    if (chartData && workbookData) {
      const chartSheet = workbookData.sheets.find((sheet) => sheet.name === chartData.sheetName);
      if (chartSheet) {
        setSelectedSheetName(chartSheet.name);
        setCategoryKey(chartData.categoryKey);
        setSelectedSeriesKeys(chartData.seriesKeys);
      }
    }

    setError("");
    setIsDataPreviewOpen(true);
  };

  const closeDataPreview = () => {
    setError("");
    setIsDataPreviewOpen(false);
  };

  const createChart = () => {
    try {
      setChartData(buildChartData({
        fileName: workbookData.fileName,
        sheet: selectedSheet,
        categoryKey,
        seriesKeys: availableSeries,
      }));
      setError("");
      setIsDataPreviewOpen(false);
    } catch (chartError) {
      setError(
        chartError instanceof Error
          ? chartError.message
          : "Review the worksheet columns and try again.",
      );
    }
  };

  return (
    <main className="dashboard-page">
      <header className="dashboard-nav">
        <Link className="brand" to="/" aria-label="Chartly home">
          <span className="brand-mark" aria-hidden="true">↗</span>
          <span>Chartly</span>
        </Link>
        <Link className="back-link" to="/">
          <span aria-hidden="true">←</span>
          Back to home
        </Link>
      </header>

      <section className="dashboard-content">
        <div className="dashboard-heading">
          <h1>Turn <span className="excel-word">Excel</span> data into a <span>line chart.</span></h1>
          <p>Upload a workbook, or use the sample file to try it. Your data stays in this browser.</p>
        </div>

        <section className="upload-card" aria-label="Upload an Excel workbook">
          <div className="upload-icon" aria-hidden="true">↑</div>
          <div className="upload-copy">
            <h2>Choose a workbook</h2>
            <p>Use a header row, labels first, then one or more numeric columns.</p>
          </div>
          <div className="upload-actions">
            <div className="upload-controls">
              <label className={`upload-button${isLoading ? " is-loading" : ""}`}>
                {isLoading ? "Reading workbook..." : "Choose Excel file"}
                <input
                  type="file"
                  accept=".xlsx,.xls,.xlsm,.xlsb"
                  onChange={handleFileUpload}
                  disabled={isLoading}
                  aria-label="Choose an Excel file"
                />
              </label>
              <a
                className="sample-download"
                href="/chartly-sample.xlsx"
                download
                aria-label="Download sample Excel workbook"
                data-tooltip="Download sample workbook"
              >
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <path d="M12 3v11m0 0 4-4m-4 4-4-4M5 17v3h14v-3" />
                </svg>
              </a>
            </div>
            <span className="file-hint">.xlsx, .xls, .xlsm or .xlsb</span>
          </div>
        </section>

        {error && !workbookData && (
          <div className="upload-error" role="alert">
            <span aria-hidden="true">!</span>
            <p>{error}</p>
          </div>
        )}

        {workbookData && selectedSheet && isDataPreviewOpen && (
          <div
            className="preview-modal-backdrop"
            onMouseDown={(event) => {
              if (event.target === event.currentTarget) closeDataPreview();
            }}
          >
            <section
              ref={previewDialogRef}
              className="preview-modal"
              role="dialog"
              aria-modal="true"
              aria-labelledby="data-preview-title"
              tabIndex={-1}
            >
              <header className="preview-modal-header">
                <div>
                  <span className="eyebrow">DATA PREVIEW</span>
                  <h2 id="data-preview-title">Adjust chart data</h2>
                  <p>{workbookData.fileName} <span aria-hidden="true">·</span> {workbookData.sheets.length} worksheet{workbookData.sheets.length === 1 ? "" : "s"}</p>
                </div>
                <button
                  className="modal-close-button"
                  type="button"
                  aria-label="Close data preview"
                  onClick={closeDataPreview}
                >
                  ×
                </button>
              </header>

              <div className="preview-modal-content">
                {workbookData.sheets.length > 1 && (
                  <label className="preview-field worksheet-field">
                    <span>Worksheet</span>
                    <select value={selectedSheetName} onChange={handleSheetChange}>
                      {workbookData.sheets.map((sheet) => (
                        <option key={sheet.name} value={sheet.name}>{sheet.name}</option>
                      ))}
                    </select>
                  </label>
                )}

                {selectedSheet.headers.length > 0 ? (
                  <>
                    <div className="data-preview-controls">
                      <label className="preview-field">
                        <span>Label / X-axis</span>
                        <select value={categoryKey} onChange={handleCategoryChange}>
                          {selectedSheet.headers.map((header) => (
                            <option key={header} value={header}>{header}</option>
                          ))}
                        </select>
                      </label>

                      <fieldset className="series-field">
                        <legend>Numeric series</legend>
                        {seriesOptions.length > 0 ? (
                          <>
                            <div className="series-options">
                              {seriesOptions.map((key) => (
                                <label className="series-option" key={key}>
                                  <input
                                    type="checkbox"
                                    checked={selectedSeriesKeys.includes(key)}
                                    onChange={(event) => handleSeriesChange(key, event.target.checked)}
                                  />
                                  <span>{key}</span>
                                </label>
                              ))}
                            </div>
                            {availableSeries.length === 0 && (
                              <p className="no-series">Select at least one series.</p>
                            )}
                          </>
                        ) : (
                          <p className="no-series">No numeric columns available for this label.</p>
                        )}
                      </fieldset>
                    </div>

                    <div className="data-table-wrap">
                      <table className="data-preview-table">
                        <thead>
                          <tr>
                            {selectedSheet.headers.map((header) => <th key={header}>{header}</th>)}
                          </tr>
                        </thead>
                        <tbody>
                          {selectedSheet.rows.slice(0, 5).map((row, rowIndex) => (
                            <tr key={`${selectedSheet.name}-${rowIndex}`}>
                              {selectedSheet.headers.map((header) => (
                                <td key={header}>{row[header] === "" ? "—" : String(row[header])}</td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                      {selectedSheet.rows.length === 0 && (
                        <p className="empty-sheet">This worksheet has no tabular data.</p>
                      )}
                    </div>
                  </>
                ) : (
                  <p className="empty-sheet">This worksheet has no tabular data. Choose another worksheet to continue.</p>
                )}

                {error && (
                  <div className="upload-error" role="alert">
                    <span aria-hidden="true">!</span>
                    <p>{error}</p>
                  </div>
                )}
              </div>

              <footer className="data-preview-footer">
                <span>
                  {selectedSheet.rows.length > 0
                    ? `Previewing ${Math.min(selectedSheet.rows.length, 5)} of ${selectedSheet.rows.length} rows`
                    : "No rows to preview"}
                </span>
                <div className="modal-actions">
                  <button className="modal-cancel-button" type="button" onClick={closeDataPreview}>
                    Cancel
                  </button>
                  <button
                    className="create-chart-button"
                    type="button"
                    onClick={createChart}
                    disabled={availableSeries.length === 0}
                  >
                    {chartData ? "Apply changes" : "Create line chart"}
                  </button>
                </div>
              </footer>
            </section>
          </div>
        )}

        {chartData ? (
          <section className="chart-card" aria-label="Generated line chart">
            <div className="chart-card-heading">
              <div>
                <span className="eyebrow">CHART PREVIEW</span>
                <h2>{chartData.series.length === 1 ? chartData.series[0].name : "Worksheet trends"}</h2>
                <p>{chartData.fileName} <span aria-hidden="true">·</span> {chartData.sheetName} <span aria-hidden="true">·</span> {chartData.categories.length} data points</p>
              </div>
              <div className="chart-card-actions">
                <button
                  ref={previewTriggerRef}
                  className="adjust-data-button"
                  type="button"
                  onClick={openDataPreview}
                >
                  Adjust data
                </button>
                <span className="chart-type-badge"><span aria-hidden="true">⌁</span> Line chart</span>
              </div>
            </div>
            <ReactApexChart
              className="chart"
              options={chartData.options}
              series={chartData.series}
              type="line"
              height={380}
            />
          </section>
        ) : workbookData ? (
          <section className="chart-empty">
            <h2>Choose data to chart</h2>
            <p>{error || "Review worksheet columns to create a line chart."}</p>
            <button className="adjust-data-button" type="button" onClick={openDataPreview}>
              Review data
            </button>
          </section>
        ) : workbookData ? (
          <section className="chart-empty">
            <h2>Review worksheet data</h2>
            <p>{error || "Choose the worksheet columns to create a line chart."}</p>
            <button className="adjust-data-button" type="button" onClick={openDataPreview}>
              Review data
            </button>
          </section>
        ) : (
          !error && (
            <section className="chart-empty">
              <h2>No chart yet</h2>
              <p>Choose a workbook to preview its data here.</p>
            </section>
          )
        )}

        <p className="privacy-note">Files are read in your browser and aren’t uploaded to a server.</p>
      </section>
    </main>
  );
};

export default Dashboard;
