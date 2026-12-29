import { useEffect, useRef, useState } from "react";

import "./App.css";
import { buildApiUrl, normalizeApiBaseUrl } from "./apiConfig.js";

const API_BASE_URL = normalizeApiBaseUrl(import.meta.env.VITE_API_URL);
const ALLOWED_EXTENSIONS = new Set(["pdf", "jpg", "jpeg", "png"]);
const DEFAULT_MAX_UPLOAD_BYTES = 20 * 1024 * 1024;

const iconPaths = {
  activity: (
    <>
      <path d="M22 12h-4l-3 9L9 3l-3 9H2" />
    </>
  ),
  arrowDown: (
    <>
      <path d="M12 5v14" />
      <path d="m19 12-7 7-7-7" />
    </>
  ),
  arrowUpRight: (
    <>
      <path d="M7 17 17 7" />
      <path d="M7 7h10v10" />
    </>
  ),
  check: <path d="m5 12 4 4L19 6" />,
  chevronDown: <path d="m6 9 6 6 6-6" />,
  circleCheck: (
    <>
      <circle cx="12" cy="12" r="10" />
      <path d="m8 12 2.5 2.5L16 9" />
    </>
  ),
  clock: (
    <>
      <circle cx="12" cy="12" r="10" />
      <path d="M12 6v6l4 2" />
    </>
  ),
  close: (
    <>
      <path d="m18 6-12 12" />
      <path d="m6 6 12 12" />
    </>
  ),
  file: (
    <>
      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
      <path d="M14 2v6h6" />
      <path d="M8 13h8M8 17h8" />
    </>
  ),
  fileSpreadsheet: (
    <>
      <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z" />
      <path d="M14 2v6h6M8 13h8M8 17h8M12 13v4" />
    </>
  ),
  grid: (
    <>
      <rect x="3" y="3" width="7" height="7" rx="1" />
      <rect x="14" y="3" width="7" height="7" rx="1" />
      <rect x="14" y="14" width="7" height="7" rx="1" />
      <rect x="3" y="14" width="7" height="7" rx="1" />
    </>
  ),
  menu: (
    <>
      <path d="M4 6h16M4 12h16M4 18h16" />
    </>
  ),
  receipt: (
    <>
      <path d="M4 3v18l2.5-1.5L9 21l3-1.5 3 1.5 2.5-1.5L20 21V3l-2.5 1.5L15 3l-3 1.5L9 3 6.5 4.5z" />
      <path d="M8 9h8M8 13h8M8 17h4" />
    </>
  ),
  search: (
    <>
      <circle cx="11" cy="11" r="8" />
      <path d="m21 21-4.35-4.35" />
    </>
  ),
  settings: (
    <>
      <path d="M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8z" />
      <path d="m19.4 15 .1.1 1.4 1.1-1.4 2.4-1.7-.7a8 8 0 0 1-1.8 1.1l-.3 1.8h-2.8l-.3-1.8a8 8 0 0 1-1.8-1.1l-1.7.7-1.4-2.4 1.4-1.1a7 7 0 0 1 0-2l-1.4-1.1 1.4-2.4 1.7.7a8 8 0 0 1 1.8-1.1l.3-1.8h2.8l.3 1.8a8 8 0 0 1 1.8 1.1l1.7-.7 1.4 2.4-1.4 1.1a7 7 0 0 1 0 2z" />
    </>
  ),
  shield: (
    <>
      <path d="M12 22s8-4 8-11V5l-8-3-8 3v6c0 7 8 11 8 11z" />
      <path d="m9 12 2 2 4-4" />
    </>
  ),
  sparkles: (
    <>
      <path d="m12 3 1.9 5.8L20 11l-6.1 2.2L12 19l-1.9-5.8L4 11l6.1-2.2L12 3z" />
      <path d="m19 14 1.2 2.8L23 18l-2.8 1.2L19 22l-1.2-2.8L15 18l2.8-1.2L19 14zM5 2l.8 1.8L8 5l-2.2.9L5 8l-.8-2.1L2 5l2.2-1.2L5 2z" />
    </>
  ),
  upload: (
    <>
      <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4" />
      <path d="m17 8-5-5-5 5M12 3v12" />
    </>
  ),
  x: (
    <>
      <circle cx="12" cy="12" r="10" />
      <path d="m15 9-6 6M9 9l6 6" />
    </>
  ),
};

function Icon({ name, size = 18, className = "" }) {
  return (
    <svg
      aria-hidden="true"
      className={className}
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      {iconPaths[name]}
    </svg>
  );
}

function formatField(field) {
  if (!field || typeof field !== "object") {
    return { label: "Not returned", status: "unavailable" };
  }
  if (field.status === "found") {
    return { label: String(field.value), status: "found" };
  }
  if (field.status === "missing") {
    return { label: "Not present on invoice", status: "missing" };
  }
  if (field.status === "unreadable") {
    return { label: "Unreadable", status: "unreadable" };
  }
  return { label: "Not returned", status: "unavailable" };
}

function FieldValue({ field, compact = false }) {
  const formatted = formatField(field);
  return (
    <span className={`field-value ${formatted.status}${compact ? " compact" : ""}`}>
      {formatted.label}
    </span>
  );
}

function FieldGrid({ fields, highlight = [] }) {
  return (
    <dl className="field-grid">
      {Object.entries(fields).map(([name, value]) => (
        <div
          className={`field-cell${highlight.includes(name) ? " emphasized" : ""}`}
          key={name}
        >
          <dt>{name.replaceAll("_", " ")}</dt>
          <dd><FieldValue field={value} /></dd>
        </div>
      ))}
    </dl>
  );
}

function formatTokenCount(value) {
  return Number.isInteger(value) && value >= 0
    ? value.toLocaleString()
    : "Unavailable";
}

function formatDuration(value) {
  return typeof value === "number" && Number.isFinite(value) && value >= 0
    ? `${value.toFixed(2)} sec`
    : "Unavailable";
}

function formatCost(value) {
  return typeof value === "number" && Number.isFinite(value) && value >= 0
    ? `$${value.toFixed(8)}`
    : "Unavailable";
}

function formatFileSize(bytes) {
  if (!Number.isFinite(bytes) || bytes < 0) return "";
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatUploadLimit(bytes) {
  return `${(bytes / (1024 * 1024)).toLocaleString(undefined, {
    maximumFractionDigits: 1,
  })} MB`;
}

function formatApiError(detail, response) {
  if (typeof detail === "string") {
    return detail;
  }
  if (!detail || typeof detail !== "object") {
    return `Analysis failed (${response.status} ${response.statusText}).`;
  }

  const messages = [];
  if (typeof detail.message === "string") {
    messages.push(detail.message);
  }

  const providerError = detail.provider_error;
  if (providerError && typeof providerError === "object") {
    const diagnostics = [];
    if (providerError.status_code != null) {
      diagnostics.push(`HTTP ${providerError.status_code}`);
    }
    if (providerError.type) {
      diagnostics.push(`type: ${providerError.type}`);
    }
    if (providerError.code) {
      diagnostics.push(`code: ${providerError.code}`);
    }
    if (providerError.request_id) {
      diagnostics.push(`request ID: ${providerError.request_id}`);
    }
    if (diagnostics.length > 0) {
      messages.push(`OpenAI diagnostics: ${diagnostics.join(", ")}.`);
    }
    if (providerError.message) {
      messages.push(`OpenAI message: ${providerError.message}`);
    }
  }

  return messages.length > 0
    ? messages.join(" ")
    : `Analysis failed (${response.status} ${response.statusText}).`;
}

function validationSummary(validations) {
  if (!Array.isArray(validations) || validations.length === 0) {
    return { label: "Unavailable", status: "neutral" };
  }
  if (validations.some((check) => check.status === "failed")) {
    return { label: "Action needed", status: "failed" };
  }
  if (validations.some((check) => check.status === "not_verifiable")) {
    return { label: "Review recommended", status: "review" };
  }
  return { label: "Checks passed", status: "passed" };
}

function displayLabel(value) {
  return value.replaceAll("_", " ");
}

function localDateInputValue() {
  const today = new Date();
  const month = String(today.getMonth() + 1).padStart(2, "0");
  const day = String(today.getDate()).padStart(2, "0");
  return `${today.getFullYear()}-${month}-${day}`;
}

function FieldSection({ title, subtitle, icon, fields, highlight = [] }) {
  return (
    <section className="result-card">
      <div className="section-heading">
        <span className="section-icon"><Icon name={icon} size={17} /></span>
        <div>
          <h3>{title}</h3>
          {subtitle && <p>{subtitle}</p>}
        </div>
      </div>
      <FieldGrid fields={fields} highlight={highlight} />
    </section>
  );
}

function App() {
  const [file, setFile] = useState(null);
  const [receivedDate, setReceivedDate] = useState(localDateInputValue);
  const [hasCustomReceivedDate, setHasCustomReceivedDate] = useState(false);
  const [message, setMessage] = useState("");
  const [noticeType, setNoticeType] = useState("info");
  const [isUploading, setIsUploading] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [invoiceResult, setInvoiceResult] = useState(null);
  const [isDownloading, setIsDownloading] = useState(false);
  const [downloadMessage, setDownloadMessage] = useState("");
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [demoMode, setDemoMode] = useState(null);
  const [maxUploadBytes, setMaxUploadBytes] = useState(DEFAULT_MAX_UPLOAD_BYTES);
  const [serviceModeMessage, setServiceModeMessage] = useState("");
  const fileInputRef = useRef(null);

  useEffect(() => {
    let active = true;
    const loadServiceMode = async () => {
      try {
        const response = await fetch(buildApiUrl(API_BASE_URL));
        const config = await response.json();
        if (
          !response.ok ||
          typeof config?.demo_mode !== "boolean" ||
          !Number.isInteger(config.max_upload_bytes) ||
          config.max_upload_bytes <= 0
        ) {
          throw new Error("The backend did not return valid demo configuration.");
        }
        if (active) {
          setDemoMode(config.demo_mode);
          setMaxUploadBytes(config.max_upload_bytes);
          setServiceModeMessage("");
        }
      } catch {
        if (active) {
          setDemoMode(null);
          setServiceModeMessage(
            "Could not verify the backend mode. Workbook controls are hidden until the API is reachable.",
          );
        }
      }
    };
    loadServiceMode();
    return () => {
      active = false;
    };
  }, []);

  const setNotice = (text, type = "info") => {
    setMessage(text);
    setNoticeType(type);
  };

  const selectFile = (selectedFile) => {
    setMessage("");
    setInvoiceResult(null);
    setFile(null);
    setReceivedDate(localDateInputValue());
    setHasCustomReceivedDate(false);
    if (!selectedFile) return;

    const extension = selectedFile.name.split(".").pop()?.toLowerCase();
    if (!extension || !ALLOWED_EXTENSIONS.has(extension)) {
      setNotice("Choose a PDF, JPG, JPEG, or PNG invoice file.", "error");
      if (fileInputRef.current) fileInputRef.current.value = "";
      return;
    }
    if (selectedFile.size > maxUploadBytes) {
      setNotice(
        `This file exceeds the ${formatUploadLimit(maxUploadBytes)} upload limit.`,
        "error",
      );
      if (fileInputRef.current) fileInputRef.current.value = "";
      return;
    }
    setFile(selectedFile);
  };

  const handleFileChange = (event) => {
    selectFile(event.target.files?.[0] ?? null);
  };

  const handleDrop = (event) => {
    event.preventDefault();
    setIsDragging(false);
    selectFile(event.dataTransfer.files?.[0] ?? null);
  };

  const uploadInvoice = async () => {
    if (!file) {
      setNotice("Choose an invoice file before starting extraction.", "error");
      return;
    }

    const formData = new FormData();
    formData.append("file", file);
    const receiptDate = hasCustomReceivedDate
      ? receivedDate
      : localDateInputValue();
    formData.append("received_date", receiptDate);

    try {
      setIsUploading(true);
      setNotice("Invoice received. Extracting and validating its details…", "info");
      setInvoiceResult(null);

      const response = await fetch(buildApiUrl(API_BASE_URL, "/upload-invoice"), {
        method: "POST",
        body: formData,
      });
      const data = await response.json().catch(() => null);

      if (!response.ok) {
        const apiError = formatApiError(data?.detail, response);
        if (apiError.toLowerCase().includes("register")) {
          if (data?.extraction?.invoice && data?.usage) {
            setInvoiceResult(data);
          }
          setNotice(`Invoice register update failed — not added. ${apiError}`, "error");
          return;
        }
        throw new Error(apiError);
      }

      if (
        typeof data?.filename !== "string" ||
        !data.extraction?.invoice ||
        !data.extraction?.seller ||
        !data.extraction?.buyer ||
        !Array.isArray(data.extraction?.items) ||
        !data.extraction?.tax ||
        !data.extraction?.totals
      ) {
        throw new Error("The server returned an invalid invoice response.");
      }

      setInvoiceResult(data);
      if (data.register?.storage === "demo") {
        if (data.validations.some((check) => check.status === "failed")) {
          setNotice(
            "Invoice validation failed. The demo does not save invoices to a workbook.",
            "warning",
          );
        } else {
          setNotice(
            "Extraction complete. Demo mode does not save this invoice to a workbook.",
            "success",
          );
        }
      } else if (data.register?.status === "added") {
        setNotice("Invoice successfully added to Excel Register.", "success");
      } else if (data.register?.status === "duplicate") {
        setNotice("Duplicate invoice detected — not added.", "warning");
      } else if (data.register?.status === "not_added") {
        setNotice(
          data.register?.message ||
            "Invoice not registered because validation or required identification failed.",
          "warning",
        );
      } else {
        setNotice(
          "Invoice not registered because validation or required identification failed.",
          "warning",
        );
      }
    } catch (error) {
      if (error instanceof TypeError) {
        setNotice(
          `Could not reach the invoice API at ${API_BASE_URL}. Check the FastAPI server and CORS for ${window.location.origin}.`,
          "error",
        );
      } else {
        setNotice(
          error instanceof Error ? error.message : "Invoice analysis failed.",
          "error",
        );
      }
    } finally {
      setIsUploading(false);
    }
  };

  const downloadRegister = async () => {
    try {
      setIsDownloading(true);
      setDownloadMessage("");

      const response = await fetch(
        buildApiUrl(API_BASE_URL, "/download-invoice-register"),
      );
      if (!response.ok) {
        const data = await response.json().catch(() => null);
        throw new Error(
          typeof data?.detail === "string"
            ? data.detail
            : `Workbook download failed (${response.status} ${response.statusText}).`,
        );
      }

      const workbook = await response.blob();
      const url = URL.createObjectURL(workbook);
      const link = document.createElement("a");
      link.href = url;
      const disposition = response.headers.get("content-disposition");
      const suggestedName = disposition?.match(/filename="?([^";]+)"?/i)?.[1];
      link.download = suggestedName || "Invoices.xlsx";
      document.body.appendChild(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
      setDownloadMessage("Latest Invoice Register downloaded.");
    } catch (error) {
      setDownloadMessage(
        error instanceof Error ? error.message : "Workbook download failed.",
      );
    } finally {
      setIsDownloading(false);
    }
  };

  const navigateTo = (event, id) => {
    event.preventDefault();
    setIsSidebarOpen(false);
    document.getElementById(id)?.scrollIntoView({ behavior: "smooth" });
  };

  const extraction = invoiceResult?.extraction;
  const validation = validationSummary(invoiceResult?.validations);
  const invoiceNumber = extraction?.invoice?.invoice_number;
  const invoiceDate = extraction?.invoice?.invoice_date;
  const sellerName = extraction?.seller?.company_name;
  const grandTotal = extraction?.totals?.grand_total;

  return (
    <div className="app-shell">
      {isSidebarOpen && (
        <button
          aria-label="Close navigation"
          className="sidebar-backdrop"
          onClick={() => setIsSidebarOpen(false)}
        />
      )}
      <aside className={`sidebar${isSidebarOpen ? " is-open" : ""}`}>
        <a className="brand" href="#dashboard" onClick={(event) => navigateTo(event, "dashboard")}>
          <span className="brand-mark"><Icon name="receipt" size={21} /></span>
          <span className="brand-name">invoice<span>ai</span></span>
        </a>

        <div className="workspace-switcher">
          <span className="workspace-avatar">W</span>
          <span className="workspace-copy">
            <strong>Workspace</strong>
            <small>Personal workspace</small>
          </span>
          <Icon name="chevronDown" size={15} />
        </div>

        <p className="nav-label">WORKSPACE</p>
        <nav className="side-nav" aria-label="Main navigation">
          <a className="nav-item active" href="#dashboard" onClick={(event) => navigateTo(event, "dashboard")}>
            <Icon name="grid" /><span>Dashboard</span>
          </a>
          <a className="nav-item" href="#processing" onClick={(event) => navigateTo(event, "processing")}>
            <Icon name="sparkles" /><span>Invoice Processing</span>
          </a>
          <a className="nav-item" href="#register" onClick={(event) => navigateTo(event, "register")}>
            <Icon name="fileSpreadsheet" /><span>Invoice Register</span>
          </a>
        </nav>

        <p className="nav-label nav-label-lower">PREFERENCES</p>
        <nav className="side-nav" aria-label="Preferences">
          <a className="nav-item" href="#settings" onClick={(event) => navigateTo(event, "settings")}>
            <Icon name="settings" /><span>Settings</span>
          </a>
        </nav>

        <div className="sidebar-bottom">
          <div className="sidebar-help">
            <span className="help-icon"><Icon name="shield" size={18} /></span>
            <div>
              <strong>Server-side processing</strong>
              <p>API credentials stay on the backend.</p>
            </div>
          </div>
          <div className="sidebar-user">
            <span className="user-avatar">AI</span>
            <div className="user-copy">
              <strong>Invoice workspace</strong>
              <small>Local session</small>
            </div>
            <button className="icon-button" aria-label="Workspace options" type="button">
              <Icon name="menu" size={17} />
            </button>
          </div>
        </div>
      </aside>

      <div className="main-shell">
        <header className="topbar">
          <button
            className="mobile-menu icon-button"
            type="button"
            aria-label={isSidebarOpen ? "Close navigation" : "Open navigation"}
            aria-expanded={isSidebarOpen}
            onClick={() => setIsSidebarOpen((open) => !open)}
          >
            <Icon name={isSidebarOpen ? "close" : "menu"} size={20} />
          </button>
          <div className="breadcrumb">
            <span>Workspace</span><span className="breadcrumb-separator">/</span><strong>Dashboard</strong>
          </div>
          <div className="topbar-right">
            <span className="topbar-avatar">IA</span>
          </div>
        </header>

        <main className="dashboard-content" id="dashboard">
          <section className="page-heading">
            <div>
              <p className="eyebrow">OVERVIEW</p>
              <h1>Invoice Dashboard</h1>
              <p className="page-description">
                Extract, validate and organize invoice data using AI.
              </p>
            </div>
            <div className="secure-label"><Icon name="shield" size={15} /> Server-side processing</div>
          </section>

          <section className="overview-grid" aria-label="Processing overview">
            <article className="overview-card">
              <span className="overview-icon blue"><Icon name="sparkles" size={19} /></span>
              <div>
                <p>AI extraction</p>
                <strong>Invoice details</strong>
                <span>PDF and image support</span>
              </div>
              <span className="overview-arrow"><Icon name="arrowUpRight" size={16} /></span>
            </article>
            <article className="overview-card">
              <span className="overview-icon violet"><Icon name="circleCheck" size={19} /></span>
              <div>
                <p>Validation</p>
                <strong>Calculation checks</strong>
                <span>
                  {demoMode === true
                    ? "Checks before results are returned"
                    : "Calculation validation on extracted data"}
                </span>
              </div>
              <span className="overview-arrow"><Icon name="arrowUpRight" size={16} /></span>
            </article>
            <article className="overview-card">
              <span className="overview-icon green"><Icon name="fileSpreadsheet" size={19} /></span>
              <div>
                <p>{demoMode === true ? "Demo processing" : "Master register"}</p>
                <strong>
                  {demoMode === true
                    ? "No workbook writes"
                    : demoMode === false
                      ? "Persistent workbook"
                      : "Checking service mode"}
                </strong>
                <span>
                  {demoMode === true
                    ? "Results are returned for this request"
                    : demoMode === false
                      ? "Existing records are retained"
                      : "Register controls appear after mode verification"}
                </span>
              </div>
              <span className="overview-arrow"><Icon name="arrowUpRight" size={16} /></span>
            </article>
          </section>

          <div className="primary-grid">
            <section className="panel upload-panel" id="processing">
              <div className="panel-header">
                <div>
                  <p className="eyebrow">START HERE</p>
                  <h2>Process an invoice</h2>
                  <p className="panel-description">Add a document to extract and review its details.</p>
                </div>
                <span className="step-count">01 <span>/ 03</span></span>
              </div>

              <div
                className={`drop-zone${isDragging ? " dragging" : ""}${file ? " has-file" : ""}`}
                onDragEnter={(event) => {
                  event.preventDefault();
                  setIsDragging(true);
                }}
                onDragOver={(event) => event.preventDefault()}
                onDragLeave={(event) => {
                  event.preventDefault();
                  setIsDragging(false);
                }}
                onDrop={handleDrop}
              >
                <input
                  ref={fileInputRef}
                  className="visually-hidden"
                  type="file"
                  accept="application/pdf,image/jpeg,image/png,.pdf,.jpg,.jpeg,.png"
                  onChange={handleFileChange}
                  aria-label="Choose invoice PDF or image"
                />
                {file ? (
                  <div className="selected-file">
                    <span className="file-type-icon"><Icon name="file" size={22} /></span>
                    <span className="selected-file-info">
                      <strong>{file.name}</strong>
                      <small>{formatFileSize(file.size)} <span>·</span> Ready to process</small>
                    </span>
                    <button
                      className="remove-file"
                      type="button"
                      aria-label="Remove selected file"
                      onClick={() => {
                        setFile(null);
                        setMessage("");
                        if (fileInputRef.current) fileInputRef.current.value = "";
                      }}
                    >
                      <Icon name="close" size={17} />
                    </button>
                  </div>
                ) : (
                  <div className="drop-empty">
                    <span className="upload-illustration"><Icon name="upload" size={23} /></span>
                    <strong>Drop your invoice here</strong>
                    <span>or <button type="button" onClick={() => fileInputRef.current?.click()}>browse files</button></span>
                    <small>
                      PDF, JPG, JPEG or PNG <span>·</span> Up to{" "}
                      {formatUploadLimit(maxUploadBytes)}
                    </small>
                  </div>
                )}
              </div>

              {message && (
                <div className={`notice ${noticeType}`} role="status" aria-live="polite">
                  <Icon
                    name={noticeType === "success" ? "circleCheck" : noticeType === "error" ? "x" : "activity"}
                    size={17}
                  />
                  <span>{message}</span>
                </div>
              )}

              <label className="receipt-date-field">
                <span>Received date</span>
                <input
                  type="date"
                  value={receivedDate}
                  onChange={(event) => {
                    const selectedDate = event.target.value;
                    setReceivedDate(selectedDate || localDateInputValue());
                    setHasCustomReceivedDate(Boolean(selectedDate));
                  }}
                />
                <small>Defaults to upload date; independent of the invoice date.</small>
              </label>

              <button
                className="button button-primary upload-submit"
                type="button"
                onClick={uploadInvoice}
                disabled={isUploading}
              >
                {isUploading ? (
                  <>
                    <span className="spinner" />
                    Extracting invoice…
                  </>
                ) : (
                  <>
                    <Icon name="sparkles" size={17} />
                    Upload Invoice
                    <span className="button-shortcut">↵</span>
                  </>
                )}
              </button>
              <div className="processing-caption">
                <span>Backend AI processing</span>
                <span>Structured extraction · Arithmetic validation</span>
              </div>
              {isUploading && (
                <div className="processing-steps" aria-label="Processing invoice">
                  <div className="skeleton-line wide" />
                  <div className="skeleton-line medium" />
                </div>
              )}
            </section>

            {demoMode === true ? (
              <section className="panel register-panel" id="register">
                <div className="panel-header register-heading">
                  <div>
                    <p className="eyebrow">PUBLIC DEMO</p>
                    <h2>Private, request-only results</h2>
                  </div>
                  <span className="register-icon"><Icon name="shield" size={20} /></span>
                </div>
                <div className="demo-register-message">
                  <p>
                    Invoices are not added to a shared workbook or stored by this
                    application. Extracted results are returned for this request.
                  </p>
                  <p>
                    Invoice content is sent to OpenAI for analysis and is subject
                    to the provider&apos;s data handling policies.
                  </p>
                </div>
              </section>
            ) : demoMode === false ? (
              <section className="panel register-panel" id="register">
                <div className="panel-header register-heading">
                  <div>
                    <p className="eyebrow">MASTER DATA</p>
                    <h2>Invoice Register</h2>
                  </div>
                  <span className="register-icon"><Icon name="fileSpreadsheet" size={20} /></span>
                </div>

                <div className="workbook-card">
                  <span className="workbook-mark"><Icon name="fileSpreadsheet" size={22} /></span>
                  <div className="workbook-info">
                    <strong>Invoices.xlsx</strong>
                    <span>Excel workbook · 3 worksheets</span>
                  </div>
                  <span className="file-ready">Local target</span>
                </div>

                <div className="register-location">
                  <span className="location-icon"><Icon name="grid" size={16} /></span>
                  <div>
                    <strong>Configured local workbook</strong>
                    <span>The backend uses its configured register path.</span>
                  </div>
                </div>

                <div className="sync-disclaimer">
                  <Icon name="clock" size={15} />
                  <p>Cloud sync is managed by OneDrive and is not verified by this app.</p>
                </div>

                <button
                  className="button button-secondary download-button"
                  type="button"
                  onClick={downloadRegister}
                  disabled={isDownloading}
                >
                  {isDownloading ? (
                    <><span className="spinner small" /> Preparing workbook…</>
                  ) : (
                    <><Icon name="arrowDown" size={17} /> Download Master Workbook</>
                  )}
                </button>
                {downloadMessage && <p className="download-message" role="status">{downloadMessage}</p>}
              </section>
            ) : (
              <section className="panel register-panel" id="register">
                <div className="panel-header register-heading">
                  <div>
                    <p className="eyebrow">SERVICE CONFIGURATION</p>
                    <h2>Register unavailable</h2>
                  </div>
                  <span className="register-icon"><Icon name="clock" size={20} /></span>
                </div>
                <p className="panel-description">
                  {serviceModeMessage || "Verifying whether workbook controls are available…"}
                </p>
              </section>
            )}
          </div>

          <section className="results-section" id="results" aria-live="polite">
            <div className="results-header">
              <div>
                <p className="eyebrow">EXTRACTION</p>
                <h2>Invoice details</h2>
                <p className="panel-description">Extracted fields, validation checks and API usage.</p>
              </div>
              {invoiceResult && (
                <span className={`validation-pill ${validation.status}`}>
                  <span className="validation-dot" />{validation.label}
                </span>
              )}
            </div>

            {isUploading ? (
              <div className="results-skeleton" aria-label="Loading extraction results">
                <div className="skeleton-card">
                  <div className="skeleton-line short" />
                  <div className="skeleton-line wide" />
                  <div className="skeleton-line medium" />
                </div>
                <div className="skeleton-card">
                  <div className="skeleton-line short" />
                  <div className="skeleton-line wide" />
                  <div className="skeleton-line medium" />
                </div>
              </div>
            ) : extraction ? (
              <>
                <div className="invoice-highlight-grid">
                  <article className="highlight-card invoice-number-card">
                    <span className="highlight-label">INVOICE NUMBER</span>
                    <strong><FieldValue field={invoiceNumber} compact /></strong>
                    <span className="highlight-foot"><Icon name="receipt" size={14} /> Invoice reference</span>
                  </article>
                  <article className="highlight-card">
                    <span className="highlight-label">INVOICE DATE</span>
                    <strong><FieldValue field={invoiceDate} compact /></strong>
                    <span className="highlight-foot"><Icon name="clock" size={14} /> Document date</span>
                  </article>
                  <article className="highlight-card">
                    <span className="highlight-label">SELLER</span>
                    <strong className="highlight-seller"><FieldValue field={sellerName} compact /></strong>
                    <span className="highlight-foot"><Icon name="grid" size={14} /> Supplier details</span>
                  </article>
                  <article className="highlight-card total-card">
                    <span className="highlight-label">GRAND TOTAL</span>
                    <strong><FieldValue field={grandTotal} compact /></strong>
                    <span className="highlight-foot"><Icon name="activity" size={14} /> Invoice total</span>
                  </article>
                </div>

                <div className="results-grid">
                  <FieldSection
                    title="Invoice information"
                    subtitle="Reference and document dates"
                    icon="receipt"
                    fields={extraction.invoice}
                    highlight={["invoice_number", "invoice_date"]}
                  />
                  <FieldSection
                    title="Seller details"
                    subtitle="Supplier information"
                    icon="grid"
                    fields={extraction.seller}
                    highlight={["company_name"]}
                  />
                  <FieldSection
                    title="Buyer details"
                    subtitle="Customer information"
                    icon="grid"
                    fields={extraction.buyer}
                  />
                  <FieldSection
                    title="Financial summary"
                    subtitle="Amounts extracted from the invoice"
                    icon="activity"
                    fields={extraction.totals}
                    highlight={["grand_total"]}
                  />
                  <FieldSection
                    title="Tax details"
                    subtitle="Tax values and rates"
                    icon="file"
                    fields={extraction.tax}
                  />
                </div>

                <section className="result-card items-card">
                  <div className="section-heading items-heading">
                    <span className="section-icon"><Icon name="fileSpreadsheet" size={17} /></span>
                    <div>
                      <h3>Line items</h3>
                      <p>Handwritten MRP is shown separately and is not mapped to the workbook.</p>
                    </div>
                    <span className="items-count">{extraction.items.length} {extraction.items.length === 1 ? "item" : "items"}</span>
                  </div>
                  {extraction.items.length > 0 ? (
                    <div className="table-scroll">
                      <table className="items-table">
                        <thead>
                          <tr>
                            <th>Description</th>
                            <th>Item code</th>
                            <th>Brand</th>
                            <th>HSN / SAC</th>
                            <th>Quantity</th>
                            <th>Unit</th>
                            <th>Rate</th>
                            <th>Handwritten MRP</th>
                            <th>Discount %</th>
                            <th>Extra discount %</th>
                            <th>N.Rate</th>
                            <th>GST %</th>
                            <th>Amount</th>
                          </tr>
                        </thead>
                        <tbody>
                          {extraction.items.map((item, index) => (
                            <tr key={`${item.description?.value || "item"}-${index}`}>
                              <td><FieldValue field={item.description} /></td>
                              <td><FieldValue field={item.item_code} /></td>
                              <td><FieldValue field={item.brand} /></td>
                              <td><FieldValue field={item.hsn_sac} /></td>
                              <td><FieldValue field={item.quantity} /></td>
                              <td><FieldValue field={item.unit} /></td>
                              <td><FieldValue field={item.rate} /></td>
                              <td><FieldValue field={item.handwritten_mrp} /></td>
                              <td><FieldValue field={item.discount_percentage} /></td>
                              <td><FieldValue field={item.extra_discount_percentage} /></td>
                              <td><FieldValue field={item.net_rate} /></td>
                              <td><FieldValue field={item.gst_percentage} /></td>
                              <td className="numeric-cell"><FieldValue field={item.taxable_amount} /></td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  ) : (
                    <div className="no-items">
                      <Icon name="file" size={18} />
                      <span>No readable line items were identified.</span>
                    </div>
                  )}
                </section>

                <div className="bottom-results-grid">
                  <section className="result-card validation-card">
                    <div className="section-heading">
                      <span className="section-icon"><Icon name="shield" size={17} /></span>
                      <div>
                        <h3>Calculation checks</h3>
                        <p>Arithmetic validation results</p>
                      </div>
                    </div>
                    {Array.isArray(invoiceResult.validations) && invoiceResult.validations.length > 0 ? (
                      <ul className="validation-list">
                        {invoiceResult.validations.map((check) => (
                          <li key={check.name} className={`check-${check.status}`}>
                            <span className="check-icon">
                              <Icon
                                name={check.status === "failed" ? "x" : check.status === "passed" ? "check" : "clock"}
                                size={14}
                              />
                            </span>
                            <span className="check-copy">
                              <strong>{displayLabel(check.name)}</strong>
                              <small>{check.message}</small>
                            </span>
                            <span className="check-status">{displayLabel(check.status)}</span>
                          </li>
                        ))}
                      </ul>
                    ) : (
                      <p className="muted-copy">No validation checks were returned.</p>
                    )}
                  </section>

                  <section className="result-card usage-card">
                    <div className="section-heading">
                      <span className="section-icon"><Icon name="activity" size={17} /></span>
                      <div>
                        <h3>API Usage</h3>
                        <p>Provider-reported usage</p>
                      </div>
                    </div>
                    <dl className="usage-grid">
                      <div><dt>Model</dt><dd>{invoiceResult.usage?.model || "Unavailable"}</dd></div>
                      <div><dt>Input tokens</dt><dd>{formatTokenCount(invoiceResult.usage?.input_tokens)}</dd></div>
                      <div><dt>Output tokens</dt><dd>{formatTokenCount(invoiceResult.usage?.output_tokens)}</dd></div>
                      <div><dt>Total tokens</dt><dd>{formatTokenCount(invoiceResult.usage?.total_tokens)}</dd></div>
                      <div><dt>Cached input</dt><dd>{formatTokenCount(invoiceResult.usage?.cached_tokens)}</dd></div>
                      <div><dt>Processing time</dt><dd>{formatDuration(invoiceResult.usage?.processing_time_seconds)}</dd></div>
                      <div className="usage-cost"><dt>Estimated cost</dt><dd>{formatCost(invoiceResult.usage?.estimated_cost_usd)}</dd></div>
                    </dl>
                  </section>
                </div>
              </>
            ) : (
              <div className="empty-results">
                <span className="empty-illustration">
                  <Icon name="fileSpreadsheet" size={26} />
                  <span><Icon name="sparkles" size={14} /></span>
                </span>
                <h3>Your extracted invoice will appear here</h3>
                <p>Upload an invoice to view its details, validation results and API usage.</p>
                <a href="#processing" onClick={(event) => navigateTo(event, "processing")}>
                  Start with an invoice <Icon name="arrowUpRight" size={15} />
                </a>
              </div>
            )}
          </section>

          <section className="settings-note" id="settings">
            <div className="settings-note-icon"><Icon name="settings" size={17} /></div>
            <div>
              <strong>Processing settings</strong>
              <p>GPT-6 Luna is the default extraction model. The backend can override this with <code>OPENAI_VISION_MODEL</code>.</p>
            </div>
          </section>

          <footer className="page-footer">
            <span>Invoice AI <span className="footer-separator">·</span> AI-assisted invoice processing</span>
            <span><Icon name="shield" size={13} /> API credentials stay on the backend</span>
          </footer>
        </main>
      </div>
    </div>
  );
}

export default App;
