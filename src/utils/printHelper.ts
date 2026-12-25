export interface PrintExecutionOptions {
  targetSelector: string;
  bodyClass?: string;
  documentTitle: string;
  onNativePrint?: () => void;
  onBlockedInPreview?: (blobUrl: string) => void;
}

export function escapeHtml(value: unknown): string {
  return String(value ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function isSafeStylesheetHref(href: string): boolean {
  const clean = href.trim();
  return clean.startsWith('/') || clean.startsWith('https://') || clean.startsWith('http://');
}

function buildPrintableHtmlDocument(
  targetEl: HTMLElement,
  title: string,
  autoPrintInNewTab = false
): string {
  const clone = targetEl.cloneNode(true) as HTMLElement;

  // Replace live <canvas> elements with static PNG <img> snapshots so charts appear cleanly
  const liveCanvases = Array.from(targetEl.querySelectorAll('canvas'));
  const clonedCanvases = Array.from(clone.querySelectorAll('canvas'));
  clonedCanvases.forEach((cEl, idx) => {
    const live = liveCanvases[idx];
    if (!live) return;
    try {
      const dataUrl = live.toDataURL('image/png');
      const img = document.createElement('img');
      img.src = dataUrl;
      img.alt = 'Chart';
      img.style.maxWidth = '100%';
      img.style.height = 'auto';
      img.style.background = '#0f172a';
      img.style.borderRadius = '8px';
      img.style.padding = '8px';
      cEl.replaceWith(img);
    } catch {
      // Ignore tainted canvas errors
    }
  });

  // Remove interactive/no-print controls from cloned output
  clone.querySelectorAll('.no-print').forEach((el) => el.remove());

  // Sync current input/select values into readable text spans
  const liveInputs = Array.from(targetEl.querySelectorAll('input, select, textarea'));
  const clonedInputs = Array.from(clone.querySelectorAll('input, select, textarea'));
  clonedInputs.forEach((el, idx) => {
    const live = liveInputs[idx] as
      | HTMLInputElement
      | HTMLSelectElement
      | HTMLTextAreaElement
      | undefined;
    if (!live) return;
    const span = document.createElement('span');
    span.style.fontWeight = '700';
    span.style.color = '#0f172a';
    span.textContent = live.value || '-';
    el.replaceWith(span);
  });

  // Convert local relative <img src="/assets/..."> to absolute origin URL when possible
  clone.querySelectorAll('img').forEach((img) => {
    const src = img.getAttribute('src') || '';
    if (src.startsWith('/') && typeof window !== 'undefined') {
      img.setAttribute('src', `${window.location.origin}${src}`);
    }
  });

  const headStyles = Array.from(document.querySelectorAll('style, link[rel="stylesheet"]'))
    .map((node) => {
      if (node.tagName === 'STYLE') {
        return `<style>${node.textContent || ''}</style>`;
      }
      const href = node.getAttribute('href') || '';
      if (!isSafeStylesheetHref(href)) return '';
      const absHref =
        href.startsWith('/') && typeof window !== 'undefined'
          ? `${window.location.origin}${href}`
          : href;
      return `<link rel="stylesheet" href="${escapeHtml(absHref)}" />`;
    })
    .filter(Boolean)
    .join('\n  ');

  const autoPrintScript = autoPrintInNewTab
    ? `<script>window.addEventListener('load', function(){ setTimeout(function(){ window.print(); }, 250); });</script>`
    : '';

  return `<!doctype html>
<html lang="id">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>${escapeHtml(title)}</title>
  ${headStyles}
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 18px;
      font-family: 'Plus Jakarta Sans', 'Segoe UI', Arial, sans-serif;
      background: #ffffff !important;
      color: #0f172a !important;
      color-scheme: light !important;
      font-size: 12px;
      line-height: 1.45;
    }
    .print-toolbar {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 12px;
      padding: 12px 16px;
      margin-bottom: 18px;
      background: #f1f5f9;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      color: #0f172a;
    }
    .print-toolbar button {
      background: #059669;
      color: #ffffff;
      border: none;
      border-radius: 8px;
      padding: 10px 18px;
      font-weight: 800;
      font-size: 13px;
      cursor: pointer;
    }
    .print-header {
      border-bottom: 2px solid #0f172a;
      padding-bottom: 10px;
      margin-bottom: 16px;
      display: flex;
      justify-content: space-between;
      align-items: flex-end;
    }
    .print-header h1 {
      margin: 0;
      font-size: 16px;
      font-weight: 900;
      text-transform: uppercase;
      color: #0f172a;
    }
    .print-header p {
      margin: 2px 0 0;
      font-size: 11px;
      color: #475569;
    }
    [class*="bg-[#111827]"], [class*="bg-[#0b1120]"], [class*="bg-[#1e293b]"], [class*="bg-slate-9"] {
      background-color: #ffffff !important;
      border-color: #cbd5e1 !important;
    }
    .text-white, .text-slate-100, .text-slate-200, .text-slate-300, .text-slate-400 {
      color: #0f172a !important;
    }
    .overflow-x-auto, .overflow-y-auto, [class*="max-h-"] {
      overflow: visible !important;
      max-height: none !important;
    }
    table {
      width: 100%;
      border-collapse: collapse;
    }
    th, td {
      border: 1px solid #94a3b8 !important;
      color: #0f172a !important;
      background: #ffffff !important;
    }
    thead th {
      background: #e2e8f0 !important;
      font-weight: 800;
    }
    table.report-blue-table th,
    table.report-blue-table td {
      border: 1px solid #000000 !important;
      color: #000000 !important;
      font-size: 9.5px !important;
      padding: 3px 5px !important;
    }
    table.report-blue-table thead th {
      background: #5b9bd5 !important;
      color: #000000 !important;
      font-weight: 800 !important;
    }
    table.report-blue-table tfoot td {
      background: #ffffff !important;
      font-weight: 800 !important;
    }
    .report-sig-box {
      border: 1px solid #000000 !important;
      background: #ffffff !important;
      color: #000000 !important;
    }
    @media print {
      html, body { padding: 0; margin: 0; }
      .print-toolbar { display: none !important; }
      @page { margin: 8mm; size: landscape; }
    }
  </style>
  ${autoPrintScript}
</head>
<body>
  <div class="print-toolbar">
    <div>
      <strong>Dokumen Cetak — PT Samudera Mulia Abadi (Site GAG C0013W1)</strong><br/>
      <small>Klik tombol di kanan atau tekan <b>Ctrl + P</b> untuk mencetak langsung ke printer / PDF.</small>
    </div>
    <button type="button" onclick="window.print()">Cetak Sekarang (Ctrl+P)</button>
  </div>
  <div class="print-header">
    <div>
      <h1>PT Samudera Mulia Abadi &bull; Supply Chain Management - Site GAG (C0013W1)</h1>
      <p>${escapeHtml(title)}</p>
    </div>
    <div style="text-align:right; font-size:11px; font-family:monospace;">
      Dicetak: ${escapeHtml(new Date().toLocaleString('id-ID'))}
    </div>
  </div>
  ${clone.innerHTML}
</body>
</html>`;
}

export function createPrintableBlobUrl(
  targetSelector: string,
  documentTitle: string
): string | null {
  if (typeof document === 'undefined') return null;
  const targetEl = document.querySelector(targetSelector) as HTMLElement | null;
  if (!targetEl) return null;
  const html = buildPrintableHtmlDocument(targetEl, documentTitle, true);
  const blob = new Blob([html], { type: 'text/html;charset=utf-8' });
  return URL.createObjectURL(blob);
}

export function executePrintDocument({
  targetSelector,
  bodyClass,
  documentTitle,
  onNativePrint,
  onBlockedInPreview,
}: PrintExecutionOptions): void {
  if (typeof window === 'undefined' || typeof document === 'undefined') return;

  let beforePrintFired = false;
  let cleanedUp = false;

  if (bodyClass) {
    document.body.classList.add(bodyClass);
  }

  const cleanup = () => {
    if (cleanedUp) return;
    cleanedUp = true;
    if (bodyClass) {
      document.body.classList.remove(bodyClass);
    }
    window.removeEventListener('beforeprint', handleBeforePrint);
    window.removeEventListener('afterprint', handleAfterPrint);
  };

  const handleBeforePrint = () => {
    beforePrintFired = true;
    onNativePrint?.();
  };

  const handleAfterPrint = () => {
    cleanup();
  };

  window.addEventListener('beforeprint', handleBeforePrint, { once: true });
  window.addEventListener('afterprint', handleAfterPrint, { once: true });

  let printThrew = false;
  try {
    window.print();
  } catch {
    printThrew = true;
  }

  const inIframe = (() => {
    try {
      return window.self !== window.top;
    } catch {
      return true;
    }
  })();

  setTimeout(() => {
    if (printThrew || (!beforePrintFired && inIframe)) {
      cleanup();
      const blobUrl = createPrintableBlobUrl(targetSelector, documentTitle) || '';
      onBlockedInPreview?.(blobUrl);
    }
  }, 450);

  setTimeout(cleanup, 8000);
}

/**
 * Renders arbitrary report HTML inside a temporary hidden iframe and triggers printing.
 * Avoids window.open() so it works cleanly inside embedded sandboxes as well as standalone browsers.
 */
export function printHtmlDocument(title: string, bodyHtml: string): void {
  if (typeof document === 'undefined') return;
  const sanitizedBody = String(bodyHtml || '').replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '');
  const fullHtml = `<!doctype html>
<html lang="id">
<head>
  <meta charset="utf-8" />
  <title>${escapeHtml(title)}</title>
  <style>
    * { box-sizing: border-box; }
    body { margin: 0; padding: 12px; font-family: Arial, sans-serif; color: #0f172a; background: #fff; }
    @media print { @page { margin: 8mm; size: landscape; } }
  </style>
</head>
<body>${sanitizedBody}</body>
</html>`;

  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  const doc = iframe.contentDocument || iframe.contentWindow?.document;
  if (!doc) {
    document.body.removeChild(iframe);
    return;
  }
  doc.open();
  doc.write(fullHtml);
  doc.close();

  setTimeout(() => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(() => {
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
      }, 1500);
    }
  }, 250);
}

