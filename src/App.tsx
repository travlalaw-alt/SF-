import React, {useCallback, useEffect, useMemo, useRef, useState} from 'react';
import type * as XLSX from 'xlsx';
import {useOnlineStatus} from './hooks/useOnlineStatus';
import {usePWAInstall} from './hooks/usePWAInstall';
import {
  generateDataSnapshotPng,
  saveSnapshotPng,
  shareSnapshotPng,
  type SnapshotPreview,
} from './utils/captureImage';
import {
  buildSearchIndex,
  computeSummaryStats,
  extractSheetView,
  findTitleColumnIndex,
  formatCellDisplay,
  formatNumber,
  isDebtHighlightColumn,
  normalizeDigits,
  parseWorkbookBuffer,
  readFileAsArrayBuffer,
  stripEmptyColumns,
  type CellValue,
  type ColumnKind,
  type ParsedSheetView,
} from './utils/excelParser';
import {clearLocalFile, loadLocalFile, saveLocalFile} from './utils/localDb';

type ViewMode = 'cards' | 'table';

const PAGE_SIZE = 100;

async function parseFileToSheetView(file: File, targetSheet: string | null) {
  let buffer: ArrayBuffer | null = await readFileAsArrayBuffer(file);
  let workbook: XLSX.WorkBook | null = parseWorkbookBuffer(buffer, targetSheet);
  buffer = null;

  const chosenSheet =
    targetSheet && workbook.SheetNames.includes(targetSheet)
      ? targetSheet
      : workbook.SheetNames[0];

  if (!workbook.Sheets[chosenSheet]) {
    let retryBuf: ArrayBuffer | null = await readFileAsArrayBuffer(file);
    workbook = parseWorkbookBuffer(retryBuf, chosenSheet);
    retryBuf = null;
  }

  const extracted = extractSheetView(workbook, chosenSheet, true);
  workbook = null;
  return extracted;
}

export default function App() {
  const {isInstallable, isInstalled, isIOS, install} = usePWAInstall();
  const isOnline = useOnlineStatus();

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const helpDialogRef = useRef<HTMLDialogElement | null>(null);
  const captureDialogRef = useRef<HTMLDialogElement | null>(null);
  const moreMenuRef = useRef<HTMLDivElement | null>(null);
  const workbookRef = useRef<XLSX.WorkBook | null>(null);
  const currentFileRef = useRef<File | null>(null);
  const toastTimerRef = useRef<number | null>(null);

  const [hasData, setHasData] = useState(false);
  const [fileName, setFileName] = useState('');
  const [sheetName, setSheetName] = useState('');
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [headers, setHeaders] = useState<string[]>([]);
  const [rows, setRows] = useState<CellValue[][]>([]);
  const [headerKinds, setHeaderKinds] = useState<ColumnKind[]>([]);
  const [searchIndex, setSearchIndex] = useState<string[]>([]);

  const [searchQuery, setSearchQuery] = useState('');
  const [visibleCount, setVisibleCount] = useState(PAGE_SIZE);
  const [viewMode, setViewMode] = useState<ViewMode>(() =>
    typeof window !== 'undefined' && window.matchMedia('(max-width: 700px)').matches
      ? 'cards'
      : 'table'
  );

  const [isReading, setIsReading] = useState(false);
  const [isCapturing, setIsCapturing] = useState(false);
  const [capturePreview, setCapturePreview] = useState<SnapshotPreview | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [menuOpen, setMenuOpen] = useState(false);
  const [toast, setToast] = useState<{message: string; isError: boolean} | null>(null);

  const showToast = useCallback((message: string, isError = false) => {
    setToast({message, isError});
    if (toastTimerRef.current) {
      window.clearTimeout(toastTimerRef.current);
    }
    toastTimerRef.current = window.setTimeout(() => {
      setToast(null);
    }, 4800);
  }, []);

  useEffect(() => {
    return () => {
      if (toastTimerRef.current) {
        window.clearTimeout(toastTimerRef.current);
      }
    };
  }, []);

  useEffect(() => {
    if (!menuOpen) return;
    const handleOutsideClick = (event: MouseEvent) => {
      if (moreMenuRef.current && !moreMenuRef.current.contains(event.target as Node)) {
        setMenuOpen(false);
      }
    };
    const handleEscape = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setMenuOpen(false);
    };
    document.addEventListener('mousedown', handleOutsideClick);
    document.addEventListener('keydown', handleEscape);
    return () => {
      document.removeEventListener('mousedown', handleOutsideClick);
      document.removeEventListener('keydown', handleEscape);
    };
  }, [menuOpen]);

  const applyParsedView = useCallback((view: ParsedSheetView, index: string[], name: string) => {
    setFileName(name);
    setSheetName(view.sheetName);
    setSheetNames(view.sheetNames);
    setHeaders(view.headers);
    setRows(view.rows);
    setHeaderKinds(view.headerKinds);
    setSearchIndex(index);
    setSearchQuery('');
    setVisibleCount(PAGE_SIZE);
    setHasData(true);
  }, []);

  const processFile = useCallback(
    async (file: File, targetSheet: string | null = null, skipSave = false) => {
      const ext = file.name.split('.').pop()?.toLowerCase() ?? '';
      if (!['xlsx', 'xls', 'csv'].includes(ext)) {
        showToast('يرجى اختيار ملف بصيغة xlsx أو xls أو csv.', true);
        return;
      }
      if (file.size > 100 * 1024 * 1024) {
        showToast('الملف أكبر من الحد المسموح (100 ميجابايت).', true);
        return;
      }

      setIsReading(true);
      showToast('جارٍ قراءة الملف وتجهيز البيانات…');

      try {
        await new Promise<void>((resolve) =>
          requestAnimationFrame(() => requestAnimationFrame(() => resolve()))
        );

        workbookRef.current = null;
        currentFileRef.current = file;

        const {view, searchIndex: nextIndex} = await parseFileToSheetView(file, targetSheet);
        applyParsedView(view, nextIndex, file.name);

        if (!skipSave) {
          // Give iOS WebKit GC a brief moment to reclaim SheetJS structures before IndexedDB write
          await new Promise<void>((resolve) => window.setTimeout(resolve, 60));
          const shouldCacheParsedView = !isIOS && view.rows.length <= 40000;
          try {
            await saveLocalFile(file, shouldCacheParsedView ? view : null, {
              name: file.name,
              type: file.type || 'application/octet-stream',
              lastModified: file.lastModified || Date.now(),
            });
            showToast(
              shouldCacheParsedView
                ? 'تم حفظ الملف وبياناته المقروءة على هذا الجهاز للعودة السريعة.'
                : 'تم فتح الملف وحفظه محلياً على هذا الجهاز.'
            );
          } catch (saveErr) {
            console.warn('تعذر حفظ الملف على هذا الجهاز:', saveErr);
            showToast('تم فتح الملف، لكن تعذر حفظه في هذا المتصفح.');
          }
        }

        requestAnimationFrame(() => {
          searchInputRef.current?.focus({preventScroll: true});
        });
      } catch (err) {
        console.error('تعذر قراءة الملف محلياً:', err);
        const msg = err instanceof Error ? err.message : '';
        const friendlyMessage = /password|encrypt/i.test(msg)
          ? 'هذا الملف محمي بكلمة مرور لا يدعمها القارئ المحلي. أزل الحماية ثم أعد المحاولة.'
          : /memory|allocation|large|size/i.test(msg)
            ? 'تعذر فتح الملف بسبب حجمه أو ذاكرة الجهاز. جرّب نسخة أصغر أو احفظه بصيغة CSV.'
            : 'تعذرت قراءة الملف على هذا الجهاز. تأكد من اكتمال تنزيله من تطبيق «الملفات» ثم أعد اختياره، أو جرّب حفظه بصيغة xlsx أو csv.';
        showToast(friendlyMessage, true);
      } finally {
        setIsReading(false);
      }
    },
    [applyParsedView, isIOS, showToast]
  );

  // Restore saved file / cached view immediately on startup (100% offline)
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        const record = await loadLocalFile();
        if (cancelled || !record?.blob || !record.name) return;

        const restoredFile = new File([record.blob], record.name, {
          type: record.type || record.blob.type,
          lastModified: record.lastModified || Date.now(),
        });
        currentFileRef.current = restoredFile;

        if (record.cachedView?.rows && record.cachedView?.headers) {
          const kinds =
            record.cachedView.headerKinds ?? record.cachedView.headers.map(() => 'general' as const);
          const cleaned = stripEmptyColumns(
            record.cachedView.headers,
            record.cachedView.rows,
            kinds
          );
          const restoredIndex = buildSearchIndex(cleaned.rows, cleaned.headerKinds);
          applyParsedView(
            {
              ...record.cachedView,
              headers: cleaned.headers,
              rows: cleaned.rows,
              headerKinds: cleaned.headerKinds,
              sheetNames: record.cachedView.sheetNames ?? [record.cachedView.sheetName],
            },
            restoredIndex,
            record.name
          );
          showToast('تمت استعادة البيانات المحفوظة مباشرة دون إعادة قراءة ملف Excel.');
          return;
        }

        await processFile(restoredFile, null, true);
        if (!cancelled) {
          showToast('تمت استعادة ملفك المحفوظ من هذا الجهاز.');
        }
      } catch (err) {
        console.warn('تعذرت استعادة الملف المحفوظ:', err);
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [applyParsedView, processFile, showToast]);

  const handleSheetChange = useCallback(
    async (nextSheet: string) => {
      if (currentFileRef.current) {
        try {
          await processFile(currentFileRef.current, nextSheet);
          return;
        } catch {
          const record = await loadLocalFile().catch(() => null);
          if (record?.blob && record.name) {
            const restored = new File([record.blob], record.name, {
              type: record.type || record.blob.type,
              lastModified: record.lastModified || Date.now(),
            });
            currentFileRef.current = restored;
            await processFile(restored, nextSheet, true);
          }
        }
      }
    },
    [processFile]
  );

  const handleRemoveFile = useCallback(async () => {
    setMenuOpen(false);
    workbookRef.current = null;
    currentFileRef.current = null;
    setHasData(false);
    setFileName('');
    setSheetName('');
    setSheetNames([]);
    setHeaders([]);
    setRows([]);
    setHeaderKinds([]);
    setSearchIndex([]);
    setSearchQuery('');
    setVisibleCount(PAGE_SIZE);

    try {
      await clearLocalFile();
    } catch (err) {
      console.warn('تعذر حذف النسخة المحفوظة:', err);
    }
    showToast('تمت إزالة الملف من مساحة العرض.');
  }, [showToast]);

  const triggerUpload = useCallback(() => {
    setMenuOpen(false);
    fileInputRef.current?.click();
  }, []);

  const handleFileInputChange = useCallback(
    async (e: React.ChangeEvent<HTMLInputElement>) => {
      const file = e.target.files?.[0];
      e.target.value = '';
      if (file) {
        await processFile(file);
      }
    },
    [processFile]
  );

  const handleInstallClick = useCallback(async () => {
    setMenuOpen(false);
    if (isInstallable) {
      const outcome = await install();
      if (outcome === 'accepted') {
        showToast('تم تثبيت استفسار على جهازك.');
      }
      return;
    }

    if (isIOS) {
      showToast('على iPhone: اضغط «مشاركة» ثم «إضافة إلى الشاشة الرئيسية».');
      return;
    }

    showToast('على Android: اختر «تثبيت التطبيق» أو «إضافة إلى الشاشة الرئيسية» من قائمة المتصفح.');
  }, [install, isIOS, isInstallable, showToast]);

  const handleDownloadProjectZip = useCallback(async () => {
    setMenuOpen(false);
    showToast('جارٍ تجهيز ملف المشروع (.zip)…');
    try {
      const response = await fetch('/api/export-project.zip', {credentials: 'include'});
      const contentType = response.headers.get('content-type') || '';
      if (!response.ok || !contentType.includes('zip')) {
        throw new Error('تعذر تحميل حزمة المشروع من الخادم الحالي.');
      }
      const blob = await response.blob();
      const blobUrl = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = blobUrl;
      link.download = 'istifsar-android-github.zip';
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(blobUrl), 30000);
      showToast('تم تنزيل ملف المشروع (.zip) بنجاح.');
    } catch (err) {
      console.error('ZIP download failed:', err);
      showToast('تعذر تنزيل الملف من المعاينة؛ استخدم زر Download من شريط AI Studio العلوي.', true);
    }
  }, [showToast]);

  const normalizedQuery = useMemo(
    () => normalizeDigits(searchQuery.trim()).normalize('NFKC').toLowerCase(),
    [searchQuery]
  );

  const filteredIndices = useMemo(() => {
    const result: number[] = [];
    for (let i = 0; i < searchIndex.length; i += 1) {
      if (!normalizedQuery || searchIndex[i].includes(normalizedQuery)) {
        result.push(i);
      }
    }
    return result;
  }, [normalizedQuery, searchIndex]);

  useEffect(() => {
    setVisibleCount(PAGE_SIZE);
  }, [normalizedQuery, sheetName]);

  const renderedIndices = useMemo(
    () => filteredIndices.slice(0, visibleCount),
    [filteredIndices, visibleCount]
  );

  const titleColumnIndex = useMemo(() => findTitleColumnIndex(headers), [headers]);

  const summaryStats = useMemo(
    () => computeSummaryStats(headers, rows, filteredIndices),
    [headers, rows, filteredIndices]
  );

  const fileMetaText = useMemo(
    () => `${fileName} · ${formatNumber(rows.length)} صف · ${formatNumber(headers.length)} عمود`,
    [fileName, rows.length, headers.length]
  );

  const handleCopyData = useCallback(async () => {
    if (!renderedIndices.length) {
      showToast('لا توجد بيانات لنسخها.', true);
      return;
    }

    const lines = [
      headers.join('\t'),
      ...renderedIndices.map((rowIndex) =>
        (rows[rowIndex] ?? [])
          .map((cell, colIdx) => formatCellDisplay(cell, headers[colIdx], headerKinds[colIdx]))
          .join('\t')
      ),
    ];

    try {
      await navigator.clipboard.writeText(lines.join('\n'));
      showToast(`تم نسخ ${renderedIndices.length.toLocaleString('en-US')} صفاً إلى الحافظة.`);
    } catch {
      showToast('تعذر النسخ تلقائياً؛ يرجى استخدام قائمة المتصفح.', true);
    }
  }, [headerKinds, headers, renderedIndices, rows, showToast]);

  const closeCapturePreview = useCallback(() => {
    captureDialogRef.current?.close();
    setCapturePreview(null);
  }, []);

  const handleCaptureImage = useCallback(async () => {
    setIsCapturing(true);
    showToast('جارٍ تجهيز معاينة الصورة…');
    try {
      const preview = await generateDataSnapshotPng({
        sheetHeading: sheetName || 'عرض بيانات ملف الإكسل',
        fileMeta: fileMetaText,
        searchQuery,
        headers,
        headerKinds,
        rows,
        rowIndices: renderedIndices,
      });
      setCapturePreview(preview);
      setToast(null);
      requestAnimationFrame(() => {
        if (captureDialogRef.current && !captureDialogRef.current.open) {
          captureDialogRef.current.showModal();
        }
      });
    } catch (err) {
      console.error('تعذر إنشاء صورة البيانات:', err);
      const message =
        err instanceof Error && err.message
          ? err.message
          : 'تعذر إنشاء الصورة. جرّب تقليل عدد الأعمدة أو البيانات.';
      showToast(message, true);
    } finally {
      setIsCapturing(false);
    }
  }, [fileMetaText, headerKinds, headers, renderedIndices, rows, searchQuery, sheetName, showToast]);

  const handleShareCapture = useCallback(async () => {
    if (!capturePreview) return;
    try {
      const result = await shareSnapshotPng(capturePreview);
      if (result === 'saved') {
        showToast('تم حفظ الصورة في التنزيلات للمشاركة.');
      }
    } catch (err) {
      if (err instanceof Error && err.name === 'AbortError') {
        return;
      }
      console.error('تعذر مشاركة الصورة:', err);
      showToast('تعذر فتح المشاركة؛ تم حفظ الصورة في التنزيلات بدلاً من ذلك.');
      saveSnapshotPng(capturePreview);
    }
  }, [capturePreview, showToast]);

  const handleSaveCapture = useCallback(() => {
    if (!capturePreview) return;
    saveSnapshotPng(capturePreview);
    showToast(`تم حفظ صورة PNG (${capturePreview.included} من ${capturePreview.loaded} سجلاً).`);
  }, [capturePreview, showToast]);

  const isEmptySheet = headers.length === 0 || rows.length === 0;
  const showEmptyRow = isEmptySheet || filteredIndices.length === 0;

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="brand" aria-label="استفسار، عرض بيانات ملف الإكسل">
          <span className="brand-mark" aria-hidden="true">
            ؟
          </span>
          <span className="brand-copy">
            <strong>استفسار</strong>
            <small>عرض بيانات ملف الإكسل</small>
          </span>
        </div>

        <div className="top-actions">
          {hasData && <span className="file-label">{fileName}</span>}

          <div className="more-wrap" ref={moreMenuRef}>
            <button
              className="icon-button mobile-header-action"
              id="moreOptions"
              type="button"
              aria-label="خيارات إضافية"
              aria-expanded={menuOpen}
              onClick={() => setMenuOpen((prev) => !prev)}
            >
              ⋮
            </button>
            {menuOpen && (
              <div className="more-menu" id="moreMenu">
                {!isInstalled && (
                  <button
                    id="installTopbar"
                    className="menu-item install-app"
                    type="button"
                    onClick={handleInstallClick}
                  >
                    تثبيت التطبيق
                  </button>
                )}
                <button
                  id="helpButton"
                  className="menu-item"
                  type="button"
                  onClick={() => {
                    setMenuOpen(false);
                    helpDialogRef.current?.showModal();
                  }}
                >
                  معلومات عن التطبيق
                </button>
                {!isInstalled && isOnline && (
                  <button
                    id="downloadZipMenu"
                    className="menu-item"
                    type="button"
                    onClick={handleDownloadProjectZip}
                  >
                    تنزيل المشروع (.zip)
                  </button>
                )}
                {hasData && (
                  <button
                    id="removeFileMenu"
                    className="menu-item"
                    type="button"
                    onClick={handleRemoveFile}
                  >
                    إزالة الملف
                  </button>
                )}
              </div>
            )}
          </div>

          {hasData && (
            <>
              <button
                className="icon-button mobile-header-action"
                id="captureTopbar"
                type="button"
                aria-label="التقاط صورة للبيانات"
                title="التقاط صورة للبيانات"
                disabled={isCapturing}
                onClick={handleCaptureImage}
              >
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <path d="M4 7.5h3l1.5-2h7l1.5 2h3v12H4z" />
                  <circle cx="12" cy="13" r="3.5" />
                </svg>
              </button>
              <button
                className="icon-button mobile-header-action"
                id="copyData"
                type="button"
                aria-label="نسخ البيانات المعروضة"
                title="نسخ البيانات المعروضة"
                onClick={handleCopyData}
              >
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <rect x="8" y="8" width="12" height="12" rx="2" />
                  <path d="M16 8V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h3" />
                </svg>
              </button>
            </>
          )}

          <button
            className="button button-dark button-small"
            id="headerUpload"
            type="button"
            aria-label="إرفاق ملف إكسل"
            disabled={isReading}
            onClick={triggerUpload}
          >
            <svg viewBox="0 0 24 24" aria-hidden="true">
              <path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 15v4h14v-4" />
            </svg>
            <span>{isReading ? 'جارٍ القراءة…' : 'إرفاق ملف'}</span>
          </button>

          <input
            ref={fileInputRef}
            id="fileInput"
            className="visually-hidden"
            type="file"
            accept={isIOS ? undefined : '.xlsx,.xls,.csv'}
            onChange={handleFileInputChange}
          />
        </div>
      </header>

      <main
        id="mainContent"
        className={isDragging ? 'is-dragging' : undefined}
        onDragOver={(e) => {
          e.preventDefault();
          setIsDragging(true);
        }}
        onDragLeave={(e) => {
          if (!e.currentTarget.contains(e.relatedTarget as Node | null)) {
            setIsDragging(false);
          }
        }}
        onDrop={async (e) => {
          e.preventDefault();
          setIsDragging(false);
          const dropped = e.dataTransfer?.files?.[0];
          if (dropped) {
            await processFile(dropped);
          }
        }}
      >
        {!hasData ? (
          <section className="empty-state" id="emptyState" aria-labelledby="emptyTitle">
            <div className="empty-mark" aria-hidden="true">
              ؟
            </div>
            <h1 id="emptyTitle">لا يوجد ملف بعد</h1>
            <p className="empty-description">
              اضغط «إرفاق ملف» واختر ملف الإكسل، وستظهر بياناته مباشرة هنا.
              <br className="desktop-break" /> يُحفظ الملف على هذا الجهاز لتعود إليه لاحقاً، ولا
              يتغيّر إلا عند إرفاق ملف جديد أو إزالته.
            </p>
            <div className="empty-actions">
              <button
                className="button button-dark button-primary"
                id="emptyUpload"
                type="button"
                disabled={isReading}
                onClick={triggerUpload}
              >
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 15v4h14v-4" />
                </svg>
                <span>إرفاق ملف الإكسل</span>
              </button>

              {!isInstalled && (
                <button
                  className="button button-outline button-primary install-app"
                  type="button"
                  onClick={handleInstallClick}
                >
                  <span>تثبيت كتطبيق أندرويد</span>
                </button>
              )}
            </div>
            <p className="format-note">
              يدعم صيغ xlsx و xls و csv، ويعمل بالكامل دون إنترنت.
              <br />
              كل المعالجة تجري داخل جهازك دون إرسال أي بيانات.
            </p>
          </section>
        ) : (
          <section
            className={`data-view ${viewMode === 'cards' ? 'view-cards' : 'view-table'}`}
            id="dataView"
            aria-label="بيانات الملف"
          >
            <div className="data-heading">
              <div className="data-title-group">
                <p className="eyebrow">بيانات الملف</p>
                <h1 id="sheetHeading">{sheetName || 'عرض بيانات ملف الإكسل'}</h1>
                <div className="file-meta" id="fileMeta">
                  {fileMetaText}
                </div>
              </div>
              <div className="data-actions">
                {!isInstalled && (
                  <button
                    className="button button-outline install-app"
                    id="installApp"
                    type="button"
                    onClick={handleInstallClick}
                  >
                    تثبيت كتطبيق
                  </button>
                )}
                <button
                  className="button button-outline"
                  id="replaceUpload"
                  type="button"
                  onClick={triggerUpload}
                >
                  إرفاق ملف جديد
                </button>
                <button
                  className="button button-outline"
                  type="button"
                  aria-label="نسخ البيانات المعروضة"
                  onClick={handleCopyData}
                >
                  <span>نسخ البيانات</span>
                </button>
                <button
                  className="button button-outline capture-button"
                  id="captureImage"
                  type="button"
                  aria-label="حفظ صورة للبيانات المعروضة"
                  title="حفظ صورة للبيانات المعروضة"
                  disabled={isCapturing}
                  onClick={handleCaptureImage}
                >
                  <svg viewBox="0 0 24 24" aria-hidden="true">
                    <path d="M4 7.5h3l1.5-2h7l1.5 2h3v12H4z" />
                    <circle cx="12" cy="13" r="3.5" />
                  </svg>
                  <span>حفظ صورة</span>
                </button>
                <button
                  className="button button-quiet"
                  id="removeFile"
                  type="button"
                  aria-label="إزالة الملف"
                  onClick={handleRemoveFile}
                >
                  إزالة الملف
                </button>
              </div>
            </div>

            <div className="toolbar">
              <label className="search-box" htmlFor="searchInput">
                <svg viewBox="0 0 24 24" aria-hidden="true">
                  <circle cx="10.8" cy="10.8" r="6.8" />
                  <path d="m16 16 4 4" />
                </svg>
                <input
                  ref={searchInputRef}
                  id="searchInput"
                  type="search"
                  placeholder="ابحث في البيانات…"
                  autoComplete="off"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                />
                {searchQuery && (
                  <button
                    id="clearSearch"
                    className="clear-search"
                    type="button"
                    aria-label="مسح البحث"
                    onClick={() => {
                      setSearchQuery('');
                      searchInputRef.current?.focus();
                    }}
                  >
                    ×
                  </button>
                )}
              </label>

              <div className="toolbar-meta">
                {sheetNames.length > 1 && (
                  <label className="sheet-control" id="sheetControl">
                    <span>ورقة العمل</span>
                    <select
                      id="sheetSelect"
                      aria-label="اختر ورقة العمل"
                      value={sheetName}
                      onChange={(e) => handleSheetChange(e.target.value)}
                    >
                      {sheetNames.map((name) => (
                        <option key={name} value={name}>
                          {name}
                        </option>
                      ))}
                    </select>
                  </label>
                )}
                <span className="results-count" id="resultsCount">
                  {normalizedQuery
                    ? `${formatNumber(filteredIndices.length)} نتيجة`
                    : `${formatNumber(rows.length)} صف`}
                </span>
              </div>

              <div className="view-mode" role="group" aria-label="طريقة عرض البيانات">
                <button
                  className="view-mode-button"
                  id="cardsMode"
                  type="button"
                  aria-label="عرض قائمة"
                  title="عرض قائمة"
                  aria-pressed={viewMode === 'cards'}
                  onClick={() => setViewMode('cards')}
                >
                  <svg viewBox="0 0 24 24" aria-hidden="true">
                    <path d="M9 5h11M9 12h11M9 19h11M4 5h.01M4 12h.01M4 19h.01" />
                  </svg>
                </button>
                <button
                  className="view-mode-button"
                  id="tableMode"
                  type="button"
                  aria-label="عرض جدول"
                  title="عرض جدول"
                  aria-pressed={viewMode === 'table'}
                  onClick={() => setViewMode('table')}
                >
                  <svg viewBox="0 0 24 24" aria-hidden="true">
                    <rect x="3" y="4" width="18" height="16" rx="2" />
                    <path d="M3 9h18M9 9v11" />
                  </svg>
                </button>
              </div>
            </div>

            {summaryStats.length > 0 && (
              <div className="summary-stats" id="summaryStats" aria-label="ملخص الديون">
                {summaryStats.map((stat) => (
                  <div
                    className={`summary-stat${isDebtHighlightColumn(stat.title) ? ' summary-stat--debt' : ''}`}
                    key={stat.title}
                  >
                    <span>{stat.title}</span>
                    <strong>{stat.formattedTotal}</strong>
                  </div>
                ))}
              </div>
            )}

            <div
              className="table-frame"
              id="tableFrame"
              tabIndex={0}
              aria-label="جدول بيانات الملف، يمكن التمرير أفقياً"
            >
              <table id="dataTable">
                {!showEmptyRow && (
                  <thead>
                    <tr>
                      {headers.map((header, idx) => (
                        <th
                          key={idx}
                          scope="col"
                          className={
                            isDebtHighlightColumn(header) ? 'debt-highlight-cell' : undefined
                          }
                        >
                          {header || `عمود ${idx + 1}`}
                        </th>
                      ))}
                    </tr>
                  </thead>
                )}
                <tbody>
                  {showEmptyRow ? (
                    <tr className="empty-row">
                      <td colSpan={Math.max(headers.length, 1)}>
                        {isEmptySheet
                          ? 'لا توجد بيانات في ورقة العمل هذه.'
                          : 'لا توجد نتائج مطابقة لبحثك.'}
                      </td>
                    </tr>
                  ) : (
                    renderedIndices.map((rowIndex) => {
                      const row = rows[rowIndex] ?? [];
                      const cardTitle =
                        titleColumnIndex >= 0
                          ? formatCellDisplay(
                              row[titleColumnIndex],
                              headers[titleColumnIndex],
                              headerKinds[titleColumnIndex]
                            )
                          : undefined;

                      return (
                        <tr
                          key={rowIndex}
                          data-row={String(rowIndex + 1)}
                          data-card-title={cardTitle}
                        >
                          {row.map((cell, colIdx) => {
                            const label = headers[colIdx] || `عمود ${colIdx + 1}`;
                            const display = formatCellDisplay(
                              cell,
                              headers[colIdx],
                              headerKinds[colIdx]
                            );
                            const cellClasses = [
                              colIdx === titleColumnIndex ? 'record-title-cell' : '',
                              isDebtHighlightColumn(headers[colIdx] ?? '')
                                ? 'debt-highlight-cell'
                                : '',
                            ]
                              .filter(Boolean)
                              .join(' ');
                            return (
                              <td
                                key={colIdx}
                                data-label={label}
                                className={cellClasses || undefined}
                                title={display}
                              >
                                {display}
                              </td>
                            );
                          })}
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            <div className="table-footer">
              <span id="pageStatus">
                {filteredIndices.length > PAGE_SIZE
                  ? `عرض ${formatNumber(renderedIndices.length)} من ${formatNumber(
                      filteredIndices.length
                    )} صف`
                  : ''}
              </span>
              {renderedIndices.length < filteredIndices.length && (
                <button
                  className="button button-outline load-more"
                  id="loadMore"
                  type="button"
                  onClick={() => setVisibleCount((prev) => prev + PAGE_SIZE)}
                >
                  عرض المزيد
                </button>
              )}
            </div>

            <p className="privacy-note">
              <span className="privacy-dot" aria-hidden="true" />
              تتم معالجة الملف على جهازك فقط — لا يتم رفع بياناتك
            </p>
          </section>
        )}
      </main>

      {toast && (
        <div
          className={`toast${toast.isError ? ' status-error' : ''}`}
          id="toast"
          role="status"
          aria-live="polite"
        >
          {toast.message}
        </div>
      )}

      {!isOnline && (
        <div className="offline-banner" role="status" aria-live="polite">
          <span className="offline-dot" aria-hidden="true" />
          <span>وضع عدم الاتصال — يعمل التطبيق بالكامل من جهازك</span>
        </div>
      )}

      <dialog
        ref={helpDialogRef}
        id="helpDialog"
        className="help-dialog"
        onClick={(e) => {
          if (e.target === helpDialogRef.current) {
            helpDialogRef.current.close();
          }
        }}
      >
        <button
          className="dialog-close"
          id="closeHelp"
          type="button"
          aria-label="إغلاق"
          onClick={() => helpDialogRef.current?.close()}
        >
          ×
        </button>
        <span className="brand-mark dialog-mark" aria-hidden="true">
          ؟
        </span>
        <h2>عن استفسار</h2>
        <p>
          اعرض بيانات ملفات Excel وCSV وابحث فيها بسرعة فائقة. تتم قراءة ملفك وحفظه محلياً داخل
          جهازك بالكامل دون الحاجة للاتصال بالإنترنت أو أي خادم خارجي. لتثبيته كتطبيق أندرويد مستقل،
          اضغط «تثبيت التطبيق» أو اختر «الإضافة إلى الشاشة الرئيسية» من قائمة المتصفح.
        </p>
        <div className="dialog-actions">
          {!isInstalled && (
            <button
              className="button button-outline"
              type="button"
              onClick={() => {
                helpDialogRef.current?.close();
                handleInstallClick();
              }}
            >
              تثبيت التطبيق
            </button>
          )}
          {!isInstalled && isOnline && (
            <button
              className="button button-outline"
              type="button"
              onClick={() => {
                helpDialogRef.current?.close();
                handleDownloadProjectZip();
              }}
            >
              تنزيل ملف GitHub (.zip)
            </button>
          )}
          <button
            className="button button-dark dialog-ok"
            id="helpOk"
            type="button"
            onClick={() => helpDialogRef.current?.close()}
          >
            حسناً
          </button>
        </div>
      </dialog>

      <dialog
        ref={captureDialogRef}
        id="capturePreviewDialog"
        className="capture-preview-dialog"
        onClose={() => setCapturePreview(null)}
        onClick={(e) => {
          if (e.target === captureDialogRef.current) {
            closeCapturePreview();
          }
        }}
      >
        <button
          className="dialog-close"
          type="button"
          aria-label="إغلاق المعاينة"
          onClick={closeCapturePreview}
        >
          ×
        </button>
        <div className="capture-preview-header">
          <h2>معاينة الصورة</h2>
          {capturePreview && (
            <span className="capture-preview-meta">
              تشمل {formatNumber(capturePreview.included)} من {formatNumber(capturePreview.loaded)}{' '}
              سجلاً
            </span>
          )}
        </div>
        <div className="capture-preview-frame">
          {capturePreview && (
            <img src={capturePreview.dataUrl} alt="معاينة صورة البيانات الملتقطة" />
          )}
        </div>
        <div className="capture-preview-actions">
          <button
            className="button button-dark"
            id="shareCaptureButton"
            type="button"
            onClick={handleShareCapture}
          >
            <svg viewBox="0 0 24 24" aria-hidden="true">
              <circle cx="18" cy="5" r="3" />
              <circle cx="6" cy="12" r="3" />
              <circle cx="18" cy="19" r="3" />
              <path d="M8.59 13.51 15.42 17.49M15.41 6.51 8.59 10.49" />
            </svg>
            <span>مشاركة الصورة</span>
          </button>
          <button
            className="button button-outline"
            id="saveCaptureButton"
            type="button"
            onClick={handleSaveCapture}
          >
            <svg viewBox="0 0 24 24" aria-hidden="true">
              <path d="M12 4v12m0 0-4.5-4.5M12 16l4.5-4.5M5 19h14" />
            </svg>
            <span>حفظ الصورة</span>
          </button>
          <button
            className="button button-quiet"
            type="button"
            onClick={closeCapturePreview}
          >
            إغلاق
          </button>
        </div>
      </dialog>
    </div>
  );
}
