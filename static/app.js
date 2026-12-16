/* Protocol Excel Diff Workbench — Vue 3 Application Logic */
(function () {
  "use strict";

  const { createApp, ref, reactive, computed, watch, onMounted, onBeforeUnmount, nextTick } = Vue;

  const THEME_STORAGE_KEY = "protocol_diff_theme";

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function formatApiError(data, fallback) {
    if (!data || !data.detail) return fallback;
    if (typeof data.detail === "string") return data.detail;
    if (Array.isArray(data.detail)) {
      return data.detail.map((e) => (e && e.msg ? e.msg : String(e))).join("；") || fallback;
    }
    return fallback;
  }

  function toPositiveIntOrNull(v) {
    const n = Number(v);
    return Number.isInteger(n) && n >= 1 ? n : null;
  }

  function buildSafeMarkedRenderer() {
    if (!window.marked || typeof window.marked.Renderer !== "function") return null;
    const renderer = new window.marked.Renderer();
    renderer.html = (raw) => escapeHtml(typeof raw === "object" && raw !== null ? raw.text : raw);
    renderer.image = (_href, _title, text) => escapeHtml(typeof _href === "object" && _href !== null ? _href.text : text || "");
    renderer.link = (hrefOrTok, _title, text) => {
      const rawHref = typeof hrefOrTok === "object" && hrefOrTok !== null ? hrefOrTok.href : hrefOrTok;
      const rawText = typeof hrefOrTok === "object" && hrefOrTok !== null ? hrefOrTok.text : text;
      const href = String(rawHref || "").trim();
      const label = escapeHtml(rawText || href);
      if (/^(https?:|mailto:)/i.test(href)) {
        return `<a href="${escapeHtml(href)}" target="_blank" rel="noopener noreferrer" style="color: var(--accent); text-decoration: underline;">${label}</a>`;
      }
      return label;
    };
    return renderer;
  }
  const safeMarkedRenderer = buildSafeMarkedRenderer();

  createApp({
    setup() {
      // ---------------- Theme & Shell ----------------
      const savedTheme = localStorage.getItem(THEME_STORAGE_KEY) || "dark";
      const theme = ref(savedTheme === "light" ? "light" : "dark");
      document.documentElement.setAttribute("data-theme", theme.value);

      const sidebarCollapsed = ref(false);
      const appMode = ref("excel"); // 'excel' | 'doc' | 'library'
      const modeTabLibrary = ref(null);
      const viewMode = ref("welcome"); // 'welcome' | 'upload' | 'diff'

      // ---------------- Launch Welcome Page Motion State ----------------
      const welcomeCanvas = ref(null);
      const chaptersSection = ref(null);
      const archSection = ref(null);
      const welcomeSimMode = ref("excel"); // 'excel' | 'doc'
      const welcomeSimStep = ref(0); // 0 | 1 | 2
      const welcomeHeroPaused = ref(false);
      const welcomeDiagramPaused = ref(false);
      const welcomeDiagramKey = ref(0);
      const welcomeChapterIdx = ref(0);
      const welcomeChapterProgress = ref(0);
      const welcomeChapters = [
        {
          id: "unmerge",
          title: "合并单元格展开与噪声过滤",
          desc: "自动展开 Excel 大类合并区并向下填充归属，默认过滤隐藏列与 PDF 页眉页脚、目录页码。",
          stageLabel: "Unmerge & Noise Cleaning · 自动预处理",
        },
        {
          id: "align",
          title: "四阶段防错位与条款顺延对齐",
          desc: "先按主键/条款号精确匹配，再以综合相似度识别插行、重命名与编号顺延，彻底杜绝级联误报。",
          stageLabel: "Anti-Shift Alignment · 抗插行与改号配对",
        },
        {
          id: "export",
          title: "中英文词级精校与确认表导出",
          desc: "精准标出数值、公差与材料微调，支持单条 AI 换版研判与三色高亮 Excel 确认表一键交付。",
          stageLabel: "Token Diff & Report Export · 词级精校交付",
        },
      ];
      const welcomeProofCounts = reactive({
        stages: 4,
        clauseStages: 3,
        offline: 100,
        macroRisk: 0,
      });

      let welcomeSimTimer = null;
      let welcomeSimLastRestart = 0;
      let welcomeDiagramLastRestart = 0;
      let welcomeCanvasRaf = null;
      let welcomeProofRolled = false;
      let welcomeProofRaf = null;
      let welcomeProofObserver = null;
      let welcomeManualChapterLockUntil = 0;
      const welcomePointer = { x: 0.62, y: 0.48, tx: 0.62, ty: 0.48, active: false };
      let welcomeCanvasDrawStatic = null;

      // Topbar Mode Switcher Sliding Pill
      const modeTabExcel = ref(null);
      const modeTabDoc = ref(null);
      const modePillStyle = reactive({
        transform: "translateX(3px)",
        width: "0px",
        opacity: 0,
      });

      // ---------------- History & Active Comparison ----------------
      const historyList = ref([]);
      const activeComparison = ref(null);

      // ---------------- Upload & Sheet Inspection ----------------
      const oldFileInput = ref(null);
      const newFileInput = ref(null);
      const oldFile = ref(null);
      const newFile = ref(null);
      const dragOverOld = ref(false);
      const dragOverNew = ref(false);
      const inspectLoading = ref(false);
      const inspectData = ref(null);
      const uploadError = ref("");

      const sheetConfigs = ref([]);
      const options = reactive({
        ignore_whitespace: true,
        ignore_newlines: true,
        ignore_hidden: true,
      });

      // ---------------- 4-Stage Comparison Progress ----------------
      const comparing = ref(false);
      const compareStepIndex = ref(0);
      const compareSteps = [
        { key: "read", title: "读取工作簿", desc: "提取公式缓存值，忽略宏代码" },
        { key: "unmerge", title: "展开合并单元格", desc: "填充大类归属，过滤隐藏行列" },
        { key: "align", title: "主键智能对齐", desc: "精确匹配与模糊防错位配对" },
        { key: "diff", title: "生成差异视图", desc: "计算中英文词级增删改高亮" },
      ];

      // ---------------- Diff View State ----------------
      const activeSheetIdx = ref(0);
      const statusFilter = ref("changes"); // 'changes' | 'added' | 'deleted' | 'modified' | 'unchanged' | 'all'
      const tagFilter = ref("all"); // 'all' | 'starred' | 'reviewed' | 'unreviewed'
      const searchQuery = ref("");
      const expandedUid = ref(null);
      const detailMode = ref("side"); // 'side' | 'inline'
      const rowRenderLimit = ref(150);
      const searchInput = ref(null);

      // Sliding Pill Indicator
      const sheetTabsWrap = ref(null);
      const sheetTabEls = new Map();
      const pillStyle = reactive({
        transform: "translateX(0px)",
        width: "0px",
        opacity: 0,
      });

      // KPI Count-up State
      const animatedKpi = reactive({
        total: 0,
        changed: 0,
        added: 0,
        deleted: 0,
        modified: 0,
        unchanged: 0,
      });
      let kpiRafId = null;

      // Engineer Review Auto-Save
      const noteSavingUid = ref(null);
      const noteSavedUid = ref(null);
      const noteTimers = new Map();

      // AI Streaming State
      const aiStreamingUid = ref(null);
      const aiStreamBuffer = ref("");
      const aiErrorByUid = reactive({});
      let aiAbortController = null;

      // API Settings Modal
      const showApiModal = ref(false);
      const showApiKey = ref(false);
      const fetchingModels = ref(false);
      const savingApi = ref(false);
      const apiModalError = ref("");
      const apiSettings = reactive({
        base_url: "",
        api_key: "",
        model: "",
        models: [],
        configured: false,
      });
      const apiForm = reactive({
        base_url: "",
        api_key: "",
        model: "",
        models: [],
      });

      // Reconfigure Modal (Excel)
      const showReconfigModal = ref(false);
      const recomparing = ref(false);
      const reconfigForm = reactive({
        sheet_configs: [],
        ignore_whitespace: true,
        ignore_newlines: true,
        ignore_hidden: true,
      });

      // ---------------- Mode B: Standard Document Diff (ISO / GB / ASTM) ----------------
      const docOldFileInput = ref(null);
      const docNewFileInput = ref(null);
      const docOldFile = ref(null);
      const docNewFile = ref(null);
      const docDragOverOld = ref(false);
      const docDragOverNew = ref(false);
      const docInspectLoading = ref(false);
      const docInspectData = ref(null);
      const docUploadError = ref("");
      const docOptions = reactive({
        crop_header_footer: true,
        header_ratio: 0.08,
        footer_ratio: 0.08,
        skip_toc: true,
        ignore_whitespace: true,
        ignore_newlines: true,
        ignore_standard_years: true,
        ignore_layout_noise: true,
        frequency_filter: true,
      });
      const hideNoise = ref(true);
      const rawDiffOpen = reactive({});
      const triage = reactive({
        running: false,
        message: "",
        current: 0,
        total: 0,
        jobId: "",
        failedBatches: [],
      });
      const pdfDrawer = reactive({ open: false, oldPage: 0, newPage: 0, oldUrl: "", newUrl: "", zoom: 1.2 });
      const updateStatus = reactive({ current_version: "2.1.0", latest_version: "", has_update: false, changelog: "", error: "", repo: "", branch: "main" });
      const updateForm = reactive({ repo: "Meacle/standard-diff-workbench", branch: "main" });
      const showUpdateModal = ref(false);
      const updateApplying = ref(false);
      let triageAbort = null;
      const docComparing = ref(false);
      const docCompareStepIndex = ref(0);
      const docCompareSteps = [
        { key: "extract", title: "提取标准全文", desc: "解析 PDF 文本块或 Word 段落与内嵌表格" },
        { key: "clean", title: "清洗页眉目录", desc: "裁剪上下页眉页脚，隔离目录与水印" },
        { key: "clause", title: "条款抗顺延对齐", desc: "识别条款层级结构与顺延改号配对" },
        { key: "diff", title: "生成差异视图", desc: "计算数值、公差与措辞词级高亮" },
      ];
      const docStatusFilter = ref("changes"); // 'changes' | 'added' | 'deleted' | 'modified' | 'renumbered' | 'unchanged' | 'all'
      const docTagFilter = ref("all");
      const docSearchQuery = ref("");
      const docSearchInput = ref(null);
      const docDetailMode = ref("side"); // 'side' | 'inline'
      const docOutlineCollapsed = ref(false);
      const docOutlineChangesOnly = ref(false);
      const docActiveClauseUid = ref(null);
      const docFlashUid = ref(null);
      const docAuxOpen = reactive({});
      const docRowRenderLimit = ref(120);
      const docAnimatedKpi = reactive({
        total: 0,
        changed: 0,
        added: 0,
        deleted: 0,
        modified: 0,
        renumbered: 0,
        unchanged: 0,
      });
      let docKpiRafId = null;
      let docFlashTimer = null;
      let docInspectSeq = 0;

      const showDocReconfigModal = ref(false);
      const docRecomparing = ref(false);
      const docReconfigForm = reactive({
        crop_header_footer: true,
        header_pct: 8,
        footer_pct: 8,
        skip_toc: true,
        ignore_whitespace: true,
        ignore_newlines: true,
        ignore_standard_years: true,
        ignore_layout_noise: true,
        frequency_filter: true,
      });

      // Modal Refs, Focus Restore & Destructive Delete Confirmation
      const apiModalPanel = ref(null);
      const reconfigModalPanel = ref(null);
      const docReconfigModalPanel = ref(null);
      const deleteModalPanel = ref(null);
      const deleteCancelBtn = ref(null);
      const deleteConfirmTarget = ref(null);
      const deletingHistory = ref(false);
      let lastFocusedEl = null;

      // Toast
      const toastMessage = ref("");
      const toastType = ref("ok");
      let toastTimer = null;

      function showToast(msg, type = "ok") {
        toastMessage.value = msg;
        toastType.value = type;
        if (toastTimer) clearTimeout(toastTimer);
        toastTimer = setTimeout(() => {
          toastMessage.value = "";
        }, 3200);
      }

      // ---------------- Helpers ----------------
      function captureFocusAndMoveTo(targetRef) {
        if (toastTimer) {
          clearTimeout(toastTimer);
          toastTimer = null;
        }
        toastMessage.value = "";
        if (!lastFocusedEl && document.activeElement instanceof HTMLElement) {
          lastFocusedEl = document.activeElement;
        }
        nextTick(() => {
          const el = targetRef && targetRef.value;
          if (el && typeof el.focus === "function") {
            el.focus();
          }
        });
      }

      function restoreModalFocus() {
        const el = lastFocusedEl;
        lastFocusedEl = null;
        nextTick(() => {
          if (el && typeof el.focus === "function" && document.contains(el)) {
            el.focus();
          } else {
            const main = document.getElementById("main-content");
            if (main && typeof main.focus === "function") main.focus();
          }
        });
      }

      function toggleTheme() {
        const style = document.createElement("style");
        style.textContent = "*,*::before,*::after{transition:none !important}";
        document.head.appendChild(style);
        theme.value = theme.value === "dark" ? "light" : "dark";
        document.documentElement.setAttribute("data-theme", theme.value);
        localStorage.setItem(THEME_STORAGE_KEY, theme.value);
        void document.body.offsetHeight;
        requestAnimationFrame(() => {
          requestAnimationFrame(() => {
            style.remove();
          });
        });
      }

      function shortName(name) {
        if (!name) return "";
        return name.replace(/\.(xlsx|xlsm|pdf|docx)$/i, "");
      }

      function splitNameTail(name) {
        const s = shortName(name);
        if (!s || s.length <= 12) return { head: s, tail: "" };
        const suffixMatch = s.match(/([_\-\s.]?(?:v?\d{2,4}(?:\.\d+)?|rev\s*\d+|r\d+))$/i);
        if (suffixMatch && suffixMatch[1].length >= 4 && suffixMatch[1].length <= 9 && s.length - suffixMatch[1].length >= 6) {
          const tail = suffixMatch[1];
          return { head: s.slice(0, s.length - tail.length), tail };
        }
        return { head: s.slice(0, s.length - 6), tail: s.slice(-6) };
      }

      function formatRowCoord(row) {
        if (!row) return "—";
        if (row.status === "added") return row.new_row ? `新 R${row.new_row}` : "新";
        if (row.status === "deleted") return row.old_row ? `旧 R${row.old_row}` : "旧";
        if (row.old_row && row.new_row && row.old_row !== row.new_row) return `R${row.old_row} → R${row.new_row}`;
        return row.new_row ? `R${row.new_row}` : (row.old_row ? `R${row.old_row}` : "—");
      }

      function formatClauseCoord(cl) {
        if (!cl) return "—";
        if (cl.status === "added") return cl.new_clause_id ? `新 ${cl.new_clause_id}` : "新";
        if (cl.status === "deleted") return cl.old_clause_id ? `旧 ${cl.old_clause_id}` : "旧";
        if (cl.old_clause_id && cl.new_clause_id && cl.old_clause_id !== cl.new_clause_id) {
          return `${cl.old_clause_id} → ${cl.new_clause_id}`;
        }
        return cl.new_clause_id || cl.old_clause_id || "—";
      }

      function formatPageCoord(cl) {
        if (!cl) return "";
        const clean = (v) => {
          const t = String(v || "").trim();
          return !t || t === "-" || t === "—" || t === "–" ? "" : t;
        };
        const o = clean(cl.old_page);
        const n = clean(cl.new_page);
        if (o && n && o !== n) return `${o} → ${n}`;
        return n || o || "";
      }

      function isDocAuxOpen(cl) {
        if (!cl) return false;
        const uid = cl.row_uid;
        const rev = getReview(uid);
        return Boolean(
          docAuxOpen[uid] ||
          rev.note ||
          rev.ai_summary ||
          aiStreamingUid.value === uid ||
          aiErrorByUid[uid]
        );
      }

      function openDocNote(uid) {
        docAuxOpen[uid] = true;
        nextTick(() => {
          const el = document.getElementById("doc-note-" + uid);
          if (el && typeof el.focus === "function") el.focus();
        });
      }

      function formatFileSize(bytes) {
        if (!bytes && bytes !== 0) return "";
        if (bytes < 1024) return bytes + " B";
        if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
        return (bytes / (1024 * 1024)).toFixed(2) + " MB";
      }

      function formatShortTime(iso) {
        if (!iso) return "";
        const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/);
        if (!m) return String(iso).slice(0, 16);
        return `${m[2]}-${m[3]} ${m[4]}:${m[5]}`;
      }

      function totalMerged(book) {
        if (!book || !book.sheets) return 0;
        return book.sheets.reduce((acc, s) => acc + (s.merged_count || 0), 0);
      }

      function statusText(st) {
        const map = { added: "新增", deleted: "删除", modified: "修改", unchanged: "无变化" };
        return map[st] || st;
      }

      function summarizeRowCells(cells, keyDisplay, categoryVal) {
        if (!cells) return "";
        const catNorm = String(categoryVal || "").trim();
        const parts = [];
        for (const [k, v] of Object.entries(cells)) {
          const val = String(v || "").trim();
          if (!val || val === keyDisplay) continue;
          if (catNorm && val === catNorm) continue;
          parts.push(`${k}: ${val}`);
          if (parts.length >= 3) break;
        }
        return parts.join(" · ") || "—";
      }

      function renderMarkdown(mdText) {
        const raw = String(mdText || "");
        if (window.marked && typeof window.marked.parse === "function") {
          return window.marked.parse(raw, { breaks: true, renderer: safeMarkedRenderer || undefined });
        }
        return escapeHtml(raw).replace(/\n/g, "<br/>");
      }

      // ---------------- Computed ----------------
      const hasOpenModal = computed(() =>
        Boolean(
          showApiModal.value ||
          showReconfigModal.value ||
          showDocReconfigModal.value ||
          deleteConfirmTarget.value ||
          librarySearchOpen.value ||
          libraryMeta.value
        )
      );

      const enabledSheetCount = computed(() =>
        sheetConfigs.value.filter((c) => c.enabled && (c.old_sheet || c.new_sheet)).length
      );

      const resultSheets = computed(() => {
        if (!activeComparison.value || !activeComparison.value.result) return [];
        return activeComparison.value.result.sheets || [];
      });

      const currentSheet = computed(() => {
        if (!resultSheets.value.length) return null;
        return resultSheets.value[activeSheetIdx.value] || resultSheets.value[0];
      });

      function getReview(rowUid) {
        if (!activeComparison.value) return { tag: "", note: "", ai_summary: "" };
        const rev = (activeComparison.value.reviews || {})[rowUid];
        return rev || { tag: "", note: "", ai_summary: "" };
      }

      const filteredRows = computed(() => {
        const sh = currentSheet.value;
        if (!sh || !sh.rows) return [];
        const q = searchQuery.value.trim().toLowerCase();
        const stF = statusFilter.value;
        const tgF = tagFilter.value;

        return sh.rows.filter((row) => {
          if (hideNoise.value && levelOf(row.row_uid) === "NOISE") return false;
          if (stF === "changes" && row.status === "unchanged") return false;
          if (stF !== "changes" && stF !== "all" && row.status !== stF) return false;

          if (tgF !== "all") {
            const rev = getReview(row.row_uid);
            if (tgF === "starred" && rev.tag !== "starred") return false;
            if (tgF === "reviewed" && rev.tag !== "reviewed") return false;
            if (tgF === "unreviewed" && rev.tag) return false;
          }

          if (q) {
            const rev = getReview(row.row_uid);
            const hay = [
              row.category || "",
              row.key_display || "",
              (row.changed_columns || []).join(" "),
              Object.values(row.old_cells || {}).join(" "),
              Object.values(row.new_cells || {}).join(" "),
              rev.note || "",
              rev.ai_summary || "",
            ]
              .join(" ")
              .toLowerCase();
            if (!hay.includes(q)) return false;
          }
          return true;
        });
      });

      const visibleRows = computed(() => filteredRows.value.slice(0, rowRenderLimit.value));

      // ---------------- Mode B Computed ----------------
      const docScanWarnings = computed(() => {
        const list = [];
        if (docInspectData.value?.old?.scan_warning) {
          list.push(`旧版（${docInspectData.value.old.filename}）：${docInspectData.value.old.scan_warning}`);
        }
        if (docInspectData.value?.new?.scan_warning) {
          list.push(`新版（${docInspectData.value.new.filename}）：${docInspectData.value.new.scan_warning}`);
        }
        return list;
      });

      const activeDocScanWarnings = computed(() => {
        if (!activeComparison.value || activeComparison.value.mode !== "doc") return [];
        const res = activeComparison.value.result || {};
        const list = [];
        if (res.old_meta?.scan_warning) {
          list.push(`旧版（${activeComparison.value.old_filename}）：${res.old_meta.scan_warning}`);
        }
        if (res.new_meta?.scan_warning) {
          list.push(`新版（${activeComparison.value.new_filename}）：${res.new_meta.scan_warning}`);
        }
        return list;
      });

      const docClauses = computed(() => {
        if (!activeComparison.value || activeComparison.value.mode !== "doc") return [];
        return (activeComparison.value.result && activeComparison.value.result.clauses) || [];
      });

      const outlineClauses = computed(() => {
        if (!docOutlineChangesOnly.value) return docClauses.value;
        return docClauses.value.filter((c) => c.status !== "unchanged");
      });

      const filteredDocClauses = computed(() => {
        const list = docClauses.value;
        const stF = docStatusFilter.value;
        const tgF = docTagFilter.value;
        const q = docSearchQuery.value.trim().toLowerCase();

        return list.filter((cl) => {
          if (hideNoise.value && levelOf(cl.row_uid) === "NOISE") return false;
          if (stF === "changes" && cl.status === "unchanged") return false;
          if (stF !== "changes" && stF !== "all" && cl.status !== stF) return false;

          if (tgF !== "all") {
            const rev = getReview(cl.row_uid);
            if (tgF === "starred" && rev.tag !== "starred") return false;
            if (tgF === "reviewed" && rev.tag !== "reviewed") return false;
            if (tgF === "unreviewed" && rev.tag) return false;
          }

          if (q) {
            const rev = getReview(cl.row_uid);
            const hay = [
              cl.old_clause_id || "",
              cl.new_clause_id || "",
              cl.title || "",
              cl.old_content || "",
              cl.new_content || "",
              rev.note || "",
              rev.ai_summary || "",
            ]
              .join(" ")
              .toLowerCase();
            if (!hay.includes(q)) return false;
          }
          return true;
        });
      });

      const visibleDocClauses = computed(() => filteredDocClauses.value.slice(0, docRowRenderLimit.value));

      // ---------------- Topbar Mode Pill Indicator ----------------
      function updateModePill() {
        nextTick(() => {
          const el = appMode.value === "library" ? modeTabLibrary.value : appMode.value === "doc" ? modeTabDoc.value : modeTabExcel.value;
          if (!el) return;
          modePillStyle.transform = `translateX(${el.offsetLeft}px)`;
          modePillStyle.width = `${el.offsetWidth}px`;
          modePillStyle.opacity = 1;
        });
      }

      function switchAppMode(targetMode) {
        if (viewMode.value === "welcome") {
          enterWorkbench(targetMode);
          return;
        }
        if (targetMode === "library") {
          appMode.value = "library";
          viewMode.value = "library";
          loadLibrary();
          updateModePill();
          return;
        }
        if (appMode.value === targetMode) return;
        abortActiveAiStream();
        toastMessage.value = "";
        appMode.value = targetMode;
        if (activeComparison.value && (activeComparison.value.mode || "excel") === targetMode) {
          viewMode.value = "diff";
          if (targetMode === "excel") updatePill();
          else animateDocKpiTo(activeComparison.value.summary || {});
        } else {
          viewMode.value = "upload";
        }
        updateModePill();
      }

      function enterWorkbench(targetMode) {
        abortActiveAiStream();
        toastMessage.value = "";
        if (targetMode === "library") {
          appMode.value = "library";
          viewMode.value = "library";
          loadLibrary();
          updateModePill();
          return;
        }
        const nextMode = targetMode === "doc" ? "doc" : "excel";
        appMode.value = nextMode;
        if (activeComparison.value && (activeComparison.value.mode || "excel") === nextMode) {
          viewMode.value = "diff";
          if (nextMode === "excel") updatePill();
          else animateDocKpiTo(activeComparison.value.summary || {});
        } else {
          viewMode.value = "upload";
        }
        window.scrollTo(0, 0);
        updateModePill();
      }

      function goToWelcome() {
        abortActiveAiStream();
        toastMessage.value = "";
        viewMode.value = "welcome";
        window.scrollTo(0, 0);
        updateModePill();
      }

      // ---------------- Welcome Page Motion Engine ----------------
      function prefersReducedMotion() {
        return Boolean(window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches);
      }

      function setWelcomeSimMode(m) {
        welcomeSimMode.value = m === "doc" ? "doc" : "excel";
        welcomeSimStep.value = prefersReducedMotion() ? 2 : 0;
        welcomeSimLastRestart = performance.now();
        if (!welcomeHeroPaused.value && !prefersReducedMotion()) {
          startWelcomeSimTimer();
        }
      }

      function startWelcomeSimTimer() {
        if (welcomeSimTimer) clearInterval(welcomeSimTimer);
        if (prefersReducedMotion()) {
          welcomeSimStep.value = 2;
          return;
        }
        welcomeSimTimer = setInterval(() => {
          if (welcomeHeroPaused.value || document.hidden || viewMode.value !== "welcome") return;
          welcomeSimStep.value = (welcomeSimStep.value + 1) % 3;
        }, 1200);
      }

      function restartWelcomeSim() {
        if (welcomeHeroPaused.value || prefersReducedMotion()) return;
        const now = performance.now();
        if (now - welcomeSimLastRestart < 800) return;
        welcomeSimLastRestart = now;
        welcomeSimStep.value = 0;
        startWelcomeSimTimer();
      }

      function toggleWelcomeHeroPause() {
        welcomeHeroPaused.value = !welcomeHeroPaused.value;
        if (welcomeHeroPaused.value) {
          if (welcomeSimTimer) {
            clearInterval(welcomeSimTimer);
            welcomeSimTimer = null;
          }
        } else {
          startWelcomeSimTimer();
        }
      }

      function restartDiagramPulse() {
        if (welcomeDiagramPaused.value || prefersReducedMotion()) return;
        const now = performance.now();
        if (now - welcomeDiagramLastRestart < 800) return;
        welcomeDiagramLastRestart = now;
        welcomeDiagramKey.value += 1;
      }

      function chapterFillScale(idx) {
        if (idx < welcomeChapterIdx.value) return 1;
        if (idx > welcomeChapterIdx.value) return 0;
        if (prefersReducedMotion()) return 1;
        const slice = 1 / welcomeChapters.length;
        const local = (welcomeChapterProgress.value - idx * slice) / slice;
        return Math.max(0.18, Math.min(1, local));
      }

      function selectWelcomeChapter(idx) {
        welcomeChapterIdx.value = idx;
        welcomeChapterProgress.value = (idx + 0.85) / welcomeChapters.length;
        welcomeManualChapterLockUntil = performance.now() + 900;
      }

      function onWelcomeScroll() {
        if (viewMode.value !== "welcome" || !chaptersSection.value) return;
        if (performance.now() < welcomeManualChapterLockUntil) return;
        const rect = chaptersSection.value.getBoundingClientRect();
        const scrollable = Math.max(1, rect.height - window.innerHeight);
        const raw = (-rect.top) / scrollable;
        const clamped = Math.max(0, Math.min(1, raw));
        welcomeChapterProgress.value = clamped;
        const idx = Math.min(welcomeChapters.length - 1, Math.floor(clamped * welcomeChapters.length));
        if (idx !== welcomeChapterIdx.value) {
          welcomeChapterIdx.value = idx;
        }
      }

      function onWelcomePointerMove(e) {
        if (viewMode.value !== "welcome") return;
        const w = window.innerWidth || 1440;
        const h = window.innerHeight || 900;
        welcomePointer.tx = Math.max(0, Math.min(1, e.clientX / w));
        welcomePointer.ty = Math.max(0, Math.min(1, e.clientY / h));
        welcomePointer.active = true;
      }

      function rollWelcomeProofNumbers() {
        if (welcomeProofRolled) return;
        welcomeProofRolled = true;
        if (prefersReducedMotion()) {
          welcomeProofCounts.stages = 4;
          welcomeProofCounts.clauseStages = 3;
          welcomeProofCounts.offline = 100;
          welcomeProofCounts.macroRisk = 0;
          return;
        }
        const targets = { stages: 4, clauseStages: 3, offline: 100, macroRisk: 0 };
        const startTime = performance.now();
        const duration = 950;
        function step(now) {
          const p = Math.min(1, (now - startTime) / duration);
          const eased = 1 - Math.pow(1 - p, 3);
          welcomeProofCounts.stages = Math.max(1, Math.round(targets.stages * eased));
          welcomeProofCounts.clauseStages = Math.max(1, Math.round(targets.clauseStages * eased));
          welcomeProofCounts.offline = Math.round(targets.offline * eased);
          welcomeProofCounts.macroRisk = 0;
          if (p < 1) {
            welcomeProofRaf = requestAnimationFrame(step);
          } else {
            Object.assign(welcomeProofCounts, targets);
            welcomeProofRaf = null;
          }
        }
        welcomeProofRaf = requestAnimationFrame(step);
      }

      function mountWelcomeCanvas() {
        const canvas = welcomeCanvas.value;
        if (!canvas) return;
        const ctx = canvas.getContext("2d");
        if (!ctx) return;

        let cw = 0;
        let ch = 0;
        function resizeCanvas() {
          const rect = canvas.getBoundingClientRect();
          const dpr = Math.min(window.devicePixelRatio || 1, 1.5);
          cw = Math.max(1, Math.round(rect.width));
          ch = Math.max(1, Math.round(rect.height));
          canvas.width = Math.round(cw * dpr);
          canvas.height = Math.round(ch * dpr);
          ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        }
        resizeCanvas();

        const startT = performance.now();
        let lastFrameTime = startT;
        let elapsedSec = 0;

        function drawFrame(sec) {
          ctx.clearRect(0, 0, cw, ch);
          const isDark = theme.value === "dark";
          const gridRgba = isDark ? "rgba(148, 163, 184, 0.065)" : "rgba(15, 23, 42, 0.055)";
          const wave1 = isDark ? "rgba(59, 130, 246, 0.24)" : "rgba(29, 78, 216, 0.16)";
          const wave2 = isDark ? "rgba(56, 189, 248, 0.17)" : "rgba(2, 132, 199, 0.13)";
          const crossRgba = isDark ? "rgba(56, 189, 248, 0.28)" : "rgba(29, 78, 216, 0.20)";

          // 1. Calibrated engineering coordinate grid
          const step = 48;
          ctx.strokeStyle = gridRgba;
          ctx.lineWidth = 1;
          ctx.beginPath();
          for (let x = (cw % step) * 0.5; x < cw; x += step) {
            ctx.moveTo(x, 0);
            ctx.lineTo(x, ch);
          }
          for (let y = (ch % step) * 0.5; y < ch; y += step) {
            ctx.moveTo(0, y);
            ctx.lineTo(cw, y);
          }
          ctx.stroke();

          // 2. Smooth pointer-reactive focal glow (cobalt/cyan only, zero violet)
          const px = welcomePointer.x * cw;
          const py = welcomePointer.y * ch;
          const grad = ctx.createRadialGradient(px, py, 12, px, py, Math.max(cw, ch) * 0.42);
          if (isDark) {
            grad.addColorStop(0, "rgba(59, 130, 246, 0.15)");
            grad.addColorStop(0.45, "rgba(56, 189, 248, 0.06)");
            grad.addColorStop(1, "rgba(15, 19, 26, 0)");
          } else {
            grad.addColorStop(0, "rgba(29, 78, 216, 0.10)");
            grad.addColorStop(0.45, "rgba(2, 132, 199, 0.04)");
            grad.addColorStop(1, "rgba(245, 247, 250, 0)");
          }
          ctx.fillStyle = grad;
          ctx.fillRect(0, 0, cw, ch);

          // 3. Drifting precision harmonic isolines
          const waves = [
            { amp: 24, freq: 0.0042, speed: 0.55, yBase: ch * 0.34, color: wave1, lw: 1.4 },
            { amp: 18, freq: 0.0056, speed: -0.42, yBase: ch * 0.52, color: wave2, lw: 1.2 },
            { amp: 20, freq: 0.0036, speed: 0.35, yBase: ch * 0.72, color: wave1, lw: 1.1 },
          ];
          for (const wv of waves) {
            ctx.strokeStyle = wv.color;
            ctx.lineWidth = wv.lw;
            ctx.beginPath();
            for (let x = 0; x <= cw; x += 14) {
              const dist = Math.abs(x - px);
              const lift = Math.max(0, 1 - dist / 260) * 14 * Math.sin(sec * 1.4);
              const y =
                wv.yBase +
                Math.sin(x * wv.freq + sec * wv.speed) * wv.amp +
                Math.cos(x * wv.freq * 0.5 - sec * 0.3) * (wv.amp * 0.45) -
                lift;
              if (x === 0) ctx.moveTo(x, y);
              else ctx.lineTo(x, y);
            }
            ctx.stroke();
          }

          // 4. Precision crosshair ticks along main grid intersections near focal field
          ctx.strokeStyle = crossRgba;
          ctx.lineWidth = 1;
          const xStart = (cw % step) * 0.5;
          const yStart = (ch % step) * 0.5;
          for (let gx = xStart; gx < cw; gx += step * 2) {
            for (let gy = yStart; gy < ch; gy += step * 2) {
              const d = Math.hypot(gx - px, gy - py);
              if (d < 340) {
                ctx.beginPath();
                ctx.moveTo(gx - 4, gy);
                ctx.lineTo(gx + 4, gy);
                ctx.moveTo(gx, gy - 4);
                ctx.lineTo(gx, gy + 4);
                ctx.stroke();
              }
            }
          }
        }

        welcomeCanvasDrawStatic = () => {
          resizeCanvas();
          drawFrame(elapsedSec);
        };

        if (prefersReducedMotion()) {
          drawFrame(1.4);
          return;
        }

        function loop(now) {
          if (viewMode.value !== "welcome") {
            welcomeCanvasRaf = null;
            return;
          }
          const dt = Math.min(0.05, (now - lastFrameTime) / 1000);
          lastFrameTime = now;
          const onScreen = window.scrollY < window.innerHeight * 1.15;
          if (!welcomeHeroPaused.value && !document.hidden && onScreen) {
            elapsedSec += dt;
            welcomePointer.x += (welcomePointer.tx - welcomePointer.x) * 0.08;
            welcomePointer.y += (welcomePointer.ty - welcomePointer.y) * 0.08;
            drawFrame(elapsedSec);
          }
          welcomeCanvasRaf = requestAnimationFrame(loop);
        }
        drawFrame(0);
        welcomeCanvasRaf = requestAnimationFrame(loop);
      }

      function mountWelcomeEffects() {
        teardownWelcomeEffects();
        nextTick(() => {
          if (viewMode.value !== "welcome") return;
          mountWelcomeCanvas();
          startWelcomeSimTimer();
          window.addEventListener("scroll", onWelcomeScroll, { passive: true });
          if (window.matchMedia && window.matchMedia("(pointer: fine)").matches) {
            window.addEventListener("pointermove", onWelcomePointerMove, { passive: true });
          }
          if (archSection.value && typeof IntersectionObserver !== "undefined") {
            welcomeProofObserver = new IntersectionObserver(
              (entries) => {
                if (entries.some((e) => e.isIntersecting)) {
                  rollWelcomeProofNumbers();
                  if (welcomeProofObserver) {
                    welcomeProofObserver.disconnect();
                    welcomeProofObserver = null;
                  }
                }
              },
              { threshold: 0.25 }
            );
            welcomeProofObserver.observe(archSection.value);
          }
          onWelcomeScroll();
        });
      }

      function teardownWelcomeEffects() {
        if (welcomeCanvasRaf) {
          cancelAnimationFrame(welcomeCanvasRaf);
          welcomeCanvasRaf = null;
        }
        if (welcomeSimTimer) {
          clearInterval(welcomeSimTimer);
          welcomeSimTimer = null;
        }
        if (welcomeProofRaf) {
          cancelAnimationFrame(welcomeProofRaf);
          welcomeProofRaf = null;
        }
        if (welcomeProofObserver) {
          welcomeProofObserver.disconnect();
          welcomeProofObserver = null;
        }
        welcomeCanvasDrawStatic = null;
        window.removeEventListener("scroll", onWelcomeScroll);
        window.removeEventListener("pointermove", onWelcomePointerMove);
      }

      watch(viewMode, (v) => {
        if (v === "welcome") {
          mountWelcomeEffects();
        } else {
          teardownWelcomeEffects();
        }
      });

      watch(theme, () => {
        if (viewMode.value === "welcome" && typeof welcomeCanvasDrawStatic === "function") {
          welcomeCanvasDrawStatic();
        }
      });

      // ---------------- Mode B KPI Count-up ----------------
      function animateDocKpiTo(stats) {
        const target = {
          total: Number(stats.total || 0),
          added: Number(stats.added || 0),
          deleted: Number(stats.deleted || 0),
          modified: Number(stats.modified || 0),
          renumbered: Number(stats.renumbered || 0),
          unchanged: Number(stats.unchanged || 0),
          changed:
            Number(stats.added || 0) +
            Number(stats.deleted || 0) +
            Number(stats.modified || 0) +
            Number(stats.renumbered || 0),
        };
        const prefersReduced = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
        if (prefersReduced) {
          Object.assign(docAnimatedKpi, target);
          return;
        }
        if (docKpiRafId) cancelAnimationFrame(docKpiRafId);
        const startVals = { ...docAnimatedKpi };
        const startTime = performance.now();
        const duration = 420;
        function tick(now) {
          const p = Math.min(1, (now - startTime) / duration);
          const eased = 1 - Math.pow(1 - p, 3);
          for (const k of Object.keys(target)) {
            docAnimatedKpi[k] = Math.round(startVals[k] + (target[k] - startVals[k]) * eased);
          }
          if (p < 1) docKpiRafId = requestAnimationFrame(tick);
          else {
            Object.assign(docAnimatedKpi, target);
            docKpiRafId = null;
          }
        }
        docKpiRafId = requestAnimationFrame(tick);
      }

      // ---------------- KPI Count-up Animation ----------------
      function animateKpiTo(stats) {
        const target = {
          total: Number(stats.total || 0),
          added: Number(stats.added || 0),
          deleted: Number(stats.deleted || 0),
          modified: Number(stats.modified || 0),
          unchanged: Number(stats.unchanged || 0),
          changed: Number(stats.added || 0) + Number(stats.deleted || 0) + Number(stats.modified || 0),
        };

        const prefersReduced = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
        if (prefersReduced) {
          Object.assign(animatedKpi, target);
          return;
        }

        if (kpiRafId) cancelAnimationFrame(kpiRafId);
        const startVals = { ...animatedKpi };
        const startTime = performance.now();
        const duration = 420;

        function tick(now) {
          const p = Math.min(1, (now - startTime) / duration);
          // Ease out cubic
          const eased = 1 - Math.pow(1 - p, 3);
          for (const k of Object.keys(target)) {
            animatedKpi[k] = Math.round(startVals[k] + (target[k] - startVals[k]) * eased);
          }
          if (p < 1) {
            kpiRafId = requestAnimationFrame(tick);
          } else {
            Object.assign(animatedKpi, target);
            kpiRafId = null;
          }
        }
        kpiRafId = requestAnimationFrame(tick);
      }

      watch(
        currentSheet,
        (sh) => {
          if (sh && sh.stats) {
            animateKpiTo(sh.stats);
          }
        },
        { immediate: true }
      );

      // ---------------- Sliding Pill Indicator ----------------
      function setSheetTabRef(idx, el) {
        if (el) sheetTabEls.set(idx, el);
        else sheetTabEls.delete(idx);
      }

      function updatePill() {
        nextTick(() => {
          const el = sheetTabEls.get(activeSheetIdx.value);
          if (!el) {
            pillStyle.opacity = 0;
            return;
          }
          pillStyle.transform = `translateX(${el.offsetLeft}px)`;
          pillStyle.width = `${el.offsetWidth}px`;
          pillStyle.opacity = 1;
        });
      }

      watch([activeSheetIdx, resultSheets, viewMode], () => {
        if (viewMode.value === "diff") updatePill();
      });

      function selectSheet(idx) {
        activeSheetIdx.value = idx;
        expandedUid.value = null;
        rowRenderLimit.value = 150;
        updatePill();
      }

      function sheetChangeCount(sh) {
        if (!sh || !sh.stats) return 0;
        return (sh.stats.added || 0) + (sh.stats.deleted || 0) + (sh.stats.modified || 0);
      }

      function setStatusFilter(val) {
        statusFilter.value = val;
        rowRenderLimit.value = 150;
        expandedUid.value = null;
      }

      function toggleShowUnchanged() {
        statusFilter.value = statusFilter.value === "all" ? "changes" : "all";
        rowRenderLimit.value = 150;
      }

      function resetExcelFilters() {
        searchQuery.value = "";
        tagFilter.value = "all";
        statusFilter.value = "changes";
        rowRenderLimit.value = 150;
        expandedUid.value = null;
      }

      // ---------------- File Drop & Inspection ----------------
      function isValidExcel(file) {
        return /\.(xlsx|xlsm)$/i.test(file.name || "");
      }

      function onDragLeave(side, event) {
        if (event.currentTarget && event.relatedTarget && event.currentTarget.contains(event.relatedTarget)) {
          return;
        }
        if (side === "old") dragOverOld.value = false;
        else dragOverNew.value = false;
      }

      function onDropFile(side, event) {
        dragOverOld.value = false;
        dragOverNew.value = false;
        const files = event.dataTransfer && event.dataTransfer.files;
        if (!files || !files.length) return;
        handleFileSelected(side, files[0]);
      }

      function onPickFile(side, event) {
        const files = event.target && event.target.files;
        if (!files || !files.length) return;
        handleFileSelected(side, files[0]);
        event.target.value = "";
      }

      function handleFileSelected(side, file) {
        uploadError.value = "";
        if (!isValidExcel(file)) {
          uploadError.value = `文件“${file.name}”格式不支持，请上传 .xlsx 或 .xlsm 格式的 Excel 文件。`;
          return;
        }
        if (side === "old") oldFile.value = file;
        else newFile.value = file;

        if (oldFile.value && newFile.value) {
          inspectBothFiles();
        }
      }

      function clearFile(side) {
        if (side === "old") oldFile.value = null;
        else newFile.value = null;
        inspectData.value = null;
        sheetConfigs.value = [];
        uploadError.value = "";
      }

      function findSheetMeta(side, name) {
        if (!inspectData.value || !name) return null;
        const list = side === "old" ? inspectData.value.old.sheets : inspectData.value.new.sheets;
        return list.find((s) => s.name === name) || null;
      }

      function buildConfigFromPair(pair) {
        const oMeta = findSheetMeta("old", pair.old_sheet);
        const nMeta = findSheetMeta("new", pair.new_sheet);
        const headers = computeUnifiedHeaders(oMeta ? oMeta.headers : [], nMeta ? nMeta.headers : []);
        const recKeys = (nMeta && nMeta.recommended_keys && nMeta.recommended_keys.length)
          ? nMeta.recommended_keys
          : (oMeta ? oMeta.recommended_keys : []);
        const validKeys = recKeys.filter((k) => headers.includes(k)).slice(0, 2);
        const catCol = (nMeta && nMeta.recommended_category_col && headers.includes(nMeta.recommended_category_col))
          ? nMeta.recommended_category_col
          : (oMeta && oMeta.recommended_category_col && headers.includes(oMeta.recommended_category_col)
              ? oMeta.recommended_category_col
              : null);

        return {
          old_sheet: pair.old_sheet,
          new_sheet: pair.new_sheet,
          enabled: pair.enabled,
          match_reason: pair.match_reason || "",
          old_header_row: oMeta ? oMeta.detected_header_row : 1,
          new_header_row: nMeta ? nMeta.detected_header_row : 1,
          available_headers: headers,
          recommended_keys: validKeys,
          key_columns: validKeys.length ? [...validKeys] : (headers.length ? [headers[0]] : []),
          category_col: catCol,
        };
      }

      function computeUnifiedHeaders(oldHeaders, newHeaders) {
        const result = [...(newHeaders || [])];
        const lowerSet = new Set(result.map((h) => h.toLowerCase()));
        for (const oh of oldHeaders || []) {
          if (!lowerSet.has(oh.toLowerCase())) {
            result.push(oh);
            lowerSet.add(oh.toLowerCase());
          }
        }
        return result;
      }

      async function inspectBothFiles() {
        if (!oldFile.value || !newFile.value) return;
        inspectLoading.value = true;
        uploadError.value = "";
        try {
          const fd = new FormData();
          fd.append("old_file", oldFile.value);
          fd.append("new_file", newFile.value);
          const url = `/api/inspect?ignore_hidden=${options.ignore_hidden ? "true" : "false"}`;
          const resp = await fetch(url, { method: "POST", body: fd });
          const data = await resp.json();
          if (!resp.ok) {
            throw new Error(formatApiError(data, "文件解析失败"));
          }
          inspectData.value = data;
          sheetConfigs.value = (data.sheet_matches || []).map(buildConfigFromPair);
        } catch (err) {
          uploadError.value = err.message || "Excel 解析失败，请检查文件是否损坏或加密。";
          inspectData.value = null;
          sheetConfigs.value = [];
        } finally {
          inspectLoading.value = false;
        }
      }

      function toggleIgnoreHidden() {
        options.ignore_hidden = !options.ignore_hidden;
        if (oldFile.value && newFile.value && inspectData.value) {
          inspectBothFiles();
        }
      }

      function onSheetMappingChange(cfg) {
        const oMeta = findSheetMeta("old", cfg.old_sheet);
        const nMeta = findSheetMeta("new", cfg.new_sheet);
        cfg.old_header_row = oMeta ? oMeta.detected_header_row : 1;
        cfg.new_header_row = nMeta ? nMeta.detected_header_row : 1;
        cfg.available_headers = computeUnifiedHeaders(oMeta ? oMeta.headers : [], nMeta ? nMeta.headers : []);
        const rec = (nMeta && nMeta.recommended_keys) || (oMeta && oMeta.recommended_keys) || [];
        cfg.recommended_keys = rec.filter((k) => cfg.available_headers.includes(k)).slice(0, 2);
        cfg.key_columns = cfg.recommended_keys.length
          ? [...cfg.recommended_keys]
          : (cfg.available_headers.length ? [cfg.available_headers[0]] : []);
        cfg.category_col = (nMeta && nMeta.recommended_category_col) || (oMeta && oMeta.recommended_category_col) || null;
        if (cfg.old_sheet || cfg.new_sheet) cfg.enabled = true;
      }

      async function onHeaderRowChanged(cfg, side) {
        if (!inspectData.value) return;
        const sheetName = side === "old" ? cfg.old_sheet : cfg.new_sheet;
        const headerRow = side === "old" ? cfg.old_header_row : cfg.new_header_row;
        if (!sheetName || !headerRow || headerRow < 1) return;

        try {
          const resp = await fetch("/api/preview-header", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              session_id: inspectData.value.session_id,
              side,
              sheet_name: sheetName,
              header_row: headerRow,
              ignore_hidden: options.ignore_hidden,
            }),
          });
          const data = await resp.json();
          if (!resp.ok) throw new Error(data.detail || "表头解析失败");

          // Update cached sheet meta headers
          const targetMeta = findSheetMeta(side, sheetName);
          if (targetMeta) {
            targetMeta.headers = data.headers;
            targetMeta.recommended_keys = data.recommended_keys;
            targetMeta.recommended_category_col = data.recommended_category_col;
          }

          const oMeta = findSheetMeta("old", cfg.old_sheet);
          const nMeta = findSheetMeta("new", cfg.new_sheet);
          cfg.available_headers = computeUnifiedHeaders(oMeta ? oMeta.headers : [], nMeta ? nMeta.headers : []);
          const availByLow = new Map(cfg.available_headers.map((h) => [h.toLowerCase(), h]));
          const keptKeys = cfg.key_columns
            .map((k) => availByLow.get(String(k).toLowerCase()))
            .filter(Boolean);
          cfg.recommended_keys = (data.recommended_keys || [])
            .map((k) => availByLow.get(String(k).toLowerCase()))
            .filter(Boolean);
          cfg.key_columns = keptKeys.length
            ? keptKeys
            : (cfg.recommended_keys.length ? [...cfg.recommended_keys] : (cfg.available_headers.length ? [cfg.available_headers[0]] : []));
        } catch (err) {
          showToast(err.message || "表头行重新解析失败", "error");
        }
      }

      function addManualSheetRow() {
        if (!inspectData.value) return;
        const firstOld = inspectData.value.old.sheets[0] ? inspectData.value.old.sheets[0].name : null;
        const firstNew = inspectData.value.new.sheets[0] ? inspectData.value.new.sheets[0].name : null;
        const cfg = buildConfigFromPair({
          old_sheet: firstOld,
          new_sheet: firstNew,
          enabled: true,
          match_reason: "手动添加映射",
        });
        sheetConfigs.value.push(cfg);
      }

      function toggleKeyColumn(cfg, col) {
        const idx = cfg.key_columns.indexOf(col);
        if (idx >= 0) {
          if (cfg.key_columns.length === 1) {
            showToast("至少需要保留 1 列作为对齐主键", "error");
            return;
          }
          cfg.key_columns.splice(idx, 1);
        } else {
          if (cfg.key_columns.length >= 2) {
            cfg.key_columns.shift();
          }
          cfg.key_columns.push(col);
        }
      }

      // ---------------- Run Comparison with Staged Progress Rail ----------------
      async function runComparison() {
        if (!inspectData.value || enabledSheetCount.value === 0) return;
        comparing.value = true;
        compareStepIndex.value = 0;
        uploadError.value = "";

        const stepTimer = setInterval(() => {
          if (compareStepIndex.value < compareSteps.length - 1) {
            compareStepIndex.value += 1;
          }
        }, 280);

        try {
          const payload = {
            session_id: inspectData.value.session_id,
            sheet_configs: sheetConfigs.value
              .filter((c) => c.enabled && (c.old_sheet || c.new_sheet))
              .map((c) => ({
                old_sheet: c.old_sheet,
                new_sheet: c.new_sheet,
                old_header_row: toPositiveIntOrNull(c.old_header_row),
                new_header_row: toPositiveIntOrNull(c.new_header_row),
                key_columns: c.key_columns,
                category_col: c.category_col,
                enabled: true,
              })),
            ignore_whitespace: options.ignore_whitespace,
            ignore_newlines: options.ignore_newlines,
            ignore_hidden: options.ignore_hidden,
          };

          const [resp] = await Promise.all([
            fetch("/api/compare", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify(payload),
            }),
            new Promise((r) => setTimeout(r, 720)), // Ensure user sees crisp pipeline feedback
          ]);

          const data = await resp.json();
          if (!resp.ok) throw new Error(formatApiError(data, "比对失败"));

          compareStepIndex.value = compareSteps.length - 1;
          await new Promise((r) => setTimeout(r, 160));

          enterComparison(data);
          await loadHistoryList();
          showToast(`比对完成：共发现 ${data.summary.changed_total || 0} 处变更`);
        } catch (err) {
          uploadError.value = err.message || "执行比对时发生错误";
        } finally {
          clearInterval(stepTimer);
          comparing.value = false;
        }
      }

      function abortActiveAiStream() {
        if (aiAbortController) {
          aiAbortController.abort();
          aiAbortController = null;
        }
        aiStreamingUid.value = null;
        aiStreamBuffer.value = "";
      }

      function enterComparison(comp) {
        abortActiveAiStream();
        activeComparison.value = comp;
        const targetMode = comp && comp.mode === "doc" ? "doc" : "excel";
        appMode.value = targetMode;
        Object.keys(aiErrorByUid).forEach((k) => delete aiErrorByUid[k]);

        if (targetMode === "doc") {
          docStatusFilter.value = "changes";
          docTagFilter.value = "all";
          docSearchQuery.value = "";
          Object.keys(docAuxOpen).forEach((k) => delete docAuxOpen[k]);
          const cls = (comp && comp.result && comp.result.clauses) || [];
          const firstChanged = cls.find((c) => c.status !== "unchanged") || cls[0] || null;
          docActiveClauseUid.value = firstChanged ? firstChanged.row_uid : null;
          docRowRenderLimit.value = 120;
          viewMode.value = "diff";
          animateDocKpiTo(comp.summary || {});
        } else {
          activeSheetIdx.value = 0;
          statusFilter.value = "changes";
          tagFilter.value = "all";
          searchQuery.value = "";
          expandedUid.value = null;
          rowRenderLimit.value = 150;
          viewMode.value = "diff";
          updatePill();
        }
        updateModePill();
      }

      function startNewComparison() {
        abortActiveAiStream();
        toastMessage.value = "";
        activeComparison.value = null;
        viewMode.value = "upload";
        expandedUid.value = null;
        oldFile.value = null;
        newFile.value = null;
        inspectData.value = null;
        sheetConfigs.value = [];
        uploadError.value = "";
        docOldFile.value = null;
        docNewFile.value = null;
        docInspectData.value = null;
        docUploadError.value = "";
        docInspectSeq += 1;
      }

      // ---------------- Mode B: Standard Document Upload, Compare & Outline Navigation ----------------
      function isValidStandardDoc(file) {
        return /\.(pdf|docx)$/i.test(file.name || "");
      }

      function onDocDragLeave(side, event) {
        if (event.currentTarget && event.relatedTarget && event.currentTarget.contains(event.relatedTarget)) {
          return;
        }
        if (side === "old") docDragOverOld.value = false;
        else docDragOverNew.value = false;
      }

      function onDocDropFile(side, event) {
        docDragOverOld.value = false;
        docDragOverNew.value = false;
        const files = event.dataTransfer && event.dataTransfer.files;
        if (!files || !files.length) return;
        handleDocFileSelected(side, files[0]);
      }

      function onDocPickFile(side, event) {
        const files = event.target && event.target.files;
        if (!files || !files.length) return;
        handleDocFileSelected(side, files[0]);
        event.target.value = "";
      }

      function handleDocFileSelected(side, file) {
        docUploadError.value = "";
        if (!isValidStandardDoc(file)) {
          docUploadError.value = `文件“${file.name}”格式不支持，请上传 .pdf 或 .docx 格式的标准文档。`;
          return;
        }
        if (side === "old") docOldFile.value = file;
        else docNewFile.value = file;

        if (docOldFile.value && docNewFile.value) {
          inspectBothStandardDocs();
        }
      }

      function clearDocFile(side) {
        docInspectSeq += 1;
        docInspectLoading.value = false;
        if (side === "old") docOldFile.value = null;
        else docNewFile.value = null;
        docInspectData.value = null;
        docUploadError.value = "";
      }

      async function inspectBothStandardDocs() {
        if (!docOldFile.value || !docNewFile.value) return;
        const seq = ++docInspectSeq;
        docInspectLoading.value = true;
        docUploadError.value = "";
        try {
          const fd = new FormData();
          fd.append("old_file", docOldFile.value);
          fd.append("new_file", docNewFile.value);
          const qs = new URLSearchParams({
            crop_header_footer: docOptions.crop_header_footer ? "true" : "false",
            header_ratio: String(docOptions.header_ratio),
            footer_ratio: String(docOptions.footer_ratio),
            skip_toc: docOptions.skip_toc ? "true" : "false",
            frequency_filter: docOptions.frequency_filter ? "true" : "false",
          });
          const resp = await fetch(`/api/doc/inspect?${qs.toString()}`, { method: "POST", body: fd });
          const data = await resp.json();
          if (seq !== docInspectSeq) return;
          if (!resp.ok) throw new Error(formatApiError(data, "标准文档解析失败"));
          docInspectData.value = data;
        } catch (err) {
          if (seq !== docInspectSeq) return;
          docUploadError.value = err.message || "标准文档解析失败，请检查文件是否损坏或加密。";
          docInspectData.value = null;
        } finally {
          if (seq === docInspectSeq) {
            docInspectLoading.value = false;
          }
        }
      }

      function toggleDocInspectOption(key) {
        docOptions[key] = !docOptions[key];
        if (docOldFile.value && docNewFile.value && docInspectData.value) {
          inspectBothStandardDocs();
        }
      }

      async function runDocComparison() {
        if (!docInspectData.value) return;
        docComparing.value = true;
        docCompareStepIndex.value = 0;
        docUploadError.value = "";

        const stepTimer = setInterval(() => {
          if (docCompareStepIndex.value < docCompareSteps.length - 1) {
            docCompareStepIndex.value += 1;
          }
        }, 260);

        try {
          const payload = {
            session_id: docInspectData.value.session_id,
            crop_header_footer: docOptions.crop_header_footer,
            header_ratio: docOptions.header_ratio,
            footer_ratio: docOptions.footer_ratio,
            skip_toc: docOptions.skip_toc,
            ignore_whitespace: docOptions.ignore_whitespace,
            ignore_newlines: docOptions.ignore_newlines,
            ignore_standard_years: docOptions.ignore_standard_years,
            ignore_layout_noise: docOptions.ignore_layout_noise,
            frequency_filter: docOptions.frequency_filter,
          };
          const [resp] = await Promise.all([
            fetch("/api/doc/compare", {
              method: "POST",
              headers: { "Content-Type": "application/json" },
              body: JSON.stringify(payload),
            }),
            new Promise((r) => setTimeout(r, 680)),
          ]);
          const data = await resp.json();
          if (!resp.ok) throw new Error(formatApiError(data, "标准条款比对失败"));

          docCompareStepIndex.value = docCompareSteps.length - 1;
          await new Promise((r) => setTimeout(r, 140));

          enterComparison(data);
          await loadHistoryList();
          showToast(`条款比对完成：共发现 ${data.summary.changed_total || 0} 处变更`);
        } catch (err) {
          docUploadError.value = err.message || "执行标准文档比对失败";
        } finally {
          clearInterval(stepTimer);
          docComparing.value = false;
        }
      }

      function setDocStatusFilter(val) {
        docStatusFilter.value = val;
        docRowRenderLimit.value = 120;
      }

      function toggleDocShowUnchanged() {
        docStatusFilter.value = docStatusFilter.value === "all" ? "changes" : "all";
        docRowRenderLimit.value = 120;
      }

      function resetDocFilters() {
        docSearchQuery.value = "";
        docTagFilter.value = "all";
        docStatusFilter.value = "changes";
        docRowRenderLimit.value = 120;
      }

      function docStatusText(cl) {
        if (cl.status === "added") return "新增";
        if (cl.status === "deleted") return "删除";
        if (cl.status === "modified") return "修改";
        if (cl.status === "renumbered") return cl.content_changed ? "改号并微调" : "改号/顺延";
        return "无变化";
      }

      function docStatusColor(st) {
        const map = {
          added: "var(--diff-add-text)",
          deleted: "var(--diff-del-text)",
          modified: "var(--diff-mod-text)",
          renumbered: "var(--diff-ren-text)",
          unchanged: "var(--diff-unch-text)",
        };
        return map[st] || "var(--text-muted)";
      }

      function scrollToClause(cl) {
        docActiveClauseUid.value = cl.row_uid;
        // Ensure target clause is visible in current filter & render window
        if (cl.status === "unchanged" && docStatusFilter.value !== "all" && docStatusFilter.value !== "unchanged") {
          docStatusFilter.value = "all";
        } else if (
          docStatusFilter.value !== "all" &&
          docStatusFilter.value !== "changes" &&
          docStatusFilter.value !== cl.status
        ) {
          docStatusFilter.value = cl.status === "unchanged" ? "all" : "changes";
        }
        if (docTagFilter.value !== "all") {
          const rev = getReview(cl.row_uid);
          const tagMatches =
            (docTagFilter.value === "starred" && rev.tag === "starred") ||
            (docTagFilter.value === "reviewed" && rev.tag === "reviewed") ||
            (docTagFilter.value === "unreviewed" && !rev.tag);
          if (!tagMatches) docTagFilter.value = "all";
        }
        if (docSearchQuery.value.trim()) {
          const inList = filteredDocClauses.value.some((x) => x.row_uid === cl.row_uid);
          if (!inList) docSearchQuery.value = "";
        }
        nextTick(() => {
          const idx = filteredDocClauses.value.findIndex((x) => x.row_uid === cl.row_uid);
          if (idx >= docRowRenderLimit.value) {
            docRowRenderLimit.value = idx + 30;
          }
          nextTick(() => {
            const el = document.getElementById("clause-" + cl.row_uid);
            if (el) {
              const prefersReduced = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
              el.scrollIntoView({ behavior: prefersReduced ? "auto" : "smooth", block: "center" });
              docFlashUid.value = cl.row_uid;
              if (docFlashTimer) clearTimeout(docFlashTimer);
              docFlashTimer = setTimeout(() => {
                if (docFlashUid.value === cl.row_uid) docFlashUid.value = null;
              }, 1400);
            }
          });
        });
      }

      function openDocReconfigModal() {
        if (!activeComparison.value) return;
        const opts = activeComparison.value.options || {};
        docReconfigForm.crop_header_footer = opts.crop_header_footer !== false;
        docReconfigForm.header_pct = Math.round(Number(opts.header_ratio ?? 0.08) * 100);
        docReconfigForm.footer_pct = Math.round(Number(opts.footer_ratio ?? 0.08) * 100);
        docReconfigForm.skip_toc = opts.skip_toc !== false;
        docReconfigForm.ignore_whitespace = opts.ignore_whitespace !== false;
        docReconfigForm.ignore_newlines = opts.ignore_newlines !== false;
        docReconfigForm.ignore_standard_years = opts.ignore_standard_years !== false;
        docReconfigForm.ignore_layout_noise = opts.ignore_layout_noise !== false;
        docReconfigForm.frequency_filter = opts.frequency_filter !== false;
        showDocReconfigModal.value = true;
        captureFocusAndMoveTo(docReconfigModalPanel);
      }

      function closeDocReconfigModal() {
        showDocReconfigModal.value = false;
        restoreModalFocus();
      }

      async function submitDocRecompare() {
        if (!activeComparison.value) return;
        docRecomparing.value = true;
        try {
          const hPct = Math.max(0, Math.min(20, Number(docReconfigForm.header_pct) || 0));
          const fPct = Math.max(0, Math.min(20, Number(docReconfigForm.footer_pct) || 0));
          const resp = await fetch(`/api/comparisons/${encodeURIComponent(activeComparison.value.id)}/recompare`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              crop_header_footer: docReconfigForm.crop_header_footer,
              header_ratio: hPct / 100,
              footer_ratio: fPct / 100,
              skip_toc: docReconfigForm.skip_toc,
              ignore_whitespace: docReconfigForm.ignore_whitespace,
              ignore_newlines: docReconfigForm.ignore_newlines,
              ignore_standard_years: docReconfigForm.ignore_standard_years,
              ignore_layout_noise: docReconfigForm.ignore_layout_noise,
              frequency_filter: docReconfigForm.frequency_filter,
            }),
          });
          const data = await resp.json();
          if (!resp.ok) throw new Error(formatApiError(data, "重新比对失败"));
          closeDocReconfigModal();
          enterComparison(data);
          await loadHistoryList();
          showToast("已按新清洗规则完成条款重新比对");
        } catch (err) {
          showToast(err.message || "重新比对失败", "error");
        } finally {
          docRecomparing.value = false;
        }
      }

      // ---------------- History CRUD ----------------
      async function loadHistoryList() {
        try {
          const resp = await fetch("/api/comparisons");
          if (resp.ok) {
            const data = await resp.json();
            historyList.value = data.items || [];
          }
        } catch (_) {}
      }

      async function loadHistoryItem(id) {
        try {
          const resp = await fetch(`/api/comparisons/${encodeURIComponent(id)}`);
          const data = await resp.json();
          if (!resp.ok) throw new Error(data.detail || "加载历史记录失败");
          enterComparison(data);
        } catch (err) {
          showToast(err.message || "加载历史记录失败", "error");
        }
      }

      function requestDeleteHistory(item) {
        if (!item) return;
        deleteConfirmTarget.value = item;
        captureFocusAndMoveTo(deleteCancelBtn);
      }

      function cancelDeleteHistory() {
        if (deletingHistory.value) return;
        deleteConfirmTarget.value = null;
        restoreModalFocus();
      }

      async function confirmDeleteHistory() {
        const target = deleteConfirmTarget.value;
        if (!target || deletingHistory.value) return;
        deletingHistory.value = true;
        try {
          await deleteHistoryItem(target.id);
          deleteConfirmTarget.value = null;
          restoreModalFocus();
        } finally {
          deletingHistory.value = false;
        }
      }

      async function deleteHistoryItem(id) {
        try {
          const resp = await fetch(`/api/comparisons/${encodeURIComponent(id)}`, { method: "DELETE" });
          if (!resp.ok) throw new Error("删除失败");
          if (activeComparison.value && activeComparison.value.id === id) {
            activeComparison.value = null;
            startNewComparison();
          }
          await loadHistoryList();
          showToast("已删除历史记录");
        } catch (err) {
          showToast(err.message || "删除失败", "error");
        }
      }

      function exportComparison(id) {
        const url = `/api/comparisons/${encodeURIComponent(id)}/export`;
        const a = document.createElement("a");
        a.href = url;
        a.download = "";
        document.body.appendChild(a);
        a.click();
        a.remove();
        const item = historyList.value.find((h) => h.id === id);
        const isDoc = (item && item.mode === "doc") || (activeComparison.value && activeComparison.value.id === id && activeComparison.value.mode === "doc");
        showToast(isDoc ? "正在下载《标准换版差异确认表》" : "正在下载高亮 Excel 差异报告");
      }

      // ---------------- Row Expand, Tag & Auto-Saved Note ----------------
      function toggleExpandRow(uid) {
        expandedUid.value = expandedUid.value === uid ? null : uid;
      }

      async function persistReview(cid, rowUid, patch) {
        if (!cid) return false;
        if (activeComparison.value && activeComparison.value.id === cid) {
          if (!activeComparison.value.reviews) activeComparison.value.reviews = {};
          const prev = activeComparison.value.reviews[rowUid] || { row_uid: rowUid, tag: "", note: "", ai_summary: "" };
          activeComparison.value.reviews[rowUid] = { ...prev, ...patch };
        }

        try {
          const resp = await fetch(`/api/comparisons/${encodeURIComponent(cid)}/reviews/${encodeURIComponent(rowUid)}`, {
            method: "PUT",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify(patch),
          });
          if (!resp.ok) {
            const errData = await resp.json().catch(() => ({}));
            throw new Error(formatApiError(errData, "审阅标记保存失败"));
          }
          const saved = await resp.json();
          if (activeComparison.value && activeComparison.value.id === cid) {
            activeComparison.value.reviews[rowUid] = saved;
          }
          return true;
        } catch (err) {
          showToast(err.message || "审阅标记保存失败，请检查本地服务连接", "error");
          return false;
        }
      }

      function toggleRowTag(rowUid, targetTag) {
        if (!activeComparison.value) return;
        const cid = activeComparison.value.id;
        const currentTag = getReview(rowUid).tag;
        const nextTag = currentTag === targetTag ? "" : targetTag;
        persistReview(cid, rowUid, { tag: nextTag });
      }

      function onNoteInput(rowUid, val) {
        if (!activeComparison.value) return;
        const targetCid = activeComparison.value.id;
        if (!activeComparison.value.reviews) activeComparison.value.reviews = {};
        const prev = activeComparison.value.reviews[rowUid] || { row_uid: rowUid, tag: "", note: "", ai_summary: "" };
        activeComparison.value.reviews[rowUid] = { ...prev, note: val };

        const timerKey = `${targetCid}::${rowUid}`;
        noteSavingUid.value = rowUid;
        noteSavedUid.value = null;
        if (noteTimers.has(timerKey)) clearTimeout(noteTimers.get(timerKey));
        noteTimers.set(
          timerKey,
          setTimeout(async () => {
            noteTimers.delete(timerKey);
            const ok = await persistReview(targetCid, rowUid, { note: val });
            if (activeComparison.value && activeComparison.value.id === targetCid) {
              noteSavingUid.value = null;
              if (ok) {
                noteSavedUid.value = rowUid;
                setTimeout(() => {
                  if (noteSavedUid.value === rowUid) noteSavedUid.value = null;
                }, 1800);
              }
            }
          }, 420)
        );
      }

      // ---------------- Recompare Modal ----------------
      function openReconfigModal() {
        if (!activeComparison.value) return;
        const opts = activeComparison.value.options || {};
        const sheets = resultSheets.value || [];
        reconfigForm.ignore_whitespace = opts.ignore_whitespace !== false;
        reconfigForm.ignore_newlines = opts.ignore_newlines !== false;
        reconfigForm.ignore_hidden = opts.ignore_hidden !== false;
        reconfigForm.sheet_configs = sheets.map((sh) => ({
          label: sh.label,
          old_sheet: sh.old_sheet,
          new_sheet: sh.new_sheet,
          old_header_row: sh.old_header_row || 1,
          new_header_row: sh.new_header_row || 1,
          key_columns: [...(sh.key_columns || [])],
          category_col: sh.category_col || null,
          all_columns: [...(sh.all_columns || [])],
          enabled: true,
        }));
        showReconfigModal.value = true;
        captureFocusAndMoveTo(reconfigModalPanel);
      }

      function closeReconfigModal() {
        showReconfigModal.value = false;
        restoreModalFocus();
      }

      async function submitRecompare() {
        if (!activeComparison.value) return;
        recomparing.value = true;
        try {
          const resp = await fetch(`/api/comparisons/${encodeURIComponent(activeComparison.value.id)}/recompare`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              sheet_configs: reconfigForm.sheet_configs.map((s) => ({
                old_sheet: s.old_sheet,
                new_sheet: s.new_sheet,
                old_header_row: toPositiveIntOrNull(s.old_header_row),
                new_header_row: toPositiveIntOrNull(s.new_header_row),
                key_columns: s.key_columns,
                category_col: s.category_col,
                enabled: true,
              })),
              ignore_whitespace: reconfigForm.ignore_whitespace,
              ignore_newlines: reconfigForm.ignore_newlines,
              ignore_hidden: reconfigForm.ignore_hidden,
            }),
          });
          const data = await resp.json();
          if (!resp.ok) throw new Error(formatApiError(data, "重新比对失败"));
          closeReconfigModal();
          enterComparison(data);
          await loadHistoryList();
          showToast("已按新规则完成重新比对");
        } catch (err) {
          showToast(err.message || "重新比对失败", "error");
        } finally {
          recomparing.value = false;
        }
      }

      // ---------------- Optional AI Settings & SSE Streaming ----------------
      async function loadApiSettings() {
        try {
          const resp = await fetch("/api/settings/api");
          if (resp.ok) {
            const data = await resp.json();
            Object.assign(apiSettings, data);
          }
        } catch (_) {}
      }

      function openApiModal() {
        apiModalError.value = "";
        apiForm.base_url = apiSettings.base_url || "";
        apiForm.api_key = apiSettings.api_key || "";
        apiForm.model = apiSettings.model || "";
        apiForm.models = [...(apiSettings.models || [])];
        showApiModal.value = true;
        captureFocusAndMoveTo(apiModalPanel);
      }

      function closeApiModal() {
        showApiModal.value = false;
        restoreModalFocus();
      }

      async function fetchApiModels() {
        apiModalError.value = "";
        if (!apiForm.base_url.trim()) {
          apiModalError.value = "请先填写 Base URL，例如 https://api.openai.com/v1";
          return;
        }
        fetchingModels.value = true;
        try {
          const resp = await fetch("/api/settings/api/models", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ base_url: apiForm.base_url, api_key: apiForm.api_key }),
          });
          const data = await resp.json();
          if (!resp.ok) throw new Error(data.detail || "拉取模型失败");
          apiForm.models = data.models || [];
          if (!apiForm.model && apiForm.models.length) {
            apiForm.model = apiForm.models[0];
          }
          showToast(`已拉取 ${apiForm.models.length} 个可用模型`);
        } catch (err) {
          apiModalError.value = err.message || "拉取模型列表失败";
        } finally {
          fetchingModels.value = false;
        }
      }

      async function saveApiSettings() {
        savingApi.value = true;
        apiModalError.value = "";
        try {
          const resp = await fetch("/api/settings/api", {
            method: "PUT",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              base_url: apiForm.base_url,
              api_key: apiForm.api_key,
              model: apiForm.model,
              models: apiForm.models,
            }),
          });
          const data = await resp.json();
          if (!resp.ok) throw new Error(data.detail || "保存失败");
          Object.assign(apiSettings, data);
          closeApiModal();
          showToast("API 配置已保存");
        } catch (err) {
          apiModalError.value = err.message || "保存失败";
        } finally {
          savingApi.value = false;
        }
      }

      async function runAiInterpret(row) {
        if (!activeComparison.value) return;
        abortActiveAiStream();

        const targetCid = activeComparison.value.id;
        const uid = row.row_uid;
        delete aiErrorByUid[uid];
        aiStreamingUid.value = uid;
        aiStreamBuffer.value = "";
        const controller = new AbortController();
        aiAbortController = controller;

        function handleSseFrame(frame) {
          const line = frame.trim();
          if (!line.startsWith("data:")) return;
          try {
            const evt = JSON.parse(line.slice(5).trim());
            if (!activeComparison.value || activeComparison.value.id !== targetCid) return;
            if (evt.type === "chunk" && evt.text) {
              aiStreamBuffer.value += evt.text;
            } else if (evt.type === "done") {
              if (!activeComparison.value.reviews) activeComparison.value.reviews = {};
              const prev = activeComparison.value.reviews[uid] || { row_uid: uid, tag: "", note: "", ai_summary: "" };
              activeComparison.value.reviews[uid] = { ...prev, ai_summary: evt.text || aiStreamBuffer.value };
            } else if (evt.type === "error") {
              throw new Error(evt.message || "AI 解读失败");
            }
          } catch (parseErr) {
            if (parseErr instanceof SyntaxError) return;
            throw parseErr;
          }
        }

        try {
          const resp = await fetch(
            `/api/comparisons/${encodeURIComponent(targetCid)}/rows/${encodeURIComponent(uid)}/ai-interpret`,
            { method: "POST", signal: controller.signal }
          );

          if (!resp.ok) {
            const errData = await resp.json().catch(() => ({}));
            throw new Error(formatApiError(errData, "AI 解读请求失败"));
          }

          const reader = resp.body.getReader();
          const decoder = new TextDecoder("utf-8");
          let buffer = "";

          while (true) {
            const { value, done } = await reader.read();
            if (value) {
              buffer += decoder.decode(value, { stream: !done });
              const frames = buffer.split(/\r?\n\r?\n/);
              buffer = frames.pop() || "";
              for (const frame of frames) handleSseFrame(frame);
            }
            if (done) {
              if (buffer.trim()) handleSseFrame(buffer);
              break;
            }
          }
        } catch (err) {
          if (err && err.name === "AbortError") return;
          if (activeComparison.value && activeComparison.value.id === targetCid) {
            aiErrorByUid[uid] = err.message || "AI 解读调用失败";
          }
        } finally {
          if (aiAbortController === controller) {
            aiAbortController = null;
            aiStreamingUid.value = null;
          }
        }
      }

      // ---------------- Keyboard Shortcuts & Resize ----------------
      function onKeyDown(e) {
        const tag = (e.target && e.target.tagName) || "";
        const inField = tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT";
        if ((e.ctrlKey || e.metaKey) && String(e.key).toLowerCase() === "k") {
          e.preventDefault();
          openLibrarySearch();
          return;
        }
        if (e.key === "Escape") {
          if (librarySearchOpen.value) {
            librarySearchOpen.value = false;
            return;
          }
          if (deleteConfirmTarget.value) cancelDeleteHistory();
          else if (showApiModal.value) closeApiModal();
          else if (showReconfigModal.value) closeReconfigModal();
          else if (showDocReconfigModal.value) closeDocReconfigModal();
          else if (expandedUid.value) expandedUid.value = null;
        } else if (e.key === "/" && !inField && !hasOpenModal.value && viewMode.value === "diff") {
          const targetInput = appMode.value === "doc" ? docSearchInput.value : searchInput.value;
          if (targetInput) {
            e.preventDefault();
            targetInput.focus();
          }
        }
      }

      function onWindowResize() {
        updatePill();
        updateModePill();
        if (viewMode.value === "welcome" && typeof welcomeCanvasDrawStatic === "function") {
          welcomeCanvasDrawStatic();
        }
      }

      onMounted(() => {
        loadHistoryList();
        loadApiSettings();
        updateModePill();
        if (viewMode.value === "welcome") {
          mountWelcomeEffects();
        }
        window.addEventListener("resize", onWindowResize);
        window.addEventListener("keydown", onKeyDown);
        refreshUpdateStatus();
        setTimeout(refreshUpdateStatus, 2500);
      });

      onBeforeUnmount(() => {
        teardownWelcomeEffects();
        window.removeEventListener("resize", onWindowResize);
        window.removeEventListener("keydown", onKeyDown);
        if (kpiRafId) cancelAnimationFrame(kpiRafId);
        if (docKpiRafId) cancelAnimationFrame(docKpiRafId);
        if (docFlashTimer) clearTimeout(docFlashTimer);
        abortActiveAiStream();
        noteTimers.forEach((t) => clearTimeout(t));
        noteTimers.clear();
      });

      const libraryDocs = ref([]);
      const librarySelected = ref(null);
      const libraryClauses = ref([]);
      const libraryQuestion = ref("");
      const libraryChat = ref([]);
      const libraryAsking = ref(false);
      const librarySearchOpen = ref(false);
      const libraryQuery = ref("");
      const libraryHits = ref([]);
      const libraryLatestOnly = ref(true);
      const libraryMeta = ref(null);
      const libraryFileInput = ref(null);
      const librarySearchInput = ref(null);
      const libraryCitations = ref([]);
      const libraryAggregate = ref(true);
      const libraryMissing = ref([]);
      const libraryCard = ref(null);
      const libraryCompareIds = ref([]);
      const libraryCompareQuery = ref("");
      const libraryMatrix = ref(null);
      const libraryChain = ref([]);
      const libraryRevisionId = ref("");
      const clauseNote = ref(null);
      const libraryLabNotes = ref([]);
      const librarySnapshotInput = ref(null);
      const showConverter = ref(false);
      const converterKind = ref("force");
      const converterLeft = ref("1");
      const converterRight = ref("");

      const converterPairs = {
        force: { left: "N", right: "lbf", factor: 4.4482216 },
        torque: { left: "N·m", right: "ft-lb", factor: 1.3558179 },
        length: { left: "mm", right: "in", factor: 25.4 },
        speed: { left: "km/h", right: "mph", factor: 1.609344 },
        mass: { left: "kg", right: "lb", factor: 0.45359237 },
      };
      const converterExtra = computed(() => {
        const value = Number(converterLeft.value);
        if (!Number.isFinite(value)) return "";
        if (converterKind.value === "force") return `${value} N = ${(value / 9.80665).toFixed(6)} kgf`;
        if (converterKind.value === "torque") return `${value} N·m = ${(value / 0.1129848).toFixed(6)} in-lb`;
        if (converterKind.value === "speed") return `${value} km/h = ${(value / 3.6).toFixed(6)} m/s`;
        return "";
      });
      const converterLeftLabel = computed(() => (converterPairs[converterKind.value] || converterPairs.force).left);
      const converterRightLabel = computed(() => (converterPairs[converterKind.value] || converterPairs.force).right);

      function convertUnits(side) {
        const pair = converterPairs[converterKind.value] || converterPairs.force;
        const source = side === "right" ? converterRight.value : converterLeft.value;
        const value = Number(source);
        if (!Number.isFinite(value)) return;
        if (side === "right") converterLeft.value = String(value * pair.factor);
        else converterRight.value = String(value / pair.factor);
      }

      async function copyConverter() {
        const text = `${converterLeft.value} ${converterLeftLabel.value} = ${converterRight.value} ${converterRightLabel.value}`;
        await navigator.clipboard.writeText(text);
        showToast("已复制换算结果");
      }

      function openClauseNote(clause) {
        const note = clause.lab_note || {};
        clauseNote.value = {
          clause_id: clause.id,
          clause_no: clause.clause_no,
          equipment_code: note.equipment_code || "",
          fixture_tip: note.fixture_tip || "",
          fail_points: note.fail_points || "",
          audit_note: note.audit_note || "",
        };
      }

      async function saveClauseNote() {
        if (!librarySelected.value || !clauseNote.value) return;
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(librarySelected.value.id)}/notes`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(clauseNote.value),
        });
        if (!resp.ok) {
          showToast("批注保存失败", "error");
          return;
        }
        clauseNote.value = null;
        await selectLibraryDoc(librarySelected.value);
      }

      async function removeClauseNote() {
        if (!librarySelected.value || !clauseNote.value) return;
        await fetch(`/api/library/documents/${encodeURIComponent(librarySelected.value.id)}/notes/${clauseNote.value.clause_id}`, { method: "DELETE" });
        clauseNote.value = null;
        await selectLibraryDoc(librarySelected.value);
      }

      async function loadLibraryChain(doc) {
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(doc.id)}/chain`);
        const data = await resp.json();
        libraryChain.value = data.items || [];
        libraryRevisionId.value = data.revision_comparison_id || "";
      }

      async function exportLibrarySnapshot(full) {
        const resp = await fetch(`/api/library/snapshot/export?full=${full ? "true" : "false"}`, { method: "POST" });
        if (!resp.ok) {
          showToast("导出快照失败", "error");
          return;
        }
        const blob = await resp.blob();
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = url;
        link.download = full ? "library-full.zip" : "library-light.zip";
        link.click();
        URL.revokeObjectURL(url);
      }

      async function importLibrarySnapshot(event) {
        const file = event.target.files && event.target.files[0];
        event.target.value = "";
        if (!file) return;
        const body = new FormData();
        body.append("file", file);
        const resp = await fetch("/api/library/snapshot/import", { method: "POST", body });
        const data = await resp.json();
        if (!resp.ok) {
          showToast(formatApiError(data, "导入失败"), "error");
          return;
        }
        showToast(`新增 ${data.added} 份，跳过 ${data.skipped} 份，合并 ${data.notes_merged} 条批注`);
        await loadLibrary();
      }

      function toggleCompareDoc(id) {
        const index = libraryCompareIds.value.indexOf(id);
        if (index >= 0) libraryCompareIds.value.splice(index, 1);
        else if (libraryCompareIds.value.length < 4) libraryCompareIds.value.push(id);
        else showToast("最多对比 4 份文档", "error");
      }

      function onCitationToken(block) {
        if (!block) return;
        const doc = libraryDocs.value.find((item) => item.id === block.doc_id) || { id: block.doc_id, file_ext: block.file_ext };
        const side = pdfDrawer.open && pdfDrawer.oldUrl ? "new" : "old";
        openLibraryPage(doc, block.page, side);
      }

      async function runLibraryCompare() {
        if (libraryCompareIds.value.length < 2) {
          showToast("请至少勾选 2 份文档", "error");
          return;
        }
        const resp = await fetch("/api/library/compare", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ doc_ids: libraryCompareIds.value, query: libraryCompareQuery.value || "要求" }),
        });
        const data = await resp.json();
        if (!resp.ok) {
          showToast(formatApiError(data, "对比失败"), "error");
          return;
        }
        libraryMatrix.value = data;
      }

      async function copyMatrix() {
        if (!libraryMatrix.value) return;
        const header = ["维度", ...libraryMatrix.value.columns.map((col) => `${col.standard_code} ${col.version_label}`)];
        const lines = [header.join(" | "), header.map(() => "---").join(" | ")];
        libraryMatrix.value.rows.forEach((row) => {
          lines.push([row.dimension, ...libraryMatrix.value.columns.map((col) => (row.cells[col.doc_id] || "").replace(/\n/g, " "))].join(" | "));
        });
        await navigator.clipboard.writeText(lines.join("\n"));
        showToast("已复制 Markdown 表格");
      }

      async function exportMatrix() {
        if (libraryCompareIds.value.length < 2) return;
        const resp = await fetch("/api/library/compare/export", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ doc_ids: libraryCompareIds.value, query: libraryCompareQuery.value || "要求" }),
        });
        if (!resp.ok) {
          showToast("导出失败", "error");
          return;
        }
        const blob = await resp.blob();
        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = url;
        link.download = "library_compare.xlsx";
        link.click();
        URL.revokeObjectURL(url);
      }

      const libraryFamilies = computed(() => {
        const groups = new Map();
        for (const doc of libraryDocs.value) {
          const name = doc.family_code || doc.standard_code || "未识别标准族";
          if (!groups.has(name)) groups.set(name, { name, open: true, docs: [] });
          groups.get(name).docs.push(doc);
        }
        return Array.from(groups.values());
      });

      async function loadLibrary() {
        const resp = await fetch("/api/library/documents");
        const data = await resp.json();
        libraryDocs.value = data.items || [];
        if (librarySelected.value) {
          const still = libraryDocs.value.find((doc) => doc.id === librarySelected.value.id);
          librarySelected.value = still || null;
          if (!still) libraryClauses.value = [];
        }
      }

      async function selectLibraryDoc(doc) {
        librarySelected.value = doc;
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(doc.id)}/clauses`);
        const data = await resp.json();
        libraryClauses.value = data.items || [];
        await loadLibraryChain(doc);
      }

      async function uploadLibraryList(fileList) {
        const body = new FormData();
        Array.from(fileList || []).forEach((file) => body.append("files", file));
        if (!body.has("files")) return;
        const resp = await fetch("/api/library/upload", { method: "POST", body });
        const data = await resp.json();
        if (!resp.ok) {
          showToast(formatApiError(data, "入库失败"), "error");
          return;
        }
        showToast(`已入库 ${ (data.items || []).length } 份`);
        await loadLibrary();
        if (data.items && data.items[0]) selectLibraryDoc(data.items[0]);
      }

      function uploadLibraryFiles(event) {
        uploadLibraryList(event.target.files);
        event.target.value = "";
      }

      function onLibraryDrop(event) {
        uploadLibraryList(event.dataTransfer.files);
      }

      async function makeLibraryLatest(doc) {
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(doc.id)}/make-latest`, { method: "POST" });
        if (!resp.ok) {
          showToast("设置默认最新版失败", "error");
          return;
        }
        await loadLibrary();
      }

      async function cycleLibraryStatus(doc) {
        const order = ["active", "obsolete", "draft"];
        const next = order[(order.indexOf(doc.status) + 1) % order.length];
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(doc.id)}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ status: next }),
        });
        if (!resp.ok) {
          showToast("更新状态失败", "error");
          return;
        }
        await loadLibrary();
      }

      function openLibraryMeta(doc) {
        libraryMeta.value = { ...doc };
      }

      async function saveLibraryMeta() {
        const doc = libraryMeta.value;
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(doc.id)}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({
            standard_code: doc.standard_code,
            family_code: doc.family_code,
            version_label: doc.version_label,
            version_year: doc.version_year,
            title: doc.title,
            supersedes_doc_id: doc.supersedes_doc_id || "",
            datasheet_ref: doc.datasheet_ref || "",
            report_template_status: doc.report_template_status || "",
            sop_ref: doc.sop_ref || "",
            last_checked_at: doc.last_checked_at || "",
          }),
        });
        if (!resp.ok) {
          showToast("保存元数据失败", "error");
          return;
        }
        libraryMeta.value = null;
        await loadLibrary();
      }

      async function removeLibraryDoc(doc) {
        const resp = await fetch(`/api/library/documents/${encodeURIComponent(doc.id)}`, { method: "DELETE" });
        if (!resp.ok) {
          showToast("删除失败", "error");
          return;
        }
        librarySelected.value = null;
        libraryClauses.value = [];
        await loadLibrary();
      }

      function openLibrarySearch() {
        librarySearchOpen.value = true;
        nextTick(() => librarySearchInput.value && librarySearchInput.value.focus());
      }

      let librarySearchTimer = null;
      function runLibrarySearch() {
        clearTimeout(librarySearchTimer);
        librarySearchTimer = setTimeout(async () => {
          const params = new URLSearchParams({
            q: libraryQuery.value,
            latest_only: libraryLatestOnly.value ? "true" : "false",
          });
          const resp = await fetch(`/api/library/search?${params.toString()}`);
          const data = await resp.json();
          libraryHits.value = data.items || [];
        }, 120);
      }

      function highlightSnippet(text) {
        return escapeHtml(text || "").replace(/\[\[(.+?)\]\]/g, "<mark>$1</mark>");
      }

      async function openSearchHit(hit) {
        librarySearchOpen.value = false;
        appMode.value = "library";
        viewMode.value = "library";
        await loadLibrary();
        const doc = libraryDocs.value.find((item) => item.id === hit.doc_id);
        if (doc) await selectLibraryDoc(doc);
        if (hit.file_ext === "pdf" && hit.page_start) openLibraryPage(doc, hit.page_start);
      }

      function openLibraryPage(doc, page, side) {
        if (!doc || doc.file_ext !== "pdf" || !page) return;
        const url = `/api/library/documents/${encodeURIComponent(doc.id)}/pdf-page?page=${page}&zoom=1.6`;
        const target = side === "new" ? "new" : "old";
        if (target === "new") {
          pdfDrawer.newPage = page;
          pdfDrawer.newUrl = url;
        } else if (!pdfDrawer.open) {
          pdfDrawer.oldPage = page;
          pdfDrawer.oldUrl = url;
          pdfDrawer.newPage = 0;
          pdfDrawer.newUrl = "";
        } else {
          pdfDrawer.newPage = page;
          pdfDrawer.newUrl = url;
        }
        pdfDrawer.open = true;
      }

      function renderCitations(text) {
        const safe = escapeHtml(text || "");
        return safe.replace(/\[([^\]\n]+·[^\]\n]+)\]/g, (all, token) => {
          return `<button type="button" class="page-badge" data-cite="${escapeHtml(token)}">${escapeHtml(token)}</button>`;
        });
      }

      function onCitationClick(event) {
        const button = event.target.closest("[data-cite]");
        if (!button) return;
        const token = button.getAttribute("data-cite");
        const cite = libraryCitations.value.find((item) => item.token === token);
        if (!cite) return;
        const doc = libraryDocs.value.find((item) => item.id === cite.doc_id) || {
          id: cite.doc_id,
          file_ext: cite.file_ext,
        };
        const side = pdfDrawer.open && pdfDrawer.oldUrl ? "new" : "old";
        openLibraryPage(doc, cite.page, side);
      }

      async function askLibrary() {
        const question = libraryQuestion.value.trim();
        if (!question) return;
        libraryChat.value.push({ role: "user", content: question });
        libraryQuestion.value = "";
        libraryAsking.value = true;
        libraryChat.value.push({ role: "assistant", content: "" });
        const answer = libraryChat.value[libraryChat.value.length - 1];
        try {
          const resp = await fetch("/api/library/ask", {
            method: "POST",
            headers: { "Content-Type": "application/json" },
              body: JSON.stringify({
              question,
              aggregate: libraryAggregate.value,
              history: libraryChat.value.slice(0, -1).map((turn) => ({ role: turn.role, content: turn.content })),
            }),
          });
          if (!resp.ok) {
            const errData = await resp.json().catch(() => ({}));
            throw new Error(formatApiError(errData, "提问失败"));
          }
          const reader = resp.body.getReader();
          const decoder = new TextDecoder("utf-8");
          let buffer = "";
          while (true) {
            const chunk = await reader.read();
            if (chunk.done) break;
            buffer += decoder.decode(chunk.value, { stream: true });
            const frames = buffer.split("\n\n");
            buffer = frames.pop() || "";
            frames.forEach((frame) => {
              const line = frame.trim();
              if (!line.startsWith("data:")) return;
              const evt = JSON.parse(line.slice(5).trim());
              if (evt.type === "meta") {
                libraryMissing.value = evt.missing_standards || [];
                libraryCard.value = evt.aggregate || null;
                libraryLabNotes.value = evt.lab_notes || [];
              }
              if (evt.type === "citations") libraryCitations.value = evt.items || [];
              if (evt.type === "chunk") answer.content += evt.text || "";
              if (evt.type === "error") showToast(evt.message || "AI 问答失败", "error");
            });
          }
        } catch (err) {
          answer.content = err.message || "提问失败";
        } finally {
          libraryAsking.value = false;
        }
      }

      async function archiveActiveComparison() {
        if (!activeComparison.value) return;
        const resp = await fetch(`/api/library/archive/${encodeURIComponent(activeComparison.value.id)}?side=both`, { method: "POST" });
        const data = await resp.json();
        if (!resp.ok) {
          showToast(formatApiError(data, "归档失败"), "error");
          return;
        }
        showToast(`已归档 ${ (data.items || []).length } 份到标准库`);
      }

      function levelOf(uid) {
        const items = (((activeComparison.value || {}).result || {}).ai_assessment || {}).items || {};
        return (items[uid] && items[uid].level) || "";
      }
      function levelLabel(uid) {
        const map = { SUBSTANTIVE: "实质性变更", MINOR: "一般调整", NOISE: "编辑噪声" };
        return map[levelOf(uid)] || "";
      }
      function summaryOf(uid) {
        const items = (((activeComparison.value || {}).result || {}).ai_assessment || {}).items || {};
        return (items[uid] && items[uid].summary_cn) || "";
      }
      const aiAssessment = computed(() => ((activeComparison.value || {}).result || {}).ai_assessment || {});
      const triagePercent = computed(() => {
        if (!triage.total) return triage.running ? 8 : 0;
        return Math.max(6, Math.round((triage.current / triage.total) * 100));
      });
      const noiseHiddenCount = computed(() => {
        const items = aiAssessment.value.items || {};
        return Object.values(items).filter((item) => item && item.level === "NOISE").length;
      });
      function toggleRawDiff(uid) { rawDiffOpen[uid] = !rawDiffOpen[uid]; }
      function firstPage(value) {
        const match = String(value || "").match(/(\d+)/);
        return match ? Number(match[1]) : 0;
      }
      function pdfUrl(side, page) {
        if (!activeComparison.value || !page) return "";
        const meta = side === "old" ? (activeComparison.value.result || {}).old_meta : (activeComparison.value.result || {}).new_meta;
        if (!meta || meta.file_type !== "pdf") return "";
        return `/api/comparisons/${encodeURIComponent(activeComparison.value.id)}/pdf-page?side=${side}&page=${page}&zoom=1.6`;
      }
      function openPdfDrawer(cl) {
        pdfDrawer.oldPage = firstPage(cl.old_page);
        pdfDrawer.newPage = firstPage(cl.new_page);
        pdfDrawer.oldUrl = pdfUrl("old", pdfDrawer.oldPage);
        pdfDrawer.newUrl = pdfUrl("new", pdfDrawer.newPage);
        pdfDrawer.open = true;
      }
      function stepPdf(side, delta) {
        const key = side === "old" ? "oldPage" : "newPage";
        const next = Math.max(1, (pdfDrawer[key] || 1) + delta);
        pdfDrawer[key] = next;
        if (side === "old") pdfDrawer.oldUrl = pdfUrl("old", next);
        else pdfDrawer.newUrl = pdfUrl("new", next);
      }
      function applyDeepseekPreset() {
        apiForm.base_url = "https://api.deepseek.com";
        if (!apiForm.models.includes("deepseek-chat")) apiForm.models.unshift("deepseek-chat", "deepseek-reasoner");
        if (!apiForm.model) apiForm.model = "deepseek-chat";
      }
      async function runTriage(retryFailed) {
        if (!activeComparison.value) return;
        triage.running = true;
        triage.current = 0;
        triage.total = 0;
        triage.message = retryFailed ? "正在重试失败批次…" : "正在分批分析差异";
        triageAbort = new AbortController();
        try {
          const resp = await fetch(`/api/comparisons/${encodeURIComponent(activeComparison.value.id)}/ai-triage`, {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({ retry_failed_only: !!retryFailed }),
            signal: triageAbort.signal,
          });
          if (!resp.ok) {
            const errData = await resp.json().catch(() => ({}));
            throw new Error(formatApiError(errData, "AI 分级失败"));
          }
          const reader = resp.body.getReader();
          const decoder = new TextDecoder("utf-8");
          let buffer = "";
          while (true) {
            const chunk = await reader.read();
            if (chunk.done) break;
            buffer += decoder.decode(chunk.value, { stream: true });
            const frames = buffer.split("\n\n");
            buffer = frames.pop() || "";
            frames.forEach((frame) => {
              const line = frame.trim();
              if (!line.startsWith("data:")) return;
              const evt = JSON.parse(line.slice(5).trim());
              if (evt.type === "job") triage.jobId = evt.job_id || "";
              if (evt.type === "progress") {
                triage.current = evt.current || triage.current;
                triage.total = evt.total || triage.total;
                triage.message = evt.message || triage.message;
              }
              if (evt.type === "batch_error") {
                if (!triage.failedBatches.includes(evt.batch)) triage.failedBatches.push(evt.batch);
                triage.message = evt.message || triage.message;
              }
              if (evt.type === "done" || evt.type === "partial") {
                if (!activeComparison.value.result) activeComparison.value.result = {};
                activeComparison.value.result.ai_assessment = evt.assessment || {};
                triage.failedBatches = (evt.assessment && evt.assessment.failed_batches) || [];
                triage.message = evt.type === "done" ? "分级完成" : "已保留完成的批次";
              }
              if (evt.type === "aborted") triage.message = evt.message || "已中止";
              if (evt.type === "error") throw new Error(evt.message || "AI 分级失败");
            });
          }
        } catch (err) {
          if (err.name !== "AbortError") showToast(err.message || "AI 分级失败", "error");
        } finally {
          triage.running = false;
          triageAbort = null;
        }
      }
      async function cancelTriage() {
        if (triage.jobId && activeComparison.value) {
          await fetch(`/api/comparisons/${encodeURIComponent(activeComparison.value.id)}/ai-triage/cancel?job_id=${encodeURIComponent(triage.jobId)}`, { method: "POST" });
        }
        if (triageAbort) triageAbort.abort();
      }
      function exportWordReport(id) {
        window.location.href = `/api/comparisons/${encodeURIComponent(id)}/export-docx`;
      }
      async function refreshUpdateStatus() {
        try {
          const resp = await fetch("/api/update/status");
          const data = await resp.json();
          Object.assign(updateStatus, data);
          if (data.repo) updateForm.repo = data.repo;
          if (data.branch) updateForm.branch = data.branch;
        } catch (err) {
          updateStatus.error = "暂时无法读取更新状态";
        }
      }
      function openUpdateModal() {
        showUpdateModal.value = true;
        refreshUpdateStatus();
      }
      async function saveUpdateConfig() {
        const resp = await fetch("/api/update/config", {
          method: "PUT",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ repo: updateForm.repo, branch: updateForm.branch }),
        });
        const data = await resp.json();
        if (!resp.ok) {
          showToast(formatApiError(data, "保存失败"), "error");
          return;
        }
        showToast("更新仓库已保存");
      }
      async function checkUpdateNow() {
        const resp = await fetch("/api/update/check", { method: "POST" });
        Object.assign(updateStatus, await resp.json());
      }
      async function applyUpdateNow() {
        updateApplying.value = true;
        try {
          const resp = await fetch("/api/update/apply", { method: "POST" });
          const data = await resp.json();
          if (!resp.ok) throw new Error(formatApiError(data, "更新失败"));
          showToast("正在重启，页面将自动恢复");
          const started = Date.now();
          const timer = setInterval(async () => {
            if (Date.now() - started > 90000) { clearInterval(timer); return; }
            try {
              const health = await fetch("/api/health", { cache: "no-store" });
              if (health.ok) { clearInterval(timer); window.location.reload(); }
            } catch (err) { /* restarting */ }
          }, 1500);
        } catch (err) {
          showToast(err.message || "更新失败", "error");
        } finally {
          updateApplying.value = false;
        }
      }

      return {
        theme,
        sidebarCollapsed,
        appMode,
        modeTabExcel,
        modeTabDoc,
        modePillStyle,
        switchAppMode,
        enterWorkbench,
        goToWelcome,
        viewMode,
        welcomeCanvas,
        chaptersSection,
        archSection,
        welcomeSimMode,
        welcomeSimStep,
        welcomeHeroPaused,
        welcomeDiagramPaused,
        welcomeDiagramKey,
        welcomeChapterIdx,
        welcomeChapterProgress,
        welcomeChapters,
        welcomeProofCounts,
        setWelcomeSimMode,
        restartWelcomeSim,
        toggleWelcomeHeroPause,
        restartDiagramPulse,
        chapterFillScale,
        selectWelcomeChapter,
        historyList,
        activeComparison,
        oldFileInput,
        newFileInput,
        oldFile,
        newFile,
        dragOverOld,
        dragOverNew,
        inspectLoading,
        inspectData,
        uploadError,
        sheetConfigs,
        options,
        comparing,
        compareStepIndex,
        compareSteps,
        activeSheetIdx,
        statusFilter,
        tagFilter,
        searchQuery,
        expandedUid,
        detailMode,
        rowRenderLimit,
        searchInput,
        sheetTabsWrap,
        pillStyle,
        animatedKpi,
        noteSavingUid,
        noteSavedUid,
        aiStreamingUid,
        aiStreamBuffer,
        aiErrorByUid,
        showApiModal,
        showApiKey,
        fetchingModels,
        savingApi,
        apiModalError,
        apiSettings,
        apiForm,
        showReconfigModal,
        recomparing,
        reconfigForm,
        // Mode B exports
        docOldFileInput,
        docNewFileInput,
        docOldFile,
        docNewFile,
        docDragOverOld,
        docDragOverNew,
        docInspectLoading,
        docInspectData,
        docUploadError,
        docOptions,
        docComparing,
        docCompareStepIndex,
        docCompareSteps,
        docStatusFilter,
        docTagFilter,
        docSearchQuery,
        docSearchInput,
        docDetailMode,
        docOutlineCollapsed,
        docOutlineChangesOnly,
        docActiveClauseUid,
        docFlashUid,
        docAuxOpen,
        docRowRenderLimit,
        docAnimatedKpi,
        showDocReconfigModal,
        docRecomparing,
        docReconfigForm,
        docScanWarnings,
        activeDocScanWarnings,
        docClauses,
        outlineClauses,
        filteredDocClauses,
        visibleDocClauses,
        onDocDragLeave,
        onDocDropFile,
        onDocPickFile,
        clearDocFile,
        toggleDocInspectOption,
        runDocComparison,
        setDocStatusFilter,
        toggleDocShowUnchanged,
        docStatusText,
        docStatusColor,
        scrollToClause,
        apiModalPanel,
        reconfigModalPanel,
        docReconfigModalPanel,
        deleteModalPanel,
        deleteCancelBtn,
        deleteConfirmTarget,
        deletingHistory,
        hasOpenModal,
        closeApiModal,
        closeReconfigModal,
        closeDocReconfigModal,
        requestDeleteHistory,
        cancelDeleteHistory,
        confirmDeleteHistory,
        resetExcelFilters,
        resetDocFilters,
        openDocReconfigModal,
        submitDocRecompare,
        toastMessage,
        toastType,
        enabledSheetCount,
        resultSheets,
        currentSheet,
        filteredRows,
        visibleRows,
        toggleTheme,
        shortName,
        splitNameTail,
        formatRowCoord,
        formatClauseCoord,
        formatPageCoord,
        isDocAuxOpen,
        openDocNote,
        formatFileSize,
        formatShortTime,
        totalMerged,
        statusText,
        summarizeRowCells,
        renderMarkdown,
        getReview,
        setSheetTabRef,
        selectSheet,
        sheetChangeCount,
        setStatusFilter,
        toggleShowUnchanged,
        onDragLeave,
        onDropFile,
        onPickFile,
        clearFile,
        toggleIgnoreHidden,
        onSheetMappingChange,
        onHeaderRowChanged,
        addManualSheetRow,
        toggleKeyColumn,
        runComparison,
        startNewComparison,
        loadHistoryItem,
        deleteHistoryItem,
        exportComparison,
        toggleExpandRow,
        toggleRowTag,
        onNoteInput,
        openReconfigModal,
        submitRecompare,
        openApiModal,
        fetchApiModels,
        saveApiSettings,
        runAiInterpret,
        hideNoise,
        rawDiffOpen,
        triage,
        pdfDrawer,
        updateStatus,
        updateForm,
        showUpdateModal,
        updateApplying,
        aiAssessment,
        triagePercent,
        noiseHiddenCount,
        levelOf,
        levelLabel,
        summaryOf,
        toggleRawDiff,
        openPdfDrawer,
        stepPdf,
        applyDeepseekPreset,
        runTriage,
        cancelTriage,
        exportWordReport,
        openUpdateModal,
        saveUpdateConfig,
        checkUpdateNow,
        applyUpdateNow,
        modeTabLibrary,
        libraryDocs,
        libraryFamilies,
        librarySelected,
        libraryClauses,
        libraryQuestion,
        libraryChat,
        libraryAsking,
        librarySearchOpen,
        libraryQuery,
        libraryHits,
        libraryLatestOnly,
        libraryMeta,
        libraryFileInput,
        librarySearchInput,
        loadLibrary,
        selectLibraryDoc,
        uploadLibraryFiles,
        onLibraryDrop,
        makeLibraryLatest,
        cycleLibraryStatus,
        openLibraryMeta,
        saveLibraryMeta,
        removeLibraryDoc,
        openLibrarySearch,
        runLibrarySearch,
        highlightSnippet,
        openSearchHit,
        renderCitations,
        onCitationClick,
        askLibrary,
        archiveActiveComparison,
        libraryAggregate,
        libraryMissing,
        libraryCard,
        libraryCompareIds,
        libraryCompareQuery,
        libraryMatrix,
        toggleCompareDoc,
        onCitationToken,
        runLibraryCompare,
        copyMatrix,
        exportMatrix,
        libraryChain,
        libraryRevisionId,
        clauseNote,
        libraryLabNotes,
        librarySnapshotInput,
        showConverter,
        converterKind,
        converterLeft,
        converterRight,
        converterLeftLabel,
        converterRightLabel,
        converterExtra,
        convertUnits,
        copyConverter,
        openClauseNote,
        saveClauseNote,
        removeClauseNote,
        exportLibrarySnapshot,
        importLibrarySnapshot,
      };
    },
  }).mount("#app");
})();
