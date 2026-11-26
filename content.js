/**
 * content.js
 * Outlook 网页版内容脚本：
 * 1. 防抖 MutationObserver 监听邮件列表并去重打标（[⚡ 重要工作] + 悬浮理由提示）
 * 2. 严格按需提取阅读区邮件线程，提供低调触发按钮与右键菜单联动
 * 3. 追踪当前激活或最近聚焦的富文本编辑区（含独立弹出浮层 [role="dialog"]）
 * 4. 调用 formatter.js 进行规范化排版与安全 HTML 注入，并在右下角呈现轻量 Toast
 */
(() => {
  'use strict';

  if (window.__ogaContentInitialized) {
    return;
  }
  window.__ogaContentInitialized = true;

  const Formatter = window.OutlookGeminiFormatter;
  const ThreadParser = window.OutlookThreadParser || null;
  const LLMUtils = window.OutlookLLMUtils || null;
  if (!Formatter) {
    console.error('[OGA] formatter.js 未加载，扩展初始化中止。');
    return;
  }

  const SCAN_CACHE_STORAGE_KEY = 'ogaScanCache';
  const MAX_PERSISTENT_CACHE_ITEMS = 600;

  // 全局状态
  let currentConfig = {
    autoScanEnabled: true,
    scanUnreadOnly: false,
    scanFastMode: 'auto',
    preloadBelowFold: true,
    preloadMaxItems: 60,
    enabledScanCategories: {
      urgent: true,
      todo: true,
      vip: true,
      invoice: true
    },
    vipContacts: '',
    invoiceKeywords:
      '电子发票, 增值税发票, 数电票, 报销凭证, 行程单, 订单确认, 已发货, 支付成功, 账单明细, Invoice, Receipt, Order Confirmation',
    replyLanguageMode: 'auto',
    selfIdentity: '',
    avoidDuplicateSignature: true,
    shortcut: 'Alt+G',
    fontFamily: 'Aptos, "Microsoft YaHei", "Segoe UI", Calibri, Arial, sans-serif',
    fontSize: '11pt',
    lineHeight: '1.6'
  };

  const scanResultCache = new Map(); // itemKey -> { important, category, priority, reason, badges }
  const inFlightKeys = new Set();
  const preloadedFolders = new Set();
  let lastScanToastError = '';
  let scanTimer = null;
  let buttonTimer = null;
  let persistCacheTimer = null;
  let preloadTimer = null;
  let isScanning = false;
  let rescanRequested = false;
  let isPreloading = false;
  let attachedScrollEl = null;
  let scrollThrottleTimer = null;
  let activeScanConfigSig = '';

  // 编辑器与选区追踪状态
  let lastFocusedEditor = null;
  let lastSavedEditor = null;
  let lastSavedRange = null;
  let lastSavedBookmark = null;
  let lastSelectedText = '';

  // 悬浮提示、Toast 与快捷指令面板 DOM 引用
  let tooltipEl = null;
  let toastContainerEl = null;
  let activeLoadingToast = null;
  let promptBarEl = null;
  let lastToggleTs = 0;
  let outsideClickHandler = null;

  /**
   * 向 background.js 发送消息的 Promise 封装
   */
  function sendRuntimeMessage(payload) {
    return new Promise((resolve, reject) => {
      try {
        chrome.runtime.sendMessage(payload, (response) => {
          if (chrome.runtime.lastError) {
            reject(new Error(chrome.runtime.lastError.message));
            return;
          }
          resolve(response || { ok: false, error: '未收到后台响应' });
        });
      } catch (err) {
        reject(err);
      }
    });
  }

  /**
   * 轻量哈希函数，用于在缺少稳定 data-convid 时生成唯一条目键值
   */
  function hashText(str) {
    let hash = 2166136261;
    for (let i = 0; i < str.length; i += 1) {
      hash ^= str.charCodeAt(i);
      hash = Math.imul(hash, 16777619);
    }
    return (hash >>> 0).toString(36);
  }

  /**
   * 判断元素在页面上是否实际可见
   */
  function isElementVisible(el) {
    if (!el || !el.isConnected) {
      return false;
    }
    const rect = el.getBoundingClientRect();
    if (rect.width <= 0 || rect.height <= 0) {
      return false;
    }
    const style = window.getComputedStyle(el);
    return style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0';
  }

  // ==================== 一、右下角轻量 Toast 提示 ====================

  function ensureToastContainer() {
    if (toastContainerEl && toastContainerEl.isConnected) {
      return toastContainerEl;
    }
    toastContainerEl = document.createElement('div');
    toastContainerEl.className = 'oga-toast-container';
    toastContainerEl.setAttribute('aria-live', 'polite');
    document.body.appendChild(toastContainerEl);
    return toastContainerEl;
  }

  function dismissToast(el) {
    if (!el || !el.isConnected) {
      return;
    }
    el.classList.add('oga-toast-leaving');
    setTimeout(() => {
      if (el.isConnected) {
        el.remove();
      }
    }, 200);
  }

  /**
   * 显示轻量右下角 Toast
   * @param {string} message
   * @param {'info'|'success'|'error'|'loading'} type
   * @param {number} durationMs loading 默认不自动消失
   */
  function showToast(message, type = 'info', durationMs = 3600) {
    const container = ensureToastContainer();
    const toast = document.createElement('div');
    toast.className = `oga-toast oga-toast-${type}`;

    const iconEl = document.createElement('span');
    iconEl.className = 'oga-toast-icon';
    if (type === 'loading') {
      iconEl.innerHTML = '<span class="oga-spinner"></span>';
    } else if (type === 'success') {
      iconEl.textContent = '✓';
    } else if (type === 'error') {
      iconEl.textContent = '!';
    } else {
      iconEl.textContent = '✦';
    }

    const textEl = document.createElement('span');
    textEl.className = 'oga-toast-text';
    textEl.textContent = message;

    toast.appendChild(iconEl);
    toast.appendChild(textEl);
    toast.addEventListener('click', () => dismissToast(toast));
    container.appendChild(toast);

    if (type === 'loading') {
      if (activeLoadingToast && activeLoadingToast !== toast) {
        dismissToast(activeLoadingToast);
      }
      activeLoadingToast = toast;
    } else if (durationMs > 0) {
      setTimeout(() => dismissToast(toast), durationMs);
    }

    return toast;
  }

  function clearLoadingToast() {
    if (activeLoadingToast) {
      dismissToast(activeLoadingToast);
      activeLoadingToast = null;
    }
  }

  // ==================== 二、列表自动扫描、0ms 本地快筛、彩色标签与下方预扫 ====================

  /**
   * 计算扫描规则指纹：当重点人物、发票词或启用分类改变时，自动失效旧缓存
   */
  function computeScanConfigSignature(cfg) {
    const c = cfg || currentConfig;
    return hashText(
      JSON.stringify({
        v: c.vipContacts || '',
        k: c.invoiceKeywords || '',
        c: c.importanceCriteria || '',
        e: c.enabledScanCategories || {}
      })
    );
  }

  function schedulePersistScanCache() {
    clearTimeout(persistCacheTimer);
    persistCacheTimer = setTimeout(() => {
      try {
        const entries = Array.from(scanResultCache.entries()).slice(-MAX_PERSISTENT_CACHE_ITEMS);
        chrome.storage.local.set({
          [SCAN_CACHE_STORAGE_KEY]: {
            sig: activeScanConfigSig || computeScanConfigSignature(currentConfig),
            entries
          }
        });
      } catch (_) {
        // 忽略存储写回异常
      }
    }, 1200);
  }

  function setScanCacheEntry(key, result) {
    if (!key || !result) {
      return;
    }
    if (scanResultCache.has(key)) {
      scanResultCache.delete(key);
    }
    scanResultCache.set(key, result);
    if (scanResultCache.size > MAX_PERSISTENT_CACHE_ITEMS) {
      const oldestKey = scanResultCache.keys().next().value;
      if (oldestKey) {
        scanResultCache.delete(oldestKey);
      }
    }
    schedulePersistScanCache();
  }

  async function loadPersistentScanCache() {
    activeScanConfigSig = computeScanConfigSignature(currentConfig);
    try {
      const data = await chrome.storage.local.get(SCAN_CACHE_STORAGE_KEY);
      const cached = data && data[SCAN_CACHE_STORAGE_KEY];
      if (cached && cached.sig === activeScanConfigSig && Array.isArray(cached.entries)) {
        for (const pair of cached.entries) {
          if (Array.isArray(pair) && pair[0] && pair[1]) {
            scanResultCache.set(String(pair[0]), pair[1]);
          }
        }
      }
    } catch (_) {
      // 忽略读取异常
    }
  }

  function clearScanCachesAndRescan() {
    scanResultCache.clear();
    inFlightKeys.clear();
    preloadedFolders.clear();
    activeScanConfigSig = computeScanConfigSignature(currentConfig);
    try {
      chrome.storage.local.remove(SCAN_CACHE_STORAGE_KEY);
    } catch (_) {
      // 忽略清理异常
    }
    clearAllBadges();
    if (currentConfig.autoScanEnabled) {
      scheduleListScan(120);
    }
  }

  /**
   * 定位邮件列表行（包含可视区域与虚拟列表下方预渲染的 overscan 行，并将可视行排在最前）
   */
  function findMessageListRows() {
    const candidates = new Set();

    document.querySelectorAll('[role="option"][data-convid], [role="listitem"][data-convid]').forEach((el) => {
      candidates.add(el);
    });

    document.querySelectorAll('[role="listbox"] [role="option"], [role="list"] [role="listitem"]').forEach((el) => {
      candidates.add(el);
    });

    const viewportRows = [];
    const overscanRows = [];
    const vh = window.innerHeight || 900;

    for (const el of candidates) {
      if (el.closest('[role="dialog"], [role="menu"], [role="combobox"], .oga-prompt-bar, .oga-command-panel')) {
        continue;
      }
      if (!isElementVisible(el)) {
        continue;
      }
      const rect = el.getBoundingClientRect();
      if (rect.height < 26 || rect.width < 140) {
        continue;
      }
      const textLen = (el.textContent || '').trim().length;
      if (textLen < 12) {
        continue;
      }
      if (rect.bottom >= -40 && rect.top <= vh + 40) {
        viewportRows.push(el);
      } else {
        overscanRows.push(el);
      }
    }
    return [...viewportRows, ...overscanRows];
  }

  /**
   * 定位邮件列表的可滚动父容器，用于监听滚动与静默预扫下方未显示区域
   */
  function findMailListScrollContainer() {
    const sampleRow =
      document.querySelector('[role="option"][data-convid]') ||
      document.querySelector('[role="listbox"] [role="option"]');
    if (!sampleRow || sampleRow.closest('[role="dialog"], [role="menu"], [role="combobox"]')) {
      return null;
    }

    let cur = sampleRow.parentElement;
    while (cur && cur !== document.body && cur !== document.documentElement) {
      const cs = window.getComputedStyle(cur);
      const overflowY = cs.overflowY || '';
      if (
        (overflowY === 'auto' || overflowY === 'scroll' || overflowY === 'overlay') &&
        cur.scrollHeight > cur.clientHeight + 40
      ) {
        return cur;
      }
      cur = cur.parentElement;
    }

    // 兜底：哪怕当前列表只有少量邮件暂未溢出，也绑定 [role="listbox"] 所在滚动外壳
    const listbox = sampleRow.closest('[role="listbox"], [role="list"]');
    if (listbox && listbox.parentElement) {
      return listbox.parentElement;
    }
    return null;
  }

  function ensureMailListScrollListener() {
    const scroller = findMailListScrollContainer();
    if (!scroller || scroller === attachedScrollEl) {
      return;
    }
    if (attachedScrollEl) {
      attachedScrollEl.removeEventListener('scroll', onMailListScroll);
    }
    attachedScrollEl = scroller;
    scroller.addEventListener('scroll', onMailListScroll, { passive: true });
  }

  function onMailListScroll() {
    if (!currentConfig.autoScanEnabled) {
      return;
    }
    clearTimeout(scrollThrottleTimer);
    scrollThrottleTimer = setTimeout(() => {
      applyCachedAndLocalBadgesToMountedRows();
      scheduleListScan(160);
    }, 90);
  }

  /**
   * 从邮件列表行中提取发件人、主题、摘要与未读状态，并定位主题注入锚点
   */
  function extractRowMetadata(row) {
    const ariaLabel = String(row.getAttribute('aria-label') || '').trim();
    const convid = String(row.getAttribute('data-convid') || '').trim();

    // 收集行内可见的文本节点/span，按语义线索识别发件人、主题、预览
    const spans = Array.from(row.querySelectorAll('span, div[title], [role="heading"]')).filter((el) => {
      if (el.closest('[data-oga-badge="true"]')) {
        return false;
      }
      const txt = (el.textContent || '').trim();
      if (!txt || txt.length > 260) {
        return false;
      }
      // 跳过包含大量子元素结构的容器，仅保留叶子级展示标签
      return el.children.length === 0 || (el.hasAttribute('title') && el.children.length <= 1);
    });

    let sender = '';
    let subject = '';
    let preview = '';
    let subjectAnchorEl = null;

    // 优先使用带 title 的语义文本（Outlook 列表发件人和主题常带 title 属性）
    const titledEls = spans.filter((el) => {
      const t = (el.getAttribute('title') || '').trim();
      return t.length >= 2 && !/^(已读|未读|标记|删除|固定|Read|Unread|Flag|Delete|Pin)$/i.test(t);
    });

    if (titledEls.length >= 2) {
      sender = (titledEls[0].getAttribute('title') || titledEls[0].textContent || '').trim();
      subject = (titledEls[1].getAttribute('title') || titledEls[1].textContent || '').trim();
      subjectAnchorEl = titledEls[1];
    } else if (titledEls.length === 1) {
      subject = (titledEls[0].getAttribute('title') || titledEls[0].textContent || '').trim();
      subjectAnchorEl = titledEls[0];
    }

    // 补全未识别出的发件人、主题和摘要
    const uniqueTexts = [];
    for (const el of spans) {
      const t = (el.textContent || '').replace(/\s+/g, ' ').trim();
      if (!t || t === sender || t === subject) {
        continue;
      }
      if (/^(\d{1,2}:\d{2}|昨天|星期[一二三四五六日]|周[一二三四五六日]|\d{4}\/\d{1,2}\/\d{1,2})$/.test(t)) {
        continue;
      }
      if (!uniqueTexts.includes(t)) {
        uniqueTexts.push(t);
      }
    }

    if (!sender && uniqueTexts.length > 0) {
      sender = uniqueTexts.shift() || '';
    }
    if (!subject && uniqueTexts.length > 0) {
      subject = uniqueTexts.shift() || '';
    }
    if (uniqueTexts.length > 0) {
      preview = uniqueTexts.join(' ').slice(0, 240);
    }

    // 兜底：利用 row 的 aria-label
    if (!subject && ariaLabel) {
      subject = ariaLabel.slice(0, 140);
    }
    if (!preview && ariaLabel) {
      preview = ariaLabel.slice(0, 240);
    }

    if (!subjectAnchorEl) {
      subjectAnchorEl =
        spans.find((el) => subject && (el.textContent || '').includes(subject.slice(0, 12))) ||
        spans[1] ||
        spans[0] ||
        row;
    }

    // 判断是否未读
    let isUnread = false;
    if (/^(未读|Unread)\b/i.test(ariaLabel) || /(未读|Unread)/i.test(ariaLabel.slice(0, 24))) {
      isUnread = true;
    } else if (
      row.querySelector('[aria-label*="未读" i], [aria-label*="Unread" i], [data-is-unread="true"]')
    ) {
      isUnread = true;
    } else if (subjectAnchorEl) {
      const fw = window.getComputedStyle(subjectAnchorEl).fontWeight;
      if (fw === 'bold' || Number(fw) >= 600) {
        isUnread = true;
      }
    }

    const fingerprint = `${sender}|${subject}|${preview.slice(0, 80)}`;
    const itemKey = convid ? `${convid}_${hashText(fingerprint)}` : `row_${hashText(fingerprint)}`;

    return {
      itemKey,
      sender,
      subject,
      preview,
      isUnread,
      subjectAnchorEl
    };
  }

  /**
   * 清理单行中的扩展标记（应对虚拟滚动节点复用或关闭扫描）
   */
  function clearRowBadge(row) {
    if (!row) {
      return;
    }
    row.querySelectorAll('[data-oga-badge="true"]').forEach((badge) => badge.remove());
  }

  /**
   * 清理页面所有重要度标签
   */
  function clearAllBadges() {
    document.querySelectorAll('[data-oga-badge="true"]').forEach((el) => el.remove());
    document.querySelectorAll('[data-gemini-scanned]').forEach((el) => {
      el.removeAttribute('data-gemini-scanned');
      el.removeAttribute('data-oga-key');
    });
    hideBadgeTooltip();
  }

  /**
   * 归一化条目结果中的彩色标签列表（兼容多标签重叠展示）
   */
  function normalizeResultBadges(result) {
    if (!result) {
      return [];
    }
    if (Array.isArray(result.badges)) {
      return result.badges;
    }
    if (!result.important) {
      return [];
    }
    const cat = result.category || (result.priority === 'medium' ? 'todo' : 'urgent');
    const fallbackMeta = {
      urgent: { icon: '⚡', label: '紧急重要' },
      todo: { icon: '📌', label: '待办' },
      vip: { icon: '★', label: '重点人物' },
      invoice: { icon: '🧾', label: '购物发票' }
    }[cat] || { icon: '⚡', label: '重要工作' };
    return [
      {
        type: cat,
        icon: fallbackMeta.icon,
        label: fallbackMeta.label,
        reason: result.reason || fallbackMeta.label
      }
    ];
  }

  /**
   * 在邮件主题旁注入多色分类标签组（红=紧急重要 / 黄=待办 / 紫=特定人物 / 绿=购物发票）
   */
  function renderRowBadges(row, meta, result) {
    clearRowBadge(row);
    const badges = normalizeResultBadges(result);
    if (badges.length === 0) {
      return;
    }

    const group = document.createElement('span');
    group.className = 'oga-badge-group';
    group.setAttribute('data-oga-badge', 'true');
    group.setAttribute('data-oga-key', meta.itemKey);

    for (const b of badges) {
      const badge = document.createElement('span');
      const type = ['urgent', 'todo', 'vip', 'invoice'].includes(b.type) ? b.type : 'urgent';
      badge.className = `oga-badge oga-badge-${type}`;
      badge.setAttribute('data-oga-badge-type', type);
      badge.setAttribute('data-oga-badge-title', `${b.icon} ${b.label}`);
      badge.setAttribute('data-oga-reason', b.reason || result.reason || b.label);
      badge.setAttribute('title', `${b.label}：${b.reason || result.reason || ''}`);

      const iconEl = document.createElement('span');
      iconEl.className = 'oga-badge-icon';
      iconEl.setAttribute('aria-hidden', 'true');
      iconEl.textContent = b.icon;

      const textNode = document.createTextNode(b.label);
      badge.appendChild(iconEl);
      badge.appendChild(textNode);
      group.appendChild(badge);
    }

    const anchor = meta.subjectAnchorEl;
    if (anchor && anchor !== row && anchor.parentElement) {
      if (anchor.nextSibling) {
        anchor.parentElement.insertBefore(group, anchor.nextSibling);
      } else {
        anchor.parentElement.appendChild(group);
      }
    } else {
      row.appendChild(group);
    }
  }

  // ==================== 悬浮 Tooltip（挂载在 body，避免被列表 overflow:hidden 裁剪） ====================

  function ensureTooltipEl() {
    if (tooltipEl && tooltipEl.isConnected) {
      return tooltipEl;
    }
    tooltipEl = document.createElement('div');
    tooltipEl.className = 'oga-tooltip';
    tooltipEl.style.display = 'none';
    document.body.appendChild(tooltipEl);
    return tooltipEl;
  }

  function showBadgeTooltip(badge) {
    const tip = ensureTooltipEl();
    const title = badge.getAttribute('data-oga-badge-title') || '⚡ 重要工作';
    const type = badge.getAttribute('data-oga-badge-type') || 'urgent';
    const reason = badge.getAttribute('data-oga-reason') || '重要工作或待办事项';
    tip.innerHTML = '';
    tip.setAttribute('data-oga-tip-type', type);

    const titleSpan = document.createElement('strong');
    titleSpan.textContent = title;
    const descSpan = document.createElement('span');
    descSpan.textContent = reason;

    tip.appendChild(titleSpan);
    tip.appendChild(descSpan);
    tip.style.display = 'flex';

    const rect = badge.getBoundingClientRect();
    const tipRect = tip.getBoundingClientRect();
    let left = rect.left;
    let top = rect.bottom + 6;

    if (left + tipRect.width > window.innerWidth - 12) {
      left = Math.max(12, window.innerWidth - tipRect.width - 12);
    }
    if (top + tipRect.height > window.innerHeight - 12) {
      top = Math.max(12, rect.top - tipRect.height - 6);
    }

    tip.style.left = `${Math.round(left)}px`;
    tip.style.top = `${Math.round(top)}px`;
  }

  function hideBadgeTooltip() {
    if (tooltipEl) {
      tooltipEl.style.display = 'none';
    }
  }

  document.addEventListener(
    'mouseenter',
    (ev) => {
      const target = ev.target && ev.target.closest ? ev.target.closest('.oga-badge') : null;
      if (target) {
        showBadgeTooltip(target);
      }
    },
    true
  );

  document.addEventListener(
    'mouseleave',
    (ev) => {
      const target = ev.target && ev.target.closest ? ev.target.closest('.oga-badge') : null;
      if (target) {
        hideBadgeTooltip();
      }
    },
    true
  );

  /**
   * 0ms 瞬时渲染：将已缓存结果与本地 VIP/发票快筛结果立即挂到当前已挂载行上
   */
  function applyCachedAndLocalBadgesToMountedRows() {
    if (!currentConfig.autoScanEnabled) {
      return;
    }
    const rows = findMessageListRows();
    for (const row of rows) {
      const meta = extractRowMetadata(row);
      if (!meta.subject && !meta.preview) {
        continue;
      }

      const prevKey = row.getAttribute('data-oga-key');
      if (prevKey && prevKey !== meta.itemKey) {
        clearRowBadge(row);
        row.removeAttribute('data-gemini-scanned');
      }

      if (scanResultCache.has(meta.itemKey)) {
        row.setAttribute('data-oga-key', meta.itemKey);
        row.setAttribute('data-gemini-scanned', 'done');
        const cached = scanResultCache.get(meta.itemKey);
        const existing = row.querySelector('[data-oga-badge="true"]');
        if (!existing || existing.getAttribute('data-oga-key') !== meta.itemKey) {
          renderRowBadges(row, meta, cached);
        }
        continue;
      }

      if (LLMUtils && row.getAttribute('data-gemini-scanned') !== 'done') {
        const localEval = LLMUtils.evaluateLocalEmailRules(meta, currentConfig);
        if (localEval.skipLlm) {
          const finalLocal = LLMUtils.composeScanBadgeResult(
            meta.itemKey,
            localEval.localCategory,
            localEval.localReason,
            localEval,
            false,
            currentConfig
          );
          setScanCacheEntry(meta.itemKey, finalLocal);
          row.setAttribute('data-oga-key', meta.itemKey);
          row.setAttribute('data-gemini-scanned', 'done');
          renderRowBadges(row, meta, finalLocal);
        } else if (localEval.vipHit || localEval.invoiceHit) {
          // 命中 VIP 时先 0ms 挂出紫色人物标，同时保留待大模型补充紧急/待办标签
          const provisional = LLMUtils.composeScanBadgeResult(
            meta.itemKey,
            localEval.localCategory,
            localEval.localReason,
            localEval,
            false,
            currentConfig
          );
          const existing = row.querySelector('[data-oga-badge="true"]');
          if (!existing || existing.getAttribute('data-oga-key') !== meta.itemKey) {
            row.setAttribute('data-oga-key', meta.itemKey);
            renderRowBadges(row, meta, provisional);
          }
        }
      }
    }
  }

  /**
   * 并发执行单批次后台大模型扫描并刷新对应 DOM
   */
  async function executeScanBatch(chunk, pairChunk) {
    let resp;
    try {
      resp = await sendRuntimeMessage({
        type: 'SCAN_EMAIL_LIST',
        items: chunk
      });
    } catch (err) {
      resp = { ok: false, error: err && err.message ? err.message : String(err) };
    }

    if (!resp || !resp.ok) {
      for (const { row, meta } of pairChunk) {
        inFlightKeys.delete(meta.itemKey);
        if (row && row.isConnected && row.getAttribute('data-oga-key') === meta.itemKey) {
          row.setAttribute('data-gemini-scanned', 'error');
        }
      }
      const errMsg = (resp && resp.error) || '邮件列表扫描失败';
      if (errMsg !== lastScanToastError) {
        lastScanToastError = errMsg;
        showToast(`自动扫描提示：${errMsg}`, 'error', 4800);
      }
      return 0;
    }

    lastScanToastError = '';
    const byId = new Map((resp.results || []).map((r) => [String(r.id), r]));
    let processedCount = 0;

    for (const { row, meta } of pairChunk) {
      inFlightKeys.delete(meta.itemKey);
      const result = byId.get(meta.itemKey);
      if (result) {
        setScanCacheEntry(meta.itemKey, result);
        processedCount += 1;
      }
      if (row && row.isConnected && row.getAttribute('data-oga-key') === meta.itemKey) {
        row.setAttribute('data-gemini-scanned', 'done');
        if (result) {
          renderRowBadges(row, meta, result);
        }
      }
    }

    // 同步刷新当前视野内任意复用同一 key 的行（应对预扫期间发生的列表微滚）
    if (processedCount > 0) {
      applyCachedAndLocalBadgesToMountedRows();
    }
    return processedCount;
  }

  /**
   * 将待扫条目切分为微批次（首批 6 封最快出标，后续 12 封/批），最多 3 批并发请求
   */
  async function dispatchConcurrentScanBatches(pendingItems, pairList) {
    const batches = [];
    let cursor = 0;
    while (cursor < pendingItems.length) {
      const size = batches.length === 0 && pendingItems.length > 6 ? 6 : 12;
      batches.push({
        items: pendingItems.slice(cursor, cursor + size),
        pairs: pairList.slice(cursor, cursor + size)
      });
      cursor += size;
    }

    let totalDone = 0;
    for (let i = 0; i < batches.length; i += 3) {
      const wave = batches.slice(i, i + 3);
      const outcomes = await Promise.allSettled(
        wave.map((b) => executeScanBatch(b.items, b.pairs))
      );
      for (const out of outcomes) {
        if (out.status === 'fulfilled') {
          totalDone += out.value || 0;
        }
      }
    }
    return totalDone;
  }

  /**
   * 静默预扫下方尚未滚动到的虚拟列表邮件（瞬时采集元数据并立即恢复原滚动条位置，全过程零打扰）
   */
  async function preloadBelowFoldEmails(options = {}) {
    const manual = Boolean(options.manual);
    const maxItems = Number(options.maxItems) || currentConfig.preloadMaxItems || 60;

    if (!currentConfig.autoScanEnabled) {
      if (manual) {
        showToast('请先在设置面板开启“邮件列表自动扫描”。', 'info');
      }
      return;
    }
    if (isPreloading) {
      if (manual) {
        showToast('正在预扫下方邮件列表，请稍候...', 'info');
      }
      return;
    }

    const scroller = findMailListScrollContainer();
    if (!scroller) {
      if (manual) {
        showToast('当前页面未检测到可滚动的邮件列表。', 'info');
      }
      return;
    }

    const folderKey = `${location.pathname}|${location.hash}|${activeScanConfigSig}`;
    if (!manual) {
      if (preloadedFolders.has(folderKey)) {
        return;
      }
      if (scroller.scrollTop > 40 || scroller.matches(':hover')) {
        return;
      }
    }

    isPreloading = true;
    let aborted = false;
    const onUserInterrupt = () => {
      aborted = true;
    };

    scroller.addEventListener('wheel', onUserInterrupt, { passive: true, once: true });
    scroller.addEventListener('pointerdown', onUserInterrupt, { passive: true, once: true });
    scroller.addEventListener('touchstart', onUserInterrupt, { passive: true, once: true });
    window.addEventListener('keydown', onUserInterrupt, { passive: true, once: true });

    const origTop = scroller.scrollTop;
    const harvestedMap = new Map();

    try {
      const stepPx = Math.max(260, Math.round(scroller.clientHeight * 0.85));
      const maxHops = 5;

      for (let hop = 1; hop <= maxHops; hop += 1) {
        if (aborted || harvestedMap.size >= maxItems) {
          break;
        }
        const maxScroll = Math.max(0, scroller.scrollHeight - scroller.clientHeight);
        const nextTop = Math.min(maxScroll, origTop + stepPx * hop);
        if (nextTop <= scroller.scrollTop + 10) {
          break;
        }

        scroller.scrollTop = nextTop;
        await new Promise((r) => setTimeout(r, 75));
        if (aborted) {
          break;
        }

        const rows = findMessageListRows();
        for (const row of rows) {
          if (harvestedMap.size >= maxItems) {
            break;
          }
          const meta = extractRowMetadata(row);
          if (!meta.subject && !meta.preview) {
            continue;
          }
          if (scanResultCache.has(meta.itemKey) || inFlightKeys.has(meta.itemKey)) {
            continue;
          }
          if (currentConfig.scanUnreadOnly && !meta.isUnread) {
            continue;
          }

          // 预扫采集瞬间同步执行 0ms 本地规则快筛
          if (LLMUtils) {
            const localEval = LLMUtils.evaluateLocalEmailRules(meta, currentConfig);
            if (localEval.skipLlm) {
              const localRes = LLMUtils.composeScanBadgeResult(
                meta.itemKey,
                localEval.localCategory,
                localEval.localReason,
                localEval,
                false,
                currentConfig
              );
              setScanCacheEntry(meta.itemKey, localRes);
              continue;
            }
          }

          if (!harvestedMap.has(meta.itemKey)) {
            harvestedMap.set(meta.itemKey, {
              id: meta.itemKey,
              sender: meta.sender,
              subject: meta.subject,
              preview: meta.preview,
              isUnread: meta.isUnread
            });
          }
        }

        if (nextTop >= maxScroll - 4) {
          break;
        }
      }
    } finally {
      // 无论成功或中断，第一时间无感还原用户原来的列表滚动位置
      scroller.scrollTop = origTop;
      scroller.removeEventListener('wheel', onUserInterrupt);
      scroller.removeEventListener('pointerdown', onUserInterrupt);
      scroller.removeEventListener('touchstart', onUserInterrupt);
      window.removeEventListener('keydown', onUserInterrupt);
    }

    try {
      const harvested = Array.from(harvestedMap.values());
      if (harvested.length === 0) {
        if (!aborted) {
          preloadedFolders.add(folderKey);
        }
        if (manual) {
          applyCachedAndLocalBadgesToMountedRows();
          showToast('下方暂未发现新的未扫描邮件（已缓存条目可直接显示标签）。', 'info', 3000);
        }
        return;
      }

      if (manual) {
        showToast(`正在预扫下方 ${harvested.length} 封邮件...`, 'loading');
      }

      for (const item of harvested) {
        inFlightKeys.add(item.id);
      }
      const pairs = harvested.map((item) => ({ row: null, meta: { itemKey: item.id } }));
      const doneCount = await dispatchConcurrentScanBatches(harvested, pairs);

      if (manual) {
        clearLoadingToast();
        showToast(`下方列表预扫完成：已标记并缓存 ${doneCount} 封邮件`, 'success', 3600);
      }
      if (!aborted) {
        preloadedFolders.add(folderKey);
      }
    } catch (err) {
      if (manual) {
        clearLoadingToast();
        showToast(err && err.message ? err.message : '预扫下方邮件失败', 'error', 4200);
      }
    } finally {
      isPreloading = false;
    }
  }

  /**
   * 扫描当前可见与预渲染邮件列表（0ms 本地秒标 + 微批次并发加速 + 自动触发下方预扫）
   */
  async function scanVisibleEmailList() {
    if (!currentConfig.autoScanEnabled) {
      return;
    }
    ensureMailListScrollListener();
    applyCachedAndLocalBadgesToMountedRows();

    if (isScanning) {
      rescanRequested = true;
      return;
    }

    isScanning = true;
    let hasMoreMountedUnscanned = false;

    try {
      const rows = findMessageListRows();
      const pendingItems = [];
      const rowMetaPairs = [];

      for (const row of rows) {
        const meta = extractRowMetadata(row);
        if (!meta.subject && !meta.preview) {
          continue;
        }

        if (scanResultCache.has(meta.itemKey)) {
          continue;
        }

        if (currentConfig.scanUnreadOnly && !meta.isUnread) {
          row.setAttribute('data-oga-key', meta.itemKey);
          row.setAttribute('data-gemini-scanned', 'skipped-read');
          continue;
        }

        const scanState = row.getAttribute('data-gemini-scanned');
        if (scanState === 'pending' || scanState === 'done' || scanState === 'error') {
          continue;
        }
        if (inFlightKeys.has(meta.itemKey)) {
          continue;
        }

        if (pendingItems.length >= 42) {
          hasMoreMountedUnscanned = true;
          continue;
        }

        row.setAttribute('data-oga-key', meta.itemKey);
        row.setAttribute('data-gemini-scanned', 'pending');
        inFlightKeys.add(meta.itemKey);

        pendingItems.push({
          id: meta.itemKey,
          sender: meta.sender,
          subject: meta.subject,
          preview: meta.preview,
          isUnread: meta.isUnread
        });
        rowMetaPairs.push({ row, meta });
      }

      if (pendingItems.length > 0) {
        await dispatchConcurrentScanBatches(pendingItems, rowMetaPairs);
      }
    } finally {
      isScanning = false;
      if (rescanRequested || hasMoreMountedUnscanned) {
        rescanRequested = false;
        scheduleListScan(140);
      } else if (currentConfig.preloadBelowFold) {
        clearTimeout(preloadTimer);
        preloadTimer = setTimeout(() => {
          void preloadBelowFoldEmails({ manual: false });
        }, 650);
      }
    }
  }

  function scheduleListScan(delayMs = 180) {
    if (!currentConfig.autoScanEnabled) {
      return;
    }
    clearTimeout(scanTimer);
    scanTimer = setTimeout(() => {
      void scanVisibleEmailList();
    }, delayMs);
  }

  // ==================== 三、编辑器锁定、选区保存与邮件正文提取 ====================

  /**
   * 判断一个节点是否为邮件正文富文本编辑区（排除收件人、主题、搜索框）
   */
  function isComposeBodyEditor(el) {
    if (!el || el.nodeType !== 1 || !el.isConnected) {
      return false;
    }
    if (!el.matches('div[role="textbox"][contenteditable="true"]')) {
      return false;
    }
    const label = String(el.getAttribute('aria-label') || '');
    if (/^(收件人|抄送|密送|主题|搜索|To|Cc|Bcc|Subject|Search)\b/i.test(label)) {
      return false;
    }
    const rect = el.getBoundingClientRect();
    return rect.width >= 120 && rect.height >= 30 && isElementVisible(el);
  }

  /**
   * 从任意事件目标向上查找所属的正文编辑区
   */
  function resolveComposeEditorFromTarget(target) {
    if (!target || typeof target.closest !== 'function') {
      return null;
    }
    const tb = target.closest('div[role="textbox"][contenteditable="true"]');
    return isComposeBodyEditor(tb) ? tb : null;
  }

  /**
   * 记录用户当前或最近的光标/选区（避免点击面板或快捷键触发时丢失位置）
   */
  function captureEditorSelection(editorHint) {
    // 若当前焦点在插件自身快捷面板内，不覆盖此前记录的邮件编辑器光标
    if (promptBarEl && promptBarEl.contains(document.activeElement)) {
      return;
    }
    const sel = window.getSelection();
    if (!sel || sel.rangeCount === 0) {
      return;
    }
    const range = sel.getRangeAt(0);
    const anchorEl =
      range.commonAncestorContainer.nodeType === 1
        ? range.commonAncestorContainer
        : range.commonAncestorContainer.parentElement;
    if (anchorEl && anchorEl.closest && anchorEl.closest('[data-oga-ui="true"]')) {
      return;
    }
    const editor = editorHint || resolveComposeEditorFromTarget(anchorEl);
    if (!editor || !editor.contains(range.commonAncestorContainer)) {
      return;
    }
    lastFocusedEditor = editor;
    lastSavedEditor = editor;
    lastSavedRange = range.cloneRange();
    lastSavedBookmark = Formatter.captureCaretBookmark(editor, range);
    lastSelectedText = sel.toString();
  }

  /**
   * 获取 Range 在视口中的定位矩形（兼容空行折叠光标）
   */
  function getCaretViewportRect(range, editor) {
    if (range) {
      try {
        const rects = range.getClientRects();
        if (rects && rects.length > 0 && (rects[0].height > 0 || rects[0].width > 0)) {
          return rects[0];
        }
        const rect = range.getBoundingClientRect();
        if (rect && (rect.height > 0 || rect.width > 0 || rect.top > 0 || rect.left > 0)) {
          return rect;
        }
        const node = range.startContainer && range.startContainer.nodeType === 1
          ? range.startContainer
          : range.startContainer && range.startContainer.parentElement;
        if (node && typeof node.getBoundingClientRect === 'function') {
          const nRect = node.getBoundingClientRect();
          if (nRect.width > 0 || nRect.height > 0) {
            return nRect;
          }
        }
      } catch (_) {
        // 忽略测量异常，回退到编辑框矩形
      }
    }
    if (editor && editor.isConnected) {
      return editor.getBoundingClientRect();
    }
    return null;
  }

  /**
   * 在打开浮动面板前捕获当前编辑器与精确光标快照
   */
  function captureCurrentCaretSnapshot() {
    captureEditorSelection(null);

    let editor = null;
    const sel = window.getSelection();
    if (sel && sel.rangeCount > 0) {
      const liveRange = sel.getRangeAt(0);
      const anchorEl =
        liveRange.commonAncestorContainer.nodeType === 1
          ? liveRange.commonAncestorContainer
          : liveRange.commonAncestorContainer.parentElement;
      const liveEditor = resolveComposeEditorFromTarget(anchorEl);
      if (liveEditor && liveEditor.contains(liveRange.commonAncestorContainer)) {
        const cloned = liveRange.cloneRange();
        const bookmark = Formatter.captureCaretBookmark(liveEditor, cloned);
        return {
          editor: liveEditor,
          range: cloned,
          bookmark,
          selectedText: sel.toString(),
          caretRect: getCaretViewportRect(cloned, liveEditor)
        };
      }
    }

    if (isComposeBodyEditor(lastSavedEditor)) {
      editor = lastSavedEditor;
    } else {
      editor = findActiveComposeEditor();
    }

    const validSavedRange =
      editor &&
      lastSavedRange &&
      lastSavedRange.startContainer &&
      editor.contains(lastSavedRange.startContainer) &&
      editor.contains(lastSavedRange.endContainer)
        ? lastSavedRange.cloneRange()
        : null;

    return {
      editor,
      range: validSavedRange,
      bookmark: editor && lastSavedEditor === editor ? lastSavedBookmark : null,
      selectedText: editor && lastSavedEditor === editor ? lastSelectedText : '',
      caretRect: getCaretViewportRect(validSavedRange, editor)
    };
  }

  // 在捕获阶段持续跟踪焦点与光标/选区变化
  document.addEventListener(
    'focusin',
    (ev) => {
      const editor = resolveComposeEditorFromTarget(ev.target);
      if (editor) {
        lastFocusedEditor = editor;
        captureEditorSelection(editor);
      }
    },
    true
  );

  document.addEventListener(
    'mousedown',
    (ev) => {
      const editor = resolveComposeEditorFromTarget(ev.target);
      if (editor) {
        lastFocusedEditor = editor;
      }
    },
    true
  );

  document.addEventListener(
    'contextmenu',
    (ev) => {
      const editor = resolveComposeEditorFromTarget(ev.target);
      if (editor) {
        lastFocusedEditor = editor;
        captureEditorSelection(editor);
      } else {
        captureEditorSelection(null);
      }
    },
    true
  );

  document.addEventListener(
    'mouseup',
    () => {
      captureEditorSelection(null);
    },
    true
  );

  document.addEventListener(
    'keyup',
    () => {
      captureEditorSelection(null);
    },
    true
  );

  document.addEventListener('selectionchange', () => {
    captureEditorSelection(null);
  });

  /**
   * 精确锁定当前激活、最近聚焦或独立弹窗中的发件富文本编辑器
   */
  function findActiveComposeEditor() {
    if (isComposeBodyEditor(document.activeElement)) {
      return document.activeElement;
    }
    if (isComposeBodyEditor(lastFocusedEditor)) {
      return lastFocusedEditor;
    }

    // 优先检测独立弹出的发件浮层 ([role="dialog"])，按 z-index 降序选取最顶层浮层
    const dialogs = Array.from(document.querySelectorAll('[role="dialog"]')).filter(isElementVisible);
    dialogs.sort((a, b) => {
      const za = Number(window.getComputedStyle(a).zIndex) || 0;
      const zb = Number(window.getComputedStyle(b).zIndex) || 0;
      return zb - za;
    });
    for (const dlg of dialogs) {
      const candidates = Array.from(dlg.querySelectorAll('div[role="textbox"][contenteditable="true"]'));
      const found = candidates.find(isComposeBodyEditor);
      if (found) {
        return found;
      }
    }

    // 再检测主区域内的内嵌回复框
    const mainEl = document.querySelector('[role="main"]');
    if (mainEl) {
      const found = Array.from(mainEl.querySelectorAll('div[role="textbox"][contenteditable="true"]')).find(
        isComposeBodyEditor
      );
      if (found) {
        return found;
      }
    }

    // 全局兜底查找可见的正文编辑框
    return Array.from(document.querySelectorAll('div[role="textbox"][contenteditable="true"]')).find(
      isComposeBodyEditor
    ) || null;
  }

  /**
   * 定位当前邮件阅读区容器
   */
  function findReadingPaneContainer() {
    const selectors = [
      '[aria-label*="阅读窗格" i]',
      '[aria-label*="Reading Pane" i]',
      '[role="region"][aria-label*="邮件" i]',
      '[role="region"][aria-label*="Message" i]',
      '[role="main"]'
    ];
    for (const sel of selectors) {
      const nodes = document.querySelectorAll(sel);
      for (const node of nodes) {
        if (!isElementVisible(node)) {
          continue;
        }
        // 阅读区通常包含邮件正文文档节点或标题节点
        if (
          node.querySelector('[role="document"], [aria-label*="邮件正文" i], [aria-label*="Message body" i], [role="heading"]')
        ) {
          return node;
        }
      }
    }
    return document.querySelector('[role="main"]') || null;
  }

  /**
   * 查找并点击 Outlook 原生“回复”按钮，等待富文本回复框挂载
   */
  function findNativeReplyButton() {
    const scope = findReadingPaneContainer() || document;
    const buttons = Array.from(scope.querySelectorAll('button')).filter(isElementVisible);
    const exactMatch = buttons.find((btn) => {
      if (btn.closest('[data-oga-ui="true"]')) {
        return false;
      }
      const label = (btn.getAttribute('aria-label') || btn.getAttribute('title') || btn.textContent || '').trim();
      return /^(回复|答复|Reply)$/i.test(label);
    });
    if (exactMatch) {
      return exactMatch;
    }
    return buttons.find((btn) => {
      if (btn.closest('[data-oga-ui="true"]')) {
        return false;
      }
      const label = (btn.getAttribute('aria-label') || btn.getAttribute('title') || btn.textContent || '').trim();
      return /^(全部答复|全部回复|Reply all)$/i.test(label);
    }) || null;
  }

  function ensureComposeEditorOpen(timeoutMs = 3500) {
    const existing = findActiveComposeEditor();
    if (existing) {
      return Promise.resolve(existing);
    }

    const replyBtn = findNativeReplyButton();
    if (!replyBtn) {
      return Promise.resolve(null);
    }

    replyBtn.click();

    return new Promise((resolve) => {
      let settled = false;
      const done = (editor) => {
        if (settled) {
          return;
        }
        settled = true;
        observer.disconnect();
        clearTimeout(timer);
        resolve(editor || null);
      };

      const observer = new MutationObserver(() => {
        const editor = findActiveComposeEditor();
        if (editor) {
          done(editor);
        }
      });

      observer.observe(document.body, {
        childList: true,
        subtree: true
      });

      const timer = setTimeout(() => {
        done(findActiveComposeEditor());
      }, timeoutMs);
    });
  }

  /**
   * 定位写信框所属的外层写信表单容器（兼容内嵌回复框与独立弹出窗）
   */
  function findComposeFormContainer(editor) {
    if (!editor) {
      return findReadingPaneContainer() || document;
    }
    const dlg = editor.closest('[role="dialog"]');
    if (dlg) {
      return dlg;
    }
    let cur = editor.parentElement;
    while (cur && cur !== document.body) {
      if (
        cur.querySelector(
          'button[aria-label*="发送" i], button[aria-label*="Send" i], [aria-label*="收件人" i], [aria-label^="To" i]'
        )
      ) {
        return cur;
      }
      cur = cur.parentElement;
    }
    return findReadingPaneContainer() || document;
  }

  /**
   * 清洗收件人胶囊标签文本（剔除删除按钮符号 × 与前后标签名）
   */
  function cleanRecipientChipText(raw) {
    return String(raw || '')
      .replace(/^[\s⊗×✕✕+]+|[\s⊗×✕✕]+$/g, '')
      .replace(/\b(删除|移除|Remove|Delete)\b/gi, '')
      .replace(/^(收件人|抄送|密送|To|Cc|Bcc)\s*[:：]?\s*/i, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  /**
   * 从当前激活写信区提取真实的【收件人 To】与【抄送 Cc】胶囊列表，精准锁定回复给谁
   */
  function extractComposeRecipients(editorHint) {
    const editor = editorHint || findActiveComposeEditor();
    const scope = findComposeFormContainer(editor);
    const toList = [];
    const ccList = [];

    const collectFromRow = (rowEl, bucket) => {
      if (!rowEl) {
        return;
      }
      const chipSelectors =
        '[role="listitem"], [role="option"], [data-is-focusable="true"][aria-label], span[title*="@"], div[aria-label*="@"]';
      const chips = Array.from(rowEl.querySelectorAll(chipSelectors)).filter(
        (el) => !el.closest('[contenteditable="true"]') && isElementVisible(el)
      );

      for (const chip of chips) {
        // 跳过纯操作按钮（如“收件人”“抄送”自身按钮）
        const raw =
          chip.getAttribute('title') ||
          chip.getAttribute('aria-label') ||
          chip.textContent ||
          '';
        const cleaned = cleanRecipientChipText(raw);
        if (
          !cleaned ||
          cleaned.length < 2 ||
          cleaned.length > 120 ||
          /^(收件人|抄送|密送|To|Cc|Bcc|展开|显示更多)$/i.test(cleaned)
        ) {
          continue;
        }
        if (!bucket.includes(cleaned)) {
          bucket.push(cleaned);
        }
      }

      // 若未匹配到标准角色胶囊，尝试从与“收件人”按钮同行右侧的文本块提取
      if (bucket.length === 0) {
        const clone = rowEl.cloneNode(true);
        clone.querySelectorAll('input, button[aria-label="收件人"], button[aria-label="To"], button[aria-label="抄送"], button[aria-label="Cc"]').forEach((n) => n.remove());
        const fallbackTxt = cleanRecipientChipText(clone.textContent || '');
        if (fallbackTxt && fallbackTxt.length >= 2 && fallbackTxt.length <= 120) {
          bucket.push(fallbackTxt);
        }
      }
    };

    if (scope && scope.querySelectorAll) {
      // 方式 1：通过按钮（收件人 / To / 抄送 / Cc）所在行容器查找
      const buttons = Array.from(scope.querySelectorAll('button, label')).filter(
        (el) => !el.closest('[contenteditable="true"]') && isElementVisible(el)
      );
      for (const btn of buttons) {
        const txt = (btn.textContent || btn.getAttribute('aria-label') || '').trim();
        if (/^(收件人|To)$/i.test(txt)) {
          const row = btn.parentElement && btn.parentElement.children.length > 1
            ? btn.parentElement
            : btn.parentElement?.parentElement;
          collectFromRow(row, toList);
        } else if (/^(抄送|Cc)$/i.test(txt)) {
          const row = btn.parentElement && btn.parentElement.children.length > 1
            ? btn.parentElement
            : btn.parentElement?.parentElement;
          collectFromRow(row, ccList);
        }
      }

      // 方式 2：通过 aria-label 容器补充查找
      if (toList.length === 0) {
        scope.querySelectorAll('[aria-label*="收件人" i], [aria-label^="To" i]').forEach((el) => {
          if (!el.matches('input, button')) {
            collectFromRow(el, toList);
          }
        });
      }
      if (ccList.length === 0) {
        scope.querySelectorAll('[aria-label*="抄送" i], [aria-label^="Cc" i]').forEach((el) => {
          if (!el.matches('input, button')) {
            collectFromRow(el, ccList);
          }
        });
      }
    }

    return { composeTo: toList, composeCc: ccList };
  }

  /**
   * 识别当前登录用户自身身份（避免在多轮往来中把“我”之前发出的邮件误判为收件人来信）
   */
  function detectSelfIdentity() {
    if (currentConfig.selfIdentity && String(currentConfig.selfIdentity).trim()) {
      return String(currentConfig.selfIdentity).trim();
    }

    // 尝试从 Outlook 顶部账号管理按钮读取当前用户姓名/邮箱
    const meBtn = document.querySelector(
      '#O365_MainLink_Me, button[aria-label*="帐户管理器" i], button[aria-label*="账户管理器" i], button[aria-label*="Account manager" i], [data-tid="me-control-button"]'
    );
    if (meBtn) {
      const label = String(meBtn.getAttribute('aria-label') || meBtn.getAttribute('title') || meBtn.textContent || '')
        .replace(/^(帐户管理器|账户管理器|Account manager(?:\s+for)?)\s*[（(:：-]?\s*/i, '')
        .replace(/[）)]\s*$/, '')
        .trim();
      if (label && label.length >= 2 && label.length <= 100) {
        return label;
      }
    }

    return '';
  }

  /**
   * 从阅读窗格中逐张提取展开的邮件卡片（包含各自的发件人、收件人、发送时间与该卡片是否挂载着当前内嵌回复框）
   */
  function extractReadingPaneCards(pane, activeEditor) {
    if (!pane) {
      return [];
    }

    const bodyNodes = Array.from(
      pane.querySelectorAll('[role="document"], [aria-label*="邮件正文" i], [aria-label*="Message body" i]')
    ).filter((el) => !el.closest('[contenteditable="true"]') && isElementVisible(el));

    const topBodyNodes = bodyNodes.filter(
      (el) => !bodyNodes.some((other) => other !== el && other.contains(el))
    );

    const timePattern =
      /(\d{4}[-/年.]\d{1,2}[-/月.]\d{1,2}[^\n]{0,20}|\d{1,2}月\d{1,2}日[^\n]{0,16}|\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+\d{4}[^\n]{0,18}|(?:今天|昨天|前天|Today|Yesterday)\s*[^\n]{0,14}|\b\d{1,2}:\d{2}\s*(?:AM|PM)?)/i;

    return topBodyNodes.map((bodyNode) => {
      // 向上寻找仅包裹当前单封邮件的卡片容器（停在包含多封 bodyNode 的公共祖先之前）
      let cardEl = bodyNode.parentElement;
      while (cardEl && cardEl !== pane && cardEl !== document.body) {
        const parent = cardEl.parentElement;
        if (!parent || parent === pane) {
          break;
        }
        const siblingBodies = topBodyNodes.filter((other) => other !== bodyNode && parent.contains(other));
        if (siblingBodies.length > 0) {
          break;
        }
        cardEl = parent;
      }

      let sender = '';
      let to = '';
      let timeStr = '';
      let isReplyTargetCard = false;

      if (cardEl) {
        if (
          activeEditor &&
          (cardEl.contains(activeEditor) ||
            (cardEl.nextElementSibling && cardEl.nextElementSibling.contains(activeEditor)))
        ) {
          isReplyTargetCard = true;
        }

        // 在卡片头部（排除邮件正文节点和编辑器）提取发件人、时间与收件人
        const headerCandidates = Array.from(
          cardEl.querySelectorAll('span, time, div[aria-label], button[aria-label]')
        ).filter(
          (el) =>
            !bodyNode.contains(el) &&
            !el.closest('[contenteditable="true"], [data-oga-ui="true"], [role="toolbar"]') &&
            el.children.length <= 2
        );

        for (const el of headerCandidates) {
          const aria = String(el.getAttribute('aria-label') || '').trim();
          const title = String(el.getAttribute('title') || '').trim();
          const txt = String(el.textContent || '').replace(/\s+/g, ' ').trim();

          if (!sender) {
            if (/^(发件人|From)\s*[:：]/i.test(aria)) {
              sender = aria.replace(/^(发件人|From)\s*[:：]\s*/i, '').trim();
            } else if (/@/.test(title) && txt.length >= 2 && txt.length <= 80) {
              sender = `${txt} <${title}>`;
            } else if (/@/.test(aria) && aria.length <= 100 && !/^(收件人|抄送|To|Cc)/i.test(aria)) {
              sender = aria;
            }
          }

          if (!to && /^(收件人|To)\s*[:：]/i.test(aria || txt)) {
            to = (aria || txt).replace(/^(收件人|To)\s*[:：]\s*/i, '').trim();
          }

          if (!timeStr) {
            if (el.tagName === 'TIME') {
              timeStr = el.getAttribute('datetime') || txt;
            } else {
              const tm = (aria || txt).match(timePattern);
              if (tm && txt.length <= 60) {
                timeStr = tm[1].trim();
              }
            }
          }
        }
      }

      const body = (bodyNode.innerText || bodyNode.textContent || '').trim();
      return {
        sender: sender.slice(0, 120),
        to: to.slice(0, 160),
        timeStr: timeStr.slice(0, 60),
        body,
        isReplyTargetCard
      };
    });
  }

  /**
   * 从正在回复的编辑框底部引用区提取历史往来正文（兼容独立弹出回复窗口或全屏回复视图）
   */
  function extractQuotedThreadFromComposeEditor(editorHint) {
    const editor = editorHint || findActiveComposeEditor();
    if (!editor || !editor.childNodes) {
      return '';
    }
    const cutoff = Formatter.findDraftCutoffNode(editor);
    if (!cutoff) {
      return '';
    }
    // 跳过仅签名块，从 #divRplyFwdMsg / <hr> / 原始邮件分隔符处开始收集历史引用
    const chunks = [];
    let collecting = false;
    for (let i = 0; i < editor.childNodes.length; i += 1) {
      const node = editor.childNodes[i];
      if (!collecting) {
        const isQuoteStart =
          node.nodeType === 1 &&
          (node.id === 'divRplyFwdMsg' ||
            node.id === 'appendonsend' ||
            node.tagName === 'HR' ||
            (typeof node.querySelector === 'function' && node.querySelector('#divRplyFwdMsg, #appendonsend, hr')) ||
            /^(Original Message|原始邮件|转发的邮件|发件人:|From:)/i.test((node.textContent || '').trim()));
        if (isQuoteStart || node === cutoff) {
          const isPureSig =
            node.nodeType === 1 &&
            (/signature/i.test(node.id || '') ||
              /^[-_—–=]{6,}$/.test((node.textContent || '').trim()) ||
              (typeof node.querySelector === 'function' && Boolean(node.querySelector('#Signature, [id*="Signature" i]')))) &&
            node.id !== 'divRplyFwdMsg' &&
            node.id !== 'appendonsend';
          if (!isPureSig || isQuoteStart) {
            collecting = true;
          }
        }
      }
      if (collecting) {
        const txt = (node.innerText || node.textContent || '').trim();
        if (txt) {
          chunks.push(txt);
        }
      }
    }
    return chunks.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  }

  /**
   * 提取当前邮件完整结构化上下文：
   * 包含主题、收件人胶囊、我的身份、编辑器是否有签名档、各轮卡片与时间正序分析结果
   */
  function extractCurrentEmailThread(editorHint, forceLanguage) {
    const activeEditor = editorHint || findActiveComposeEditor();
    const pane = findReadingPaneContainer();

    // 1. 提取主题（先查阅读区标题，再查写信区主题输入框）
    let subject = '';
    if (pane) {
      const headings = Array.from(pane.querySelectorAll('[role="heading"], h1, h2')).filter(
        (el) => !el.closest('[contenteditable="true"]') && isElementVisible(el)
      );
      for (const h of headings) {
        const txt = (h.textContent || '').replace(/\s+/g, ' ').trim();
        if (txt && txt.length >= 2) {
          subject = txt;
          break;
        }
      }
    }
    if (!subject) {
      const subjInput = document.querySelector(
        'input[aria-label*="主题" i], input[aria-label*="Subject" i], input[placeholder*="主题" i], input[placeholder*="Subject" i]'
      );
      if (subjInput && isElementVisible(subjInput)) {
        subject = String(subjInput.value || '').trim();
      }
    }

    // 2. 提取写信框收件人、自身身份与签名档存在性
    const { composeTo, composeCc } = extractComposeRecipients(activeEditor);
    const selfIdentity = detectSelfIdentity();
    const hasEditorSignature = Formatter.hasEditorSignatureBlock(activeEditor);

    // 3. 提取阅读区多卡片与编辑器引用链
    const cards = extractReadingPaneCards(pane, activeEditor);
    const quotedChainText = extractQuotedThreadFromComposeEditor(activeEditor);

    let threadText = cards.map((c) => c.body).filter(Boolean).join('\n\n---\n\n').trim();
    if (!threadText) {
      threadText = quotedChainText;
    }
    if (!threadText && pane) {
      const clone = pane.cloneNode(true);
      clone
        .querySelectorAll('[contenteditable="true"], [role="toolbar"], [data-oga-ui="true"], button')
        .forEach((n) => n.remove());
      threadText = (clone.textContent || '').replace(/\n{3,}/g, '\n\n').trim();
    }

    let sender = '';
    if (pane) {
      const senderNode = pane.querySelector(
        '[aria-label*="发件人" i], [aria-label*="From" i], button[aria-label*="@"]'
      );
      if (senderNode && !senderNode.closest('[contenteditable="true"]')) {
        sender = (senderNode.getAttribute('aria-label') || senderNode.textContent || '').trim().slice(0, 120);
      }
    }

    if (threadText.length > 8000) {
      threadText = `${threadText.slice(0, 5000)}\n\n...（中间较早往来记录已省略）...\n\n${threadText.slice(-2600)}`;
    }

    const baseCtx = {
      subject,
      sender,
      threadText,
      cards,
      quotedChainText,
      composeTo,
      composeCc,
      selfIdentity,
      hasEditorSignature,
      forceLanguage: forceLanguage === 'zh' || forceLanguage === 'en' ? forceLanguage : null
    };

    if (ThreadParser) {
      baseCtx.threadAnalysis = ThreadParser.analyzeEmailThread(baseCtx, { selfIdentity });
    }

    return baseCtx;
  }

  // ==================== 四、阅读区低调按需按钮 ====================

  function ensureReadingPaneButton() {
    const pane = findReadingPaneContainer();
    if (!pane) {
      return;
    }

    const hasReadableEmail = Boolean(
      pane.querySelector('[role="document"], [aria-label*="邮件正文" i], [aria-label*="Message body" i]')
    );
    if (!hasReadableEmail) {
      return;
    }

    const existingBtn = pane.querySelector('[data-oga-reply-btn="true"]');
    const shortcutLabel = currentConfig.shortcut || 'Alt+G';
    if (existingBtn) {
      existingBtn.setAttribute('title', `按需生成回复（也可随时按 ${shortcutLabel} 呼出快捷面板，直接插入光标处）`);
      return;
    }

    // 找到阅读区内的操作栏或标题旁位置
    const replyBtn = findNativeReplyButton();
    const toolbar =
      (replyBtn && replyBtn.closest('[role="toolbar"], div')) ||
      pane.querySelector('[role="toolbar"]') ||
      pane.querySelector('[role="heading"]')?.parentElement;

    if (!toolbar || !isElementVisible(toolbar)) {
      return;
    }

    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'oga-reading-btn';
    btn.setAttribute('data-oga-reply-btn', 'true');
    btn.setAttribute('data-oga-ui', 'true');
    btn.setAttribute('title', `按需生成回复（也可随时按 ${shortcutLabel} 呼出快捷面板，直接插入光标处）`);
    btn.innerHTML = `<span class="oga-reading-btn-icon" aria-hidden="true">✨</span>AI 回复 (${shortcutLabel})`;

    btn.addEventListener('click', (ev) => {
      ev.preventDefault();
      ev.stopPropagation();
      const snapshot = captureCurrentCaretSnapshot();
      void handleGenerateReply('', snapshot);
    });

    if (replyBtn && replyBtn.parentElement === toolbar) {
      toolbar.insertBefore(btn, replyBtn);
    } else {
      toolbar.appendChild(btn);
    }
  }

  function scheduleReadingButtonCheck() {
    clearTimeout(buttonTimer);
    buttonTimer = setTimeout(ensureReadingPaneButton, 350);
  }

  // ==================== 五、核心业务动作（生成回复 / 润色草稿 / 自定义指令） ====================

  async function copyFallbackToClipboard(plainText, html) {
    try {
      if (navigator.clipboard && typeof ClipboardItem !== 'undefined' && navigator.clipboard.write) {
        const item = new ClipboardItem({
          'text/html': new Blob([html], { type: 'text/html' }),
          'text/plain': new Blob([plainText], { type: 'text/plain' })
        });
        await navigator.clipboard.write([item]);
        return true;
      }
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(plainText);
        return true;
      }
    } catch (_) {
      return false;
    }
    return false;
  }

  /**
   * 基于当前打开的邮件按需生成回复（区分回复对象、正序还原多轮往来、匹配中英文模板），并直插光标处
   */
  async function handleGenerateReply(customInstruction, snapshotArg, forceLanguage) {
    const snapshot = snapshotArg || captureCurrentCaretSnapshot();

    // 若尚未打开编辑框，先尝试点击“回复”唤起写信框，以便直接读取真实的【收件人 To】胶囊与签名档状态
    let editor =
      snapshot && isComposeBodyEditor(snapshot.editor)
        ? snapshot.editor
        : findActiveComposeEditor();
    const usingCapturedEditor = Boolean(editor && snapshot && editor === snapshot.editor);

    if (!editor) {
      editor = await ensureComposeEditorOpen();
    }

    const emailContext = extractCurrentEmailThread(editor, forceLanguage);
    if (!emailContext.threadText && !emailContext.subject && !customInstruction) {
      showToast('未检测到已打开的邮件内容，请先点开一封邮件或输入写信指令。', 'info');
      return;
    }

    const targetWho =
      emailContext.threadAnalysis && emailContext.threadAnalysis.replyToRecipient
        ? `（回复给：${emailContext.threadAnalysis.replyToRecipient.slice(0, 28)}）`
        : '';
    showToast(`Gemini 正在撰写邮件正文${targetWho}...`, 'loading');

    try {
      const resp = await sendRuntimeMessage({
        type: 'GENERATE_REPLY',
        emailContext,
        customInstruction: customInstruction || ''
      });
      clearLoadingToast();

      if (!resp || !resp.ok || !resp.text) {
        showToast((resp && resp.error) || '生成回复失败，请检查模型配置。', 'error', 5000);
        return;
      }

      if (!isComposeBodyEditor(editor)) {
        editor = findActiveComposeEditor();
      }

      const resolvedLang = resp.targetLanguage || Formatter.detectTextLanguage(resp.text);
      const styleOpts = Formatter.detectEditorTypography(editor, currentConfig, resolvedLang);
      const html = Formatter.textToOutlookHtml(resp.text, styleOpts);

      if (!editor) {
        const copied = await copyFallbackToClipboard(Formatter.normalizeEmailText(resp.text), html);
        showToast(
          copied
            ? '未检测到打开的编辑框，已将规范排版后的正文复制到剪贴板！'
            : '未能自动打开回复框，请先点击“回复”后再按快捷键生成。',
          copied ? 'success' : 'error',
          4800
        );
        return;
      }

      const injectRes = Formatter.injectHtmlIntoEditor(editor, html, {
        mode: 'insert-at-caret',
        savedRange: usingCapturedEditor ? snapshot.range : null,
        caretBookmark: usingCapturedEditor ? snapshot.bookmark : null,
        styleOpts,
        addTrailingSpacer: true
      });
      if (!injectRes.ok) {
        showToast(injectRes.reason || '回填回复失败', 'error', 4500);
        return;
      }

      lastSavedRange = null;
      lastSavedBookmark = null;
      lastSelectedText = '';
      const langLabel = resolvedLang === 'en' ? '英文模板' : '中文模板';
      showToast(
        usingCapturedEditor && (snapshot.range || snapshot.bookmark)
          ? `已按${langLabel}规范生成并直接插入到光标位置`
          : `已按${langLabel}规范生成并填入回复草稿`,
        'success'
      );
    } catch (err) {
      clearLoadingToast();
      showToast(err && err.message ? err.message : '生成回复过程中发生异常', 'error', 5000);
    }
  }

  /**
   * 润色或按指令修订选中的草稿片段（若无选区则修订签名之前的草稿全文）
   */
  async function handlePolishDraft(customInstruction, fallbackSelectionText, snapshotArg, forceLanguage) {
    const snapshot = snapshotArg || captureCurrentCaretSnapshot();
    const editor =
      (snapshot && isComposeBodyEditor(snapshot.editor) && snapshot.editor) ||
      (isComposeBodyEditor(lastSavedEditor) && lastSavedEditor) ||
      findActiveComposeEditor();

    if (!editor) {
      showToast('请先打开并把光标放到回复或发件正文编辑框中。', 'info');
      return;
    }

    // 优先判断编辑区内是否有局部选中文本
    let useSelection = false;
    let draftText = '';
    let activeRange = null;
    let activeBookmark = null;

    if (
      snapshot &&
      snapshot.editor === editor &&
      snapshot.range &&
      !snapshot.range.collapsed &&
      editor.contains(snapshot.range.commonAncestorContainer)
    ) {
      const txt = (snapshot.selectedText || snapshot.range.toString() || '').trim();
      if (txt) {
        useSelection = true;
        draftText = txt;
        activeRange = snapshot.range.cloneRange();
        activeBookmark = snapshot.bookmark || null;
      }
    }

    if (!useSelection) {
      const sel = window.getSelection();
      if (sel && sel.rangeCount > 0 && !sel.isCollapsed) {
        const liveRange = sel.getRangeAt(0);
        if (editor.contains(liveRange.commonAncestorContainer)) {
          const txt = sel.toString().trim();
          if (txt) {
            useSelection = true;
            draftText = txt;
            activeRange = liveRange.cloneRange();
            activeBookmark = Formatter.captureCaretBookmark(editor, activeRange);
          }
        }
      }
    }

    if (
      !useSelection &&
      lastSavedRange &&
      !lastSavedRange.collapsed &&
      editor.contains(lastSavedRange.commonAncestorContainer)
    ) {
      const txt = (lastSelectedText || lastSavedRange.toString() || '').trim();
      if (txt) {
        useSelection = true;
        draftText = txt;
        activeRange = lastSavedRange.cloneRange();
        activeBookmark = lastSavedBookmark;
      }
    }

    if (!useSelection) {
      draftText = Formatter.extractDraftBeforeCutoff(editor);
      if (!draftText && fallbackSelectionText) {
        draftText = String(fallbackSelectionText).trim();
      }
    }

    if (!draftText) {
      showToast('当前草稿区为空，请先输入内容或点击“生成回复”。', 'info');
      return;
    }

    const emailContext = extractCurrentEmailThread(editor, forceLanguage);
    showToast(
      useSelection ? 'Gemini 正在润色您选中的草稿片段...' : 'Gemini 正在润色当前草稿全文...',
      'loading'
    );

    try {
      const resp = await sendRuntimeMessage({
        type: 'POLISH_DRAFT',
        draftText,
        emailContext,
        customInstruction: customInstruction || '',
        isPartialSelection: useSelection
      });
      clearLoadingToast();

      if (!resp || !resp.ok || !resp.text) {
        showToast((resp && resp.error) || '草稿润色失败，请检查模型配置。', 'error', 5000);
        return;
      }

      const resolvedLang = resp.targetLanguage || Formatter.detectTextLanguage(resp.text);
      const styleOpts = Formatter.detectEditorTypography(editor, currentConfig, resolvedLang);
      const html = Formatter.textToOutlookHtml(resp.text, styleOpts);
      const injectRes = Formatter.injectHtmlIntoEditor(editor, html, {
        mode: useSelection ? 'replace-selection' : 'replace-draft',
        savedRange: activeRange,
        caretBookmark: activeBookmark,
        styleOpts
      });

      if (!injectRes.ok) {
        showToast(injectRes.reason || '回填润色结果失败', 'error', 4500);
        return;
      }

      // 清理已消费的选区快照
      lastSavedRange = null;
      lastSavedBookmark = null;
      lastSelectedText = '';
      showToast(useSelection ? '已完成选中片段润色并直接替换' : '已完成草稿全文润色（已保留原签名/引用）', 'success');
    } catch (err) {
      clearLoadingToast();
      showToast(err && err.message ? err.message : '润色草稿过程中发生异常', 'error', 5000);
    }
  }

  // ==================== 六、快捷键呼出浮动指令面板（规避 Outlook 右键劫持） ====================

  /**
   * 将快照中的光标位置恢复到编辑区（关闭面板或取消时使用）
   */
  function restoreEditorCaretFromSnapshot(snapshot) {
    if (!snapshot || !isComposeBodyEditor(snapshot.editor)) {
      return;
    }
    const editor = snapshot.editor;
    try {
      editor.focus({ preventScroll: true });
    } catch (_) {
      editor.focus();
    }
    const sel = window.getSelection();
    if (!sel) {
      return;
    }
    let rangeToApply = null;
    if (
      snapshot.range &&
      snapshot.range.startContainer &&
      editor.contains(snapshot.range.startContainer) &&
      editor.contains(snapshot.range.endContainer)
    ) {
      rangeToApply = snapshot.range;
    } else if (snapshot.bookmark) {
      rangeToApply = Formatter.restoreCaretBookmark(editor, snapshot.bookmark);
    }
    if (rangeToApply) {
      sel.removeAllRanges();
      sel.addRange(rangeToApply);
    }
  }

  function closeAssistantPanel(restoreFocusToSnapshot = false, snapshot = null) {
    if (outsideClickHandler) {
      document.removeEventListener('mousedown', outsideClickHandler, true);
      outsideClickHandler = null;
    }
    if (promptBarEl && promptBarEl.isConnected) {
      promptBarEl.remove();
    }
    promptBarEl = null;
    if (restoreFocusToSnapshot && snapshot) {
      restoreEditorCaretFromSnapshot(snapshot);
    }
  }

  /**
   * 依据光标视口坐标定位浮动面板，自动避让屏幕边缘
   */
  function positionAssistantPanel(panel, caretRect) {
    const panelWidth = Math.min(400, window.innerWidth - 24);
    panel.style.width = `${panelWidth}px`;

    const measured = panel.getBoundingClientRect();
    const panelHeight = measured.height || 235;

    if (caretRect && (caretRect.width > 0 || caretRect.height > 0 || caretRect.top > 0 || caretRect.left > 0)) {
      let left = caretRect.left;
      let top = caretRect.bottom + 8;

      if (left + panelWidth > window.innerWidth - 12) {
        left = Math.max(12, window.innerWidth - panelWidth - 12);
      }
      if (left < 12) {
        left = 12;
      }
      if (top + panelHeight > window.innerHeight - 12) {
        const aboveTop = caretRect.top - panelHeight - 8;
        top = aboveTop >= 12 ? aboveTop : Math.max(12, window.innerHeight - panelHeight - 12);
      }

      panel.style.left = `${Math.round(left)}px`;
      panel.style.top = `${Math.round(top)}px`;
      panel.style.right = 'auto';
      panel.style.bottom = 'auto';
      return;
    }

    // 无打开的光标矩形时居中偏上显示
    const fallbackLeft = Math.max(12, Math.round((window.innerWidth - panelWidth) / 2));
    const fallbackTop = Math.max(64, Math.round(window.innerHeight * 0.2));
    panel.style.left = `${fallbackLeft}px`;
    panel.style.top = `${fallbackTop}px`;
    panel.style.right = 'auto';
    panel.style.bottom = 'auto';
  }

  function openAssistantPanel(snapshotArg) {
    const snapshot = snapshotArg || captureCurrentCaretSnapshot();
    closeAssistantPanel(false);

    const hasEditor = Boolean(snapshot.editor);
    const selectedLen = (snapshot.selectedText || '').trim().length;
    const shortcutLabel = currentConfig.shortcut || 'Alt+G';

    // 本地即时解析当前回复对象、轮次数与推荐语种（零网络请求）
    const previewCtx = extractCurrentEmailThread(snapshot.editor, null);
    const analysis = previewCtx.threadAnalysis;
    const autoDetectedLang = (analysis && analysis.detectedLanguage) || 'zh';
    let selectedLangMode =
      currentConfig.replyLanguageMode === 'zh' || currentConfig.replyLanguageMode === 'en'
        ? currentConfig.replyLanguageMode
        : 'auto';

    let targetBadgeText = '未检测到打开的编辑框：将自动点击“回复”并填入正文';
    if (selectedLen > 0) {
      targetBadgeText = `已锁定选中片段（${selectedLen} 字）：操作将直接替换选中文本`;
    } else if (hasEditor) {
      targetBadgeText = '已锁定当前光标位置：生成内容将直接插入光标处';
    }

    let recipientSummaryText = '';
    if (analysis && analysis.replyToRecipient) {
      const turnHint =
        analysis.turnCount > 1 ? ` · 共 ${analysis.turnCount} 封往来（已定位最新来信）` : '';
      recipientSummaryText = `回复给：${analysis.replyToRecipient.slice(0, 36)}${turnHint}`;
    } else if (analysis && analysis.turnCount > 1) {
      recipientSummaryText = `共识别 ${analysis.turnCount} 封往来邮件（已按时间排正序并锁定最新来信）`;
    }

    const panel = document.createElement('div');
    panel.className = 'oga-command-panel';
    panel.setAttribute('data-oga-ui', 'true');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', 'Gemini 邮件助手快捷面板');

    const autoLangTag = autoDetectedLang === 'en' ? '自动·EN' : '自动·中';
    panel.innerHTML = `
      <div class="oga-prompt-header">
        <div class="oga-prompt-title-wrap">
          <span class="oga-prompt-title">✦ Gemini 邮件助手</span>
          <span class="oga-shortcut-pill">${shortcutLabel}</span>
        </div>
        <div class="oga-lang-bar" role="group" aria-label="回复模板语言">
          <button type="button" class="oga-lang-pill" data-lang="auto">${autoLangTag}</button>
          <button type="button" class="oga-lang-pill" data-lang="zh">中文</button>
          <button type="button" class="oga-lang-pill" data-lang="en">English</button>
        </div>
        <button type="button" class="oga-prompt-close" aria-label="关闭">✕</button>
      </div>
      <div class="oga-command-target"></div>
      <div class="oga-recipient-line"></div>
      <div class="oga-quick-actions">
        <button type="button" class="oga-quick-btn oga-quick-btn-primary" data-quick="reply">✨ 生成回复（直插光标）</button>
        <button type="button" class="oga-quick-btn" data-quick="polish">✍️ 润色/修订草稿</button>
      </div>
      <textarea class="oga-prompt-input" rows="2" placeholder="输入补充要求（可选）：如“婉拒周三会议，建议改到周五下午”或“Reply politely in English”..."></textarea>
      <div class="oga-prompt-footer">
        <span class="oga-prompt-hotkey-hint">Enter 生成并直插 · Ctrl+Enter 润色 · Esc 返回</span>
        <div class="oga-prompt-actions">
          <button type="button" class="oga-btn-secondary" data-mode="polish">按指令润色</button>
          <button type="button" class="oga-btn-primary" data-mode="reply">按指令生成</button>
        </div>
      </div>
    `;

    const targetEl = panel.querySelector('.oga-command-target');
    targetEl.textContent = targetBadgeText;

    const recipientEl = panel.querySelector('.oga-recipient-line');
    if (recipientSummaryText) {
      recipientEl.textContent = recipientSummaryText;
    } else {
      recipientEl.style.display = 'none';
    }

    const langPills = Array.from(panel.querySelectorAll('.oga-lang-pill'));
    const refreshLangPills = () => {
      for (const pill of langPills) {
        pill.classList.toggle('active', pill.dataset.lang === selectedLangMode);
      }
    };
    refreshLangPills();
    for (const pill of langPills) {
      pill.addEventListener('click', () => {
        selectedLangMode = pill.dataset.lang || 'auto';
        refreshLangPills();
      });
    }

    document.body.appendChild(panel);
    promptBarEl = panel;
    positionAssistantPanel(panel, snapshot.caretRect);

    const inputEl = panel.querySelector('.oga-prompt-input');
    const closeBtn = panel.querySelector('.oga-prompt-close');
    const quickReplyBtn = panel.querySelector('[data-quick="reply"]');
    const quickPolishBtn = panel.querySelector('[data-quick="polish"]');
    const polishBtn = panel.querySelector('[data-mode="polish"]');
    const replyBtn = panel.querySelector('[data-mode="reply"]');

    const runAction = (mode, useInstruction) => {
      const instruction = useInstruction ? (inputEl.value || '').trim() : '';
      if (useInstruction && !instruction) {
        inputEl.focus();
        return;
      }
      const forceLanguage = selectedLangMode === 'zh' || selectedLangMode === 'en' ? selectedLangMode : null;
      closeAssistantPanel(false);
      if (mode === 'polish') {
        void handlePolishDraft(instruction, snapshot.selectedText || '', snapshot, forceLanguage);
      } else {
        void handleGenerateReply(instruction, snapshot, forceLanguage);
      }
    };

    closeBtn.addEventListener('click', () => closeAssistantPanel(true, snapshot));
    quickReplyBtn.addEventListener('click', () => runAction('reply', false));
    quickPolishBtn.addEventListener('click', () => runAction('polish', false));
    replyBtn.addEventListener('click', () => runAction('reply', true));
    polishBtn.addEventListener('click', () => runAction('polish', true));

    inputEl.addEventListener('keydown', (ev) => {
      if (ev.key === 'Escape') {
        ev.preventDefault();
        ev.stopPropagation();
        closeAssistantPanel(true, snapshot);
      } else if (ev.key === 'Enter' && (ev.ctrlKey || ev.metaKey)) {
        ev.preventDefault();
        ev.stopPropagation();
        runAction('polish', Boolean((inputEl.value || '').trim()));
      } else if (ev.key === 'Enter' && !ev.shiftKey) {
        ev.preventDefault();
        ev.stopPropagation();
        runAction('reply', Boolean((inputEl.value || '').trim()));
      }
    });

    outsideClickHandler = (ev) => {
      if (promptBarEl && !promptBarEl.contains(ev.target)) {
        closeAssistantPanel(false);
      }
    };
    setTimeout(() => {
      if (promptBarEl) {
        document.addEventListener('mousedown', outsideClickHandler, true);
      }
    }, 0);

    setTimeout(() => inputEl.focus(), 15);
  }

  function toggleAssistantPanel() {
    const now = Date.now();
    if (now - lastToggleTs < 300) {
      return;
    }
    lastToggleTs = now;

    if (promptBarEl && promptBarEl.isConnected) {
      closeAssistantPanel(true, null);
      return;
    }
    const snapshot = captureCurrentCaretSnapshot();
    openAssistantPanel(snapshot);
  }

  /**
   * 匹配用户设置的快捷键（基于 event.code，不受输入法或 Alt 组合特殊字符影响）
   */
  function matchesShortcut(ev, shortcutStr) {
    const parts = String(shortcutStr || 'Alt+G')
      .split('+')
      .map((s) => s.trim())
      .filter(Boolean);
    if (parts.length === 0) {
      return false;
    }

    let wantAlt = false;
    let wantCtrl = false;
    let wantShift = false;
    let wantMeta = false;
    let mainKey = '';

    for (const part of parts) {
      const low = part.toLowerCase();
      if (low === 'alt' || low === 'option') {
        wantAlt = true;
      } else if (low === 'ctrl' || low === 'control') {
        wantCtrl = true;
      } else if (low === 'shift') {
        wantShift = true;
      } else if (low === 'meta' || low === 'cmd' || low === 'command') {
        wantMeta = true;
      } else {
        mainKey = part.toUpperCase();
      }
    }

    if (!mainKey) {
      return false;
    }
    if (
      ev.altKey !== wantAlt ||
      ev.ctrlKey !== wantCtrl ||
      ev.shiftKey !== wantShift ||
      ev.metaKey !== wantMeta
    ) {
      return false;
    }

    if (/^[A-Z]$/.test(mainKey)) {
      return ev.code === `Key${mainKey}` || String(ev.key || '').toUpperCase() === mainKey;
    }
    return String(ev.key || '').toUpperCase() === mainKey || String(ev.code || '').toUpperCase() === mainKey;
  }

  // 捕获阶段监听页面快捷键，确保在 Outlook 热键之前触发
  window.addEventListener(
    'keydown',
    (ev) => {
      if (ev.repeat) {
        return;
      }
      const targetShortcut = currentConfig.shortcut || 'Alt+G';
      if (matchesShortcut(ev, targetShortcut)) {
        ev.preventDefault();
        ev.stopPropagation();
        toggleAssistantPanel();
      }
    },
    true
  );

  // ==================== 七、后台通信、配置同步与 DOM 监听 ====================

  chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
    if (!message || typeof message !== 'object') {
      return false;
    }

    if (message.type === 'OGA_OPEN_ASSISTANT') {
      toggleAssistantPanel();
      sendResponse({ ok: true });
      return false;
    }

    if (message.type === 'OGA_PRELOAD_SCAN') {
      void preloadBelowFoldEmails({ manual: true, maxItems: message.maxItems || 80 });
      sendResponse({ ok: true });
      return false;
    }

    if (message.type === 'OGA_CLEAR_SCAN_CACHE') {
      clearScanCachesAndRescan();
      showToast('已清空列表扫描缓存并重新识别', 'info', 2500);
      sendResponse({ ok: true });
      return false;
    }

    if (message.type !== 'OGA_CONTEXT_ACTION') {
      return false;
    }

    const snapshot = captureCurrentCaretSnapshot();
    if (message.action === 'oga-generate-reply') {
      void handleGenerateReply('', snapshot);
    } else if (message.action === 'oga-polish-draft') {
      void handlePolishDraft('', message.selectionText || '', snapshot);
    } else if (message.action === 'oga-custom-reply') {
      openAssistantPanel(snapshot);
    }

    sendResponse({ ok: true });
    return false;
  });

  chrome.storage.onChanged.addListener((changes, areaName) => {
    if (areaName !== 'local' || !changes.ogaConfig) {
      return;
    }
    const nextCfg = changes.ogaConfig.newValue || {};
    const prevAuto = currentConfig.autoScanEnabled;
    const prevUnreadOnly = currentConfig.scanUnreadOnly;
    const prevShortcut = currentConfig.shortcut;
    const prevSig = activeScanConfigSig || computeScanConfigSignature(currentConfig);
    currentConfig = { ...currentConfig, ...nextCfg };
    const nextSig = computeScanConfigSignature(currentConfig);

    if (prevShortcut !== currentConfig.shortcut) {
      const existingBtn = document.querySelector('[data-oga-reply-btn="true"]');
      if (existingBtn) {
        const sc = currentConfig.shortcut || 'Alt+G';
        existingBtn.innerHTML = `<span class="oga-reading-btn-icon" aria-hidden="true">✨</span>AI 回复 (${sc})`;
        existingBtn.setAttribute('title', `按需生成回复（也可随时按 ${sc} 呼出快捷面板，直接插入光标处）`);
      }
    }

    if (prevSig !== nextSig) {
      clearScanCachesAndRescan();
      return;
    }

    if (!currentConfig.autoScanEnabled) {
      clearAllBadges();
      showToast('已关闭邮件列表自动扫描', 'info', 2200);
    } else if (!prevAuto || prevUnreadOnly !== currentConfig.scanUnreadOnly) {
      clearAllBadges();
      scheduleListScan(160);
    }
  });

  /**
   * 主 DOM 变化监听器：
   * - 当列表区域发生新增/重绘时：0ms 应用缓存/本地标签，同时 180ms 防抖触发大模型扫描
   * - 当阅读区打开新邮件时检查并放置低调按需回复按钮（绝不自动调用 API 生成回复）
   */
  const rootObserver = new MutationObserver((mutations) => {
    let touchesExtensionOnly = true;
    for (const m of mutations) {
      const targetEl = m.target && m.target.nodeType === 1 ? m.target : m.target?.parentElement;
      if (
        !targetEl ||
        !targetEl.closest(
          '.oga-toast-container, .oga-tooltip, .oga-prompt-bar, .oga-command-panel, [data-oga-badge="true"], [data-oga-ui="true"]'
        )
      ) {
        touchesExtensionOnly = false;
        break;
      }
    }
    if (touchesExtensionOnly) {
      return;
    }

    if (currentConfig.autoScanEnabled) {
      applyCachedAndLocalBadgesToMountedRows();
      scheduleListScan(180);
    }
    scheduleReadingButtonCheck();
  });

  async function init() {
    try {
      const resp = await sendRuntimeMessage({ type: 'GET_CONFIG' });
      if (resp && resp.ok && resp.config) {
        currentConfig = { ...currentConfig, ...resp.config };
      }
    } catch (err) {
      console.warn('[OGA] 读取初始配置失败，使用默认设置:', err);
    }

    await loadPersistentScanCache();

    rootObserver.observe(document.body, {
      childList: true,
      subtree: true
    });

    if (currentConfig.autoScanEnabled) {
      applyCachedAndLocalBadgesToMountedRows();
      scheduleListScan(200);
    }
    scheduleReadingButtonCheck();
  }

  if (document.body) {
    void init();
  } else {
    window.addEventListener('DOMContentLoaded', () => void init(), { once: true });
  }
})();
