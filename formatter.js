/**
 * formatter.js
 * Outlook 网页版富文本排版与安全注入模块：
 * 1. 清理模型可能残留的 Markdown 语法与多余空行
 * 2. 转换为 Outlook (RoosterJS) 原生兼容的扁平 <div> / <div><br></div> 结构
 * 3. 统一注入字体、字号与行高（不硬编码文字颜色，自动兼容浅色/深色模式）
 * 4. 保护已有邮件签名（#Signature）与原邮件引用区（#divRplyFwdMsg），避免误删
 */
(function (root) {
  'use strict';

  const DEFAULT_TYPOGRAPHY = {
    fontFamily: "Aptos, 'Microsoft YaHei', 'Segoe UI', Calibri, Arial, sans-serif",
    fontSize: '11pt',
    lineHeight: '1.6'
  };

  const DEFAULT_EN_TYPOGRAPHY = {
    fontFamily: "Aptos, Calibri, 'Segoe UI', Arial, sans-serif",
    fontSize: '11pt',
    lineHeight: '1.5'
  };

  /**
   * 轻量判定生成文本语种（'zh' | 'en'），用于自动匹配中英文各自排版规范
   */
  function detectTextLanguage(text) {
    const cleaned = String(text || '')
      .replace(/https?:\/\/\S+/gi, ' ')
      .replace(/\S+@\S+\.\S+/g, ' ');
    const cjk = (cleaned.match(/[\u4e00-\u9fff]/g) || []).length;
    const latin = (cleaned.match(/[A-Za-z]{2,}/g) || []).length;
    if (cjk >= 4 && cjk >= latin * 0.2) {
      return 'zh';
    }
    if (latin >= 3 && cjk < 4) {
      return 'en';
    }
    return cjk >= latin ? 'zh' : 'en';
  }

  /**
   * 清洗 CSS style 属性值，避免双引号或分号破坏 HTML 属性结构
   */
  function sanitizeStyleValue(value, fallback) {
    const raw = String(value || '').trim();
    if (!raw) {
      return fallback;
    }
    return raw.replace(/"/g, "'").replace(/[;<>]/g, '').trim() || fallback;
  }

  /**
   * 规范化纯文本：统一换行、剥离意外的 Markdown 标记并整理段落间距
   */
  function normalizeEmailText(rawText) {
    let text = String(rawText || '').replace(/\r\n?/g, '\n');

    // 剥离模型偶尔包裹整段回复的外层代码块围栏
    text = text.replace(/^\s*```(?:[a-zA-Z0-9_-]+)?\s*\n([\s\S]*?)\n```\s*$/g, '$1');

    const lines = text.split('\n').map((line) => {
      let cleaned = line.replace(/[ \t]+$/g, '');

      // 剥离 Markdown 标题前缀（如 ## 标题）
      cleaned = cleaned.replace(/^\s{0,3}#{1,6}\s+/, '');

      // 将 Markdown 无序列表符号（- item / * item）转为邮件通用圆点，保留前置缩进
      cleaned = cleaned.replace(/^(\s*)[-*]\s+/, '$1• ');

      // 去除成对的粗体/斜体/行内代码符号（保留内部文本）
      cleaned = cleaned.replace(/\*\*([^*\n]+)\*\*/g, '$1');
      cleaned = cleaned.replace(/__([^_\n]+)__/g, '$1');
      cleaned = cleaned.replace(/`([^`\n]+)`/g, '$1');

      return cleaned;
    });

    // 折叠连续 3 个及以上换行为单个空行（\n\n），保持段落整洁
    let joined = lines.join('\n').replace(/\n{3,}/g, '\n\n');

    // 去除首尾空白行
    joined = joined.replace(/^\n+|\n+$/g, '');

    // 若首行是标准中英文称呼行（如“刘老师您好：”或“Dear Prof. Li,”）且紧邻下一行非空正文，自动补齐空行
    const finalLines = joined.split('\n');
    if (finalLines.length >= 2 && finalLines[1].trim() !== '') {
      const firstLine = finalLines[0].trim();
      const isZhSalutation =
        /^(尊敬的.{1,24}|各位.{1,16}|.{1,18}(老师|教授|主任|院长|校长|同学|博士|先生|女士|同仁|同事)(您好|好)?)\s*[:：]$/.test(
          firstLine
        );
      const isEnSalutation = /^(Dear|Hi|Hello|Good\s+(morning|afternoon|evening))\s+[^,\n]{1,42},\s*$/i.test(
        firstLine
      );
      if (isZhSalutation || isEnSalutation) {
        finalLines.splice(1, 0, '');
        joined = finalLines.join('\n');
      }
    }

    return joined;
  }

  /**
   * 转义 HTML 特殊字符，并保留行首缩进与连续空格
   */
  function escapeHtml(str) {
    let escaped = String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');

    // 制表符转为 4 个不断行空格
    escaped = escaped.replace(/\t/g, '&nbsp;&nbsp;&nbsp;&nbsp;');

    // 保留行首空格缩进
    escaped = escaped.replace(/^ +/g, (spaces) => '&nbsp;'.repeat(spaces.length));

    // 将正文中的连续空格保留，避免被浏览器折叠
    escaped = escaped.replace(/ {2,}/g, (spaces) => ` ${'&nbsp;'.repeat(spaces.length - 1)}`);

    return escaped;
  }

  /**
   * 将规范化后的文本转换为 Outlook 富文本编辑器安全 HTML
   * 采用扁平兄弟 <div> 行块，每行显式绑定字体、字号和行高
   */
  function textToOutlookHtml(rawText, styleOpts) {
    const normalized = normalizeEmailText(rawText);
    if (!normalized) {
      return '';
    }

    const opts = styleOpts || {};
    const fontFamily = sanitizeStyleValue(opts.fontFamily, DEFAULT_TYPOGRAPHY.fontFamily);
    const fontSize = sanitizeStyleValue(opts.fontSize, DEFAULT_TYPOGRAPHY.fontSize);
    const lineHeight = sanitizeStyleValue(opts.lineHeight, DEFAULT_TYPOGRAPHY.lineHeight);

    // 不硬编码 color，确保 Outlook 浅色/深色主题及收件人端正常继承颜色
    const lineStyle = `font-family: ${fontFamily}; font-size: ${fontSize}; line-height: ${lineHeight}; margin: 0; padding: 0;`;

    return normalized
      .split('\n')
      .map((line) => {
        if (!line.trim()) {
          return `<div style="${lineStyle}"><br></div>`;
        }
        return `<div style="${lineStyle}">${escapeHtml(line)}</div>`;
      })
      .join('');
  }

  /**
   * 构造与当前排版一致的空行占位 HTML
   */
  function createSpacerDivHtml(styleOpts) {
    const opts = styleOpts || {};
    const fontFamily = sanitizeStyleValue(opts.fontFamily, DEFAULT_TYPOGRAPHY.fontFamily);
    const fontSize = sanitizeStyleValue(opts.fontSize, DEFAULT_TYPOGRAPHY.fontSize);
    const lineHeight = sanitizeStyleValue(opts.lineHeight, DEFAULT_TYPOGRAPHY.lineHeight);
    return `<div style="font-family: ${fontFamily}; font-size: ${fontSize}; line-height: ${lineHeight}; margin: 0; padding: 0;"><br></div>`;
  }

  /**
   * 检测或合并编辑器的字体排版设置（支持按中文 'zh' / 英文 'en' 选用对应字体与行高）
   */
  function detectEditorTypography(editor, config, lang) {
    const cfg = config || {};
    const targetLang = lang === 'en' ? 'en' : lang === 'zh' ? 'zh' : null;
    const baseDefault = targetLang === 'en' ? DEFAULT_EN_TYPOGRAPHY : DEFAULT_TYPOGRAPHY;
    const subCfg =
      targetLang === 'en' && cfg.enConfig
        ? cfg.enConfig
        : targetLang === 'zh' && cfg.zhConfig
          ? cfg.zhConfig
          : null;

    let fontFamily = (subCfg && subCfg.fontFamily) || cfg.fontFamily || baseDefault.fontFamily;
    let fontSize = (subCfg && subCfg.fontSize) || cfg.fontSize || baseDefault.fontSize;
    const lineHeight = (subCfg && subCfg.lineHeight) || cfg.lineHeight || baseDefault.lineHeight;

    if (fontFamily === 'inherit' && editor && typeof root.getComputedStyle === 'function') {
      try {
        const cs = root.getComputedStyle(editor);
        fontFamily = cs.fontFamily || baseDefault.fontFamily;
        if (cs.fontSize) {
          fontSize = cs.fontSize;
        }
      } catch (_) {
        fontFamily = baseDefault.fontFamily;
      }
    }

    return {
      fontFamily: sanitizeStyleValue(fontFamily, baseDefault.fontFamily),
      fontSize: sanitizeStyleValue(fontSize, baseDefault.fontSize),
      lineHeight: sanitizeStyleValue(lineHeight, baseDefault.lineHeight)
    };
  }

  /**
   * 检测当前编辑器中是否已经包含固定邮件签名档（用于避免 AI 重复生成冗余落款）
   */
  function hasEditorSignatureBlock(editor) {
    if (!editor) {
      return false;
    }
    if (
      typeof editor.querySelector === 'function' &&
      editor.querySelector('#Signature, [id*="Signature" i]')
    ) {
      return true;
    }
    const children = editor.childNodes || [];
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i];
      if (!child || child.nodeType !== 1) {
        continue;
      }
      if (child.id === 'divRplyFwdMsg' || child.id === 'appendonsend') {
        break;
      }
      const txt = String(child.textContent || '').trim();
      if (/^[-_—–=]{6,}$/.test(txt)) {
        return true;
      }
    }
    return false;
  }

  /**
   * 判断一个节点是否属于 Outlook 的签名或历史引用边界
   */
  function isBoundaryElement(node) {
    if (!node || node.nodeType !== 1) {
      return false;
    }
    const id = String(node.id || '');
    const tag = String(node.tagName || '').toUpperCase();
    if (
      id === 'Signature' ||
      id === 'divRplyFwdMsg' ||
      id === 'appendonsend' ||
      /signature/i.test(id)
    ) {
      return true;
    }
    if (tag === 'HR') {
      return true;
    }
    if (tag === 'BLOCKQUOTE' && String(node.getAttribute('type') || '').toLowerCase() === 'cite') {
      return true;
    }
    if (typeof node.querySelector === 'function') {
      if (node.querySelector('#Signature, [id*="Signature" i], #divRplyFwdMsg, #appendonsend')) {
        return true;
      }
    }
    const text = String(node.textContent || '').trim();
    if (
      text.length > 0 &&
      text.length < 180 &&
      /(^[-_—–=]{6,}$|^[-_]{3,}\s*(Original Message|原始邮件|转发的邮件)\s*[-_]{3,}|^From:\s+.*\nSent:|^发件人:\s+)/i.test(text)
    ) {
      return true;
    }
    return false;
  }

  /**
   * 查找编辑器内签名/引用区在顶层的起始边界节点，用于防止覆盖签名或原邮件
   */
  function findDraftCutoffNode(editor) {
    if (!editor || !editor.childNodes) {
      return null;
    }
    const children = editor.childNodes;
    for (let i = 0; i < children.length; i += 1) {
      if (isBoundaryElement(children[i])) {
        return children[i];
      }
    }
    return null;
  }

  /**
   * 提取编辑器中位于签名/引用边界之前的用户草稿纯文本
   */
  function extractDraftBeforeCutoff(editor) {
    if (!editor) {
      return '';
    }
    const cutoff = findDraftCutoffNode(editor);
    const parts = [];
    const children = editor.childNodes;
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i];
      if (cutoff && child === cutoff) {
        break;
      }
      const txt =
        child.nodeType === 1 && typeof child.innerText === 'string'
          ? child.innerText
          : child.textContent || '';
      parts.push(txt.replace(/\u200B/g, ''));
    }
    return parts.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  }

  /**
   * 判断节点是否为空白占位块（如 Outlook 初始化空编辑器时的 <div><br></div>）
   */
  function isEmptyBlockNode(node) {
    if (!node) {
      return false;
    }
    if (node.nodeType === 3) {
      return !String(node.textContent || '').replace(/[\s\u200B\u00A0]/g, '');
    }
    if (node.nodeType !== 1) {
      return false;
    }
    const text = String(node.textContent || '').replace(/[\s\u200B\u00A0]/g, '');
    if (text.length > 0) {
      return false;
    }
    if (typeof node.querySelector === 'function' && node.querySelector('img, table, hr')) {
      return false;
    }
    return true;
  }

  /**
   * 获取 HTML 对应的纯文本摘要，用于校验 execCommand 是否生效
   */
  function extractPlainPreview(html) {
    if (!root.document) {
      return '';
    }
    const probe = root.document.createElement('div');
    probe.innerHTML = html;
    return String(probe.textContent || '')
      .replace(/\s+/g, ' ')
      .trim()
      .slice(0, 24);
  }

  /**
   * 计算编辑区内某 DOM 位置（container, offset）对应的纯文本字符偏移量
   */
  function computeCharacterOffset(rootEl, targetContainer, targetOffset) {
    if (!rootEl || !targetContainer) {
      return null;
    }
    let total = 0;
    let found = null;

    function walk(node) {
      if (found !== null) {
        return;
      }
      if (node.nodeType === 3) {
        const len = String(node.nodeValue || '').length;
        if (node === targetContainer) {
          found = total + Math.max(0, Math.min(targetOffset, len));
          return;
        }
        total += len;
        return;
      }
      const children = node.childNodes || [];
      if (node === targetContainer && targetOffset <= 0) {
        found = total;
        return;
      }
      for (let i = 0; i < children.length; i += 1) {
        if (node === targetContainer && i === targetOffset) {
          found = total;
          return;
        }
        walk(children[i]);
        if (found !== null) {
          return;
        }
      }
      if (node === targetContainer) {
        found = total;
      }
    }

    walk(rootEl);
    return found;
  }

  /**
   * 捕获编辑区内的光标/选区字符书签，防止浮动面板接管焦点后原 Range 失效
   */
  function captureCaretBookmark(editor, range) {
    if (!editor || !range) {
      return null;
    }
    if (
      typeof editor.contains === 'function' &&
      (!editor.contains(range.startContainer) || !editor.contains(range.endContainer))
    ) {
      return null;
    }
    const startOffset = computeCharacterOffset(editor, range.startContainer, range.startOffset);
    const endOffset = computeCharacterOffset(editor, range.endContainer, range.endOffset);
    if (startOffset === null || endOffset === null) {
      return null;
    }
    return { startOffset, endOffset };
  }

  /**
   * 根据字符偏移量书签在编辑区内重建 Range
   */
  function restoreCaretBookmark(editor, bookmark) {
    if (!editor || !bookmark || typeof bookmark.startOffset !== 'number') {
      return null;
    }
    const doc = editor.ownerDocument || root.document;
    if (!doc || typeof doc.createRange !== 'function') {
      return null;
    }

    const startTarget = Math.max(0, bookmark.startOffset);
    const endTarget = Math.max(startTarget, typeof bookmark.endOffset === 'number' ? bookmark.endOffset : startTarget);

    let total = 0;
    let startPos = null;
    let endPos = null;
    let lastTextNode = null;

    function walkText(node) {
      if (node.nodeType === 3) {
        const len = String(node.nodeValue || '').length;
        lastTextNode = node;
        if (!startPos && total + len >= startTarget) {
          startPos = { node, offset: startTarget - total };
        }
        if (!endPos && total + len >= endTarget) {
          endPos = { node, offset: endTarget - total };
        }
        total += len;
        return;
      }
      const children = node.childNodes || [];
      for (let i = 0; i < children.length; i += 1) {
        walkText(children[i]);
        if (startPos && endPos) {
          return;
        }
      }
    }

    walkText(editor);

    const cutoff = findDraftCutoffNode(editor);
    const isInsideCutoff = (node) =>
      Boolean(
        cutoff &&
          node &&
          (node === cutoff || (typeof cutoff.contains === 'function' && cutoff.contains(node)))
      );

    const range = doc.createRange();
    if (startPos && endPos) {
      if (startTarget === 0 && endTarget === 0 && isInsideCutoff(startPos.node)) {
        range.setStart(editor, 0);
        range.collapse(true);
        return range;
      }
      range.setStart(startPos.node, startPos.offset);
      range.setEnd(endPos.node, endPos.offset);
      return range;
    }
    if (lastTextNode) {
      const len = String(lastTextNode.nodeValue || '').length;
      range.setStart(lastTextNode, len);
      range.setEnd(lastTextNode, len);
      return range;
    }
    range.setStart(editor, 0);
    range.collapse(true);
    return range;
  }

  /**
   * 将生成的 HTML 安全注入 Outlook 富文本编辑区，并主动触发 input 事件同步内部状态
   */
  function injectHtmlIntoEditor(editor, html, options) {
    if (!editor || !root.document) {
      return { ok: false, reason: '未找到可用的邮件编辑区' };
    }
    const opts = options || {};
    const mode = opts.mode || 'insert-at-caret';
    const doc = editor.ownerDocument || root.document;
    const win = doc.defaultView || root;
    const sel = typeof win.getSelection === 'function' ? win.getSelection() : null;

    if (!sel) {
      return { ok: false, reason: '浏览器环境不支持 Selection API' };
    }

    try {
      editor.focus({ preventScroll: true });
    } catch (_) {
      editor.focus();
    }

    const cutoff = findDraftCutoffNode(editor);
    let range = doc.createRange();
    let finalHtml = String(html || '');

    const hasValidSavedRange = Boolean(
      opts.savedRange &&
        opts.savedRange.startContainer &&
        opts.savedRange.endContainer &&
        editor.contains(opts.savedRange.startContainer) &&
        editor.contains(opts.savedRange.endContainer)
    );

    if (mode === 'replace-selection') {
      if (hasValidSavedRange && !opts.savedRange.collapsed) {
        range.setStart(opts.savedRange.startContainer, opts.savedRange.startOffset);
        range.setEnd(opts.savedRange.endContainer, opts.savedRange.endOffset);
      } else {
        const restored = opts.caretBookmark ? restoreCaretBookmark(editor, opts.caretBookmark) : null;
        if (restored && !restored.collapsed) {
          range = restored;
        } else {
          range.setStart(editor, 0);
          if (cutoff) {
            range.setEndBefore(cutoff);
          } else {
            range.selectNodeContents(editor);
          }
        }
      }
    } else if (mode === 'replace-draft') {
      // 替换签名/引用之前的全部草稿内容
      range.setStart(editor, 0);
      if (cutoff) {
        range.setEndBefore(cutoff);
      } else {
        range.selectNodeContents(editor);
      }
    } else if (hasValidSavedRange) {
      // insert-at-caret / insert-reply：优先直接插入或替换用户当前光标/选区位置
      range.setStart(opts.savedRange.startContainer, opts.savedRange.startOffset);
      range.setEnd(opts.savedRange.endContainer, opts.savedRange.endOffset);
    } else {
      const restored = opts.caretBookmark ? restoreCaretBookmark(editor, opts.caretBookmark) : null;
      if (restored) {
        range = restored;
      } else {
        // 未捕获到光标位置时（如自动点击“回复”新建的编辑器），插在编辑区顶部并保护签名
        range.setStart(editor, 0);
        if (cutoff) {
          const beforeNodes = [];
          for (let i = 0; i < editor.childNodes.length; i += 1) {
            if (editor.childNodes[i] === cutoff) {
              break;
            }
            beforeNodes.push(editor.childNodes[i]);
          }
          if (beforeNodes.length > 0 && beforeNodes.every(isEmptyBlockNode)) {
            range.setEndBefore(cutoff);
          } else {
            range.collapse(true);
          }
          if (opts.addTrailingSpacer !== false) {
            finalHtml += createSpacerDivHtml(opts.styleOpts);
          }
        } else if (editor.childNodes.length > 0 && Array.from(editor.childNodes).every(isEmptyBlockNode)) {
          range.selectNodeContents(editor);
        } else {
          range.collapse(true);
        }
      }
    }

    sel.removeAllRanges();
    sel.addRange(range);

    const previewToken = extractPlainPreview(html);
    let inserted = false;

    // 优先使用 execCommand('insertHTML')，保留原生撤销栈并兼容 RoosterJS 状态监听
    try {
      if (typeof doc.execCommand === 'function') {
        const cmdOk = doc.execCommand('insertHTML', false, finalHtml);
        if (cmdOk) {
          const currentPlain = String(editor.textContent || '').replace(/\s+/g, ' ').trim();
          if (!previewToken || currentPlain.includes(previewToken)) {
            inserted = true;
          }
        }
      }
    } catch (_) {
      inserted = false;
    }

    // 回退方案：使用 Range.createContextualFragment 直接操作 DOM
    if (!inserted) {
      const freshRange = sel.rangeCount > 0 ? sel.getRangeAt(0) : range;
      freshRange.deleteContents();
      const fragment = freshRange.createContextualFragment(finalHtml);
      const lastInserted = fragment.lastChild;
      freshRange.insertNode(fragment);

      if (lastInserted) {
        const afterRange = doc.createRange();
        afterRange.setStartAfter(lastInserted);
        afterRange.collapse(true);
        sel.removeAllRanges();
        sel.addRange(afterRange);
      }
    }

    // 主动派发 input / change 事件，确保 React / RoosterJS 同步草稿状态与发送按钮
    try {
      editor.dispatchEvent(
        new win.InputEvent('input', {
          bubbles: true,
          cancelable: false,
          inputType: 'insertFromPaste'
        })
      );
    } catch (_) {
      editor.dispatchEvent(new win.Event('input', { bubbles: true }));
    }
    editor.dispatchEvent(new win.Event('change', { bubbles: true }));

    return { ok: true };
  }

  const exported = {
    DEFAULT_TYPOGRAPHY,
    DEFAULT_EN_TYPOGRAPHY,
    detectTextLanguage,
    sanitizeStyleValue,
    normalizeEmailText,
    escapeHtml,
    textToOutlookHtml,
    createSpacerDivHtml,
    detectEditorTypography,
    hasEditorSignatureBlock,
    findDraftCutoffNode,
    extractDraftBeforeCutoff,
    captureCaretBookmark,
    restoreCaretBookmark,
    injectHtmlIntoEditor
  };

  root.OutlookGeminiFormatter = exported;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  }
})(typeof globalThis !== 'undefined' ? globalThis : self);
