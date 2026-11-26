/**
 * thread-parser.js
 * 邮件往来线程结构化解析、时间正序重排（兼容最新在顶/最新在底/底部回复/嵌套引用）与回复对象识别模块。
 * 同时提供中英文语种检测，兼容 Content Script、Service Worker (importScripts) 与 Node.js 测试环境。
 */
(function (root) {
  'use strict';

  const MONTH_MAP = {
    jan: 0, january: 0,
    feb: 1, february: 1,
    mar: 2, march: 2,
    apr: 3, april: 3,
    may: 4,
    jun: 5, june: 5,
    jul: 6, july: 6,
    aug: 7, august: 7,
    sep: 8, sept: 8, september: 8,
    oct: 9, october: 9,
    nov: 10, november: 10,
    dec: 11, december: 11
  };

  /**
   * 检测文本主要语种（剥离邮箱地址与链接后统计汉字与英文词比例）
   * @returns {'zh' | 'en'}
   */
  function detectLanguage(text) {
    const cleaned = String(text || '')
      .replace(/https?:\/\/\S+/gi, ' ')
      .replace(/\S+@\S+\.\S+/g, ' ');

    const cjkMatches = cleaned.match(/[\u4e00-\u9fff]/g);
    const cjkCount = cjkMatches ? cjkMatches.length : 0;

    const latinMatches = cleaned.match(/[A-Za-z]{2,}/g);
    const latinWords = latinMatches ? latinMatches.length : 0;

    if (cjkCount === 0 && latinWords === 0) {
      return 'zh';
    }
    if (cjkCount >= 4 && cjkCount >= latinWords * 0.2) {
      return 'zh';
    }
    if (latinWords >= 3 && cjkCount < 4) {
      return 'en';
    }
    return cjkCount >= latinWords ? 'zh' : 'en';
  }

  /**
   * 检测用户自定义指令中是否明确指定了输出语言
   * @returns {'zh' | 'en' | null}
   */
  function detectInstructionLanguageOverride(instruction) {
    const txt = String(instruction || '').trim();
    if (!txt) {
      return null;
    }
    if (/(用英[文语]|英文回复|英语回复|英文撰写|改用英文|\bin\s+english\b|\breply\s+in\s+english\b)/i.test(txt)) {
      return 'en';
    }
    if (/(用中文|中文回复|汉语回复|中文撰写|改用中文|\bin\s+chinese\b|\breply\s+in\s+chinese\b)/i.test(txt)) {
      return 'zh';
    }
    return null;
  }

  /**
   * 规范化 12 小时制小时数（处理 上午/下午/AM/PM）
   */
  function normalizeHour(hour, meridiem) {
    let h = Number(hour) || 0;
    const m = String(meridiem || '').trim().toLowerCase();
    if (!m) {
      return h;
    }
    if (m === 'pm' || m === '下午' || m === '晚上' || m === '傍晚') {
      if (h < 12) {
        h += 12;
      }
    } else if (m === 'am' || m === '上午' || m === '凌晨' || m === '早上') {
      if (h === 12) {
        h = 0;
      }
    } else if (m === '中午' && h < 11) {
      h += 12;
    }
    return h;
  }

  /**
   * 解析中英文邮件常见时间字符串为毫秒时间戳，失败返回 null
   */
  function parseFlexibleTimestamp(rawStr, nowMs) {
    const refNow = typeof nowMs === 'number' ? nowMs : Date.now();
    const refDate = new Date(refNow);
    let s = String(rawStr || '')
      .replace(/\u00A0/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
    if (!s) {
      return null;
    }

    // 去除常见星期前缀/中缀，降低干扰
    s = s
      .replace(/（?星期[一二三四五六日天]）?/g, ' ')
      .replace(/\(?周[一二三四五六日天]\)?/g, ' ')
      .replace(/\b(?:Mon|Tue|Tues|Wed|Thu|Thur|Thurs|Fri|Sat|Sun|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b,?\s*/gi, ' ')
      .replace(/\s+/g, ' ')
      .trim();

    // 1. 相对日期：今天 / 昨天 / 前天 / Today / Yesterday
    const relMatch = s.match(
      /^(?:.*?\b)?(今天|今日|昨天|昨日|前天|Today|Yesterday)\b[\s,]*?(上午|下午|晚上|凌晨|早上|中午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i
    );
    if (relMatch) {
      const word = relMatch[1].toLowerCase();
      let dayDelta = 0;
      if (word === '昨天' || word === '昨日' || word === 'yesterday') {
        dayDelta = -1;
      } else if (word === '前天') {
        dayDelta = -2;
      }
      const mer = relMatch[2] || relMatch[6] || '';
      const hh = normalizeHour(relMatch[3], mer);
      const mm = Number(relMatch[4]) || 0;
      const ss = Number(relMatch[5]) || 0;
      const d = new Date(refDate.getFullYear(), refDate.getMonth(), refDate.getDate() + dayDelta, hh, mm, ss);
      return d.getTime();
    }

    // 2. 中文完整日期：2026年11月25日 (下午) 14:30(:00)
    const zhFull = s.match(
      /(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日[^\d]*(上午|下午|晚上|凌晨|早上|中午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i
    );
    if (zhFull) {
      const mer = zhFull[4] || zhFull[8] || '';
      const d = new Date(
        Number(zhFull[1]),
        Number(zhFull[2]) - 1,
        Number(zhFull[3]),
        normalizeHour(zhFull[5], mer),
        Number(zhFull[6]) || 0,
        Number(zhFull[7]) || 0
      );
      return d.getTime();
    }

    // 3. 中文无年份日期：11月25日 14:30
    const zhShort = s.match(
      /(\d{1,2})\s*月\s*(\d{1,2})\s*日[^\d]*(上午|下午|晚上|凌晨|早上|中午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i
    );
    if (zhShort) {
      const mer = zhShort[3] || zhShort[7] || '';
      const d = new Date(
        refDate.getFullYear(),
        Number(zhShort[1]) - 1,
        Number(zhShort[2]),
        normalizeHour(zhShort[4], mer),
        Number(zhShort[5]) || 0,
        Number(zhShort[6]) || 0
      );
      return d.getTime();
    }

    // 4. YYYY-MM-DD 或 YYYY/MM/DD + 时间
    const ymd = s.match(
      /(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T\s,]+(上午|下午|晚上|凌晨|早上|中午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?/i
    );
    if (ymd) {
      const mer = ymd[4] || ymd[8] || '';
      const hh = ymd[5] != null ? normalizeHour(ymd[5], mer) : 0;
      const mm = Number(ymd[6]) || 0;
      const ss = Number(ymd[7]) || 0;
      const d = new Date(Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]), hh, mm, ss);
      return d.getTime();
    }

    // 5. 英文月份格式：Nov 25, 2026 (at) 2:30 PM 或 25 Nov 2026 14:30
    const enMdy = s.match(
      /\b([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})(?:[\s,]+(?:at\s+)?(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?/i
    );
    if (enMdy && MONTH_MAP[enMdy[1].toLowerCase()] !== undefined) {
      const month = MONTH_MAP[enMdy[1].toLowerCase()];
      const hh = enMdy[4] != null ? normalizeHour(enMdy[4], enMdy[7] || '') : 0;
      const d = new Date(Number(enMdy[3]), month, Number(enMdy[2]), hh, Number(enMdy[5]) || 0, Number(enMdy[6]) || 0);
      return d.getTime();
    }

    const enDmy = s.match(
      /\b(\d{1,2})\s+([A-Za-z]{3,9})\.?,?\s+(\d{4})(?:[\s,]+(?:at\s+)?(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?/i
    );
    if (enDmy && MONTH_MAP[enDmy[2].toLowerCase()] !== undefined) {
      const month = MONTH_MAP[enDmy[2].toLowerCase()];
      const hh = enDmy[4] != null ? normalizeHour(enDmy[4], enDmy[7] || '') : 0;
      const d = new Date(Number(enDmy[3]), month, Number(enDmy[1]), hh, Number(enDmy[5]) || 0, Number(enDmy[6]) || 0);
      return d.getTime();
    }

    // 6. 美式 MM/DD/YYYY HH:MM (AM/PM)
    const mdySlash = s.match(
      /\b(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[\s,]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?)?/i
    );
    if (mdySlash) {
      const m1 = Number(mdySlash[1]);
      const m2 = Number(mdySlash[2]);
      const month = m1 <= 12 ? m1 - 1 : m2 - 1;
      const day = m1 <= 12 ? m2 : m1;
      const hh = mdySlash[4] != null ? normalizeHour(mdySlash[4], mdySlash[7] || '') : 0;
      const d = new Date(Number(mdySlash[3]), month, day, hh, Number(mdySlash[5]) || 0, Number(mdySlash[6]) || 0);
      return d.getTime();
    }

    // 7. 仅当天时间 HH:MM (AM/PM)
    const timeOnly = s.match(/^(上午|下午|晚上|凌晨|早上|中午)?\s*(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?$/i);
    if (timeOnly) {
      const mer = timeOnly[1] || timeOnly[5] || '';
      const d = new Date(
        refDate.getFullYear(),
        refDate.getMonth(),
        refDate.getDate(),
        normalizeHour(timeOnly[2], mer),
        Number(timeOnly[3]) || 0,
        Number(timeOnly[4]) || 0
      );
      return d.getTime();
    }

    const fallbackParsed = Date.parse(s.replace(/\bat\s+/i, ' '));
    return Number.isNaN(fallbackParsed) ? null : fallbackParsed;
  }

  /**
   * 从联系人字符串中提取用于身份比对的邮箱与规范化姓名 token
   */
  function extractIdentityTokens(rawIdentity) {
    const raw = String(rawIdentity || '').trim();
    if (!raw) {
      return { emails: [], names: [] };
    }

    const emails = [];
    const emailRe = /([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})/g;
    let m;
    while ((m = emailRe.exec(raw)) !== null) {
      emails.push(m[1].toLowerCase());
    }

    const stripped = raw
      .replace(/<[^>]*>/g, ' ')
      .replace(/\([^)]*@[^)]*\)/g, ' ')
      .replace(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g, ' ')
      .replace(/["'“”‘’]/g, ' ');

    const names = stripped
      .split(/[;,；，|/]+/)
      .map((part) => part.replace(/\s+/g, ' ').trim().toLowerCase())
      .filter((part) => part.length >= 2 && !/^(from|to|cc|发件人|收件人|抄送|帐户管理器|account manager)$/i.test(part));

    return { emails, names };
  }

  /**
   * 判断两个身份描述是否指向同一人（优先比对邮箱，其次比对姓名包含关系）
   */
  function isSameIdentity(personStr, targetIdentityStr) {
    if (!personStr || !targetIdentityStr) {
      return false;
    }
    const a = extractIdentityTokens(personStr);
    const b = extractIdentityTokens(targetIdentityStr);

    for (const em of a.emails) {
      if (b.emails.includes(em)) {
        return true;
      }
    }

    for (const na of a.names) {
      for (const nb of b.names) {
        if (na === nb) {
          return true;
        }
        // 处理中英双语名如 "alice wang 王芳" 包含 "王芳" 或 "alice wang"
        if (na.length >= 2 && nb.length >= 2 && (na.includes(nb) || nb.includes(na))) {
          return true;
        }
      }
    }
    return false;
  }

  /**
   * 判断行是否为原始邮件分隔线（如 -----Original Message----- 或 -----原始邮件-----）
   */
  function isOriginalMessageDividerLine(line) {
    const t = String(line || '').trim();
    return (
      /^[-_=—]{3,}\s*(Original Message|原始邮件|转发的邮件|Forwarded message|回复消息)\s*[-_=—]{3,}$/i.test(t) ||
      /^_{12,}$/.test(t)
    );
  }

  /**
   * 尝试在 lines[startIdx] 识别块状邮件头（Outlook / Exchange / Foxmail 等多行头）
   * 必须同时具备“发件人/From”以及至少一项（时间/收件人/主题）才判定为真邮件头，杜绝误判正文
   */
  function tryParseBlockHeader(lines, startIdx) {
    let idx = startIdx;
    let hadDivider = false;

    if (idx < lines.length && isOriginalMessageDividerLine(lines[idx])) {
      hadDivider = true;
      idx += 1;
      while (idx < lines.length && !lines[idx].trim()) {
        idx += 1;
      }
    }

    const header = {
      sender: '',
      timeStr: '',
      to: '',
      cc: '',
      subject: ''
    };

    let matchedFields = 0;
    let cursor = idx;
    const maxScan = Math.min(lines.length, idx + 8);

    while (cursor < maxScan) {
      const rawLine = lines[cursor].replace(/^>+\s*/, '').trim();
      if (!rawLine) {
        if (matchedFields >= 2) {
          cursor += 1;
          break;
        }
        break;
      }

      const fieldMatch = rawLine.match(
        /^(From|Sent|Date|To|Cc|Subject|发件人|寄件者|发送时间|日期|时间|寄件日期|收件人|抄送|主题|主旨)\s*[:：]\s*(.*)$/i
      );
      if (!fieldMatch) {
        break;
      }

      const key = fieldMatch[1].toLowerCase();
      const val = fieldMatch[2].trim();
      matchedFields += 1;

      if (key === 'from' || key === '发件人' || key === '寄件者') {
        header.sender = val;
      } else if (key === 'sent' || key === 'date' || key === '发送时间' || key === '日期' || key === '时间' || key === '寄件日期') {
        header.timeStr = val;
      } else if (key === 'to' || key === '收件人') {
        header.to = val;
      } else if (key === 'cc' || key === '抄送') {
        header.cc = val;
      } else if (key === 'subject' || key === '主题' || key === '主旨') {
        header.subject = val;
      }

      cursor += 1;
    }

    const hasOtherKey = Boolean(header.timeStr || header.to || header.subject);
    if (header.sender && (hasOtherKey || hadDivider)) {
      return {
        header,
        nextLineIdx: cursor
      };
    }
    return null;
  }

  /**
   * 尝试识别单行/折行引用引导行（如 Gmail / Apple Mail 的 "On ..., X wrote:" / "在 ...，X 写道："）
   */
  function tryParseInlineAttribution(lines, startIdx) {
    const first = lines[startIdx].replace(/^>+\s*/, '').trim();
    if (!first || first.length > 240) {
      return null;
    }

    let combined = first;
    let consumed = 1;
    if (
      !/(:|：)$/.test(combined) &&
      startIdx + 1 < lines.length &&
      /(wrote|写[道到])\s*[:：]\s*$/i.test(lines[startIdx + 1].trim())
    ) {
      combined = `${first} ${lines[startIdx + 1].replace(/^>+\s*/, '').trim()}`;
      consumed = 2;
    }

    // 英文：On Wed, Nov 25, 2026 at 2:30 PM, Alice <a@b.com> wrote:
    const enMatch = combined.match(/^On\s+(.+),\s*([^,]+?)\s+wrote\s*:\s*$/i);
    if (enMatch) {
      return {
        header: {
          sender: enMatch[2].trim(),
          timeStr: enMatch[1].trim(),
          to: '',
          cc: '',
          subject: ''
        },
        nextLineIdx: startIdx + consumed
      };
    }

    // 中文：在 2026年11月25日 14:30，张三 <...> 写道：
    const zhMatch = combined.match(/^(?:在|于)\s*(.+?)[，,]\s*(.+?)\s*写[道到]\s*[:：]\s*$/);
    if (zhMatch) {
      return {
        header: {
          sender: zhMatch[2].trim(),
          timeStr: zhMatch[1].trim(),
          to: '',
          cc: '',
          subject: ''
        },
        nextLineIdx: startIdx + consumed
      };
    }

    // 中文无前缀：2026-11-25 14:30 张三 <...> 写道：
    const zhDateFirst = combined.match(/^(\d{4}[-/年]\S+(?:\s+\S+){0,3})\s+(.+?)\s*写[道到]\s*[:：]\s*$/);
    if (zhDateFirst) {
      return {
        header: {
          sender: zhDateFirst[2].trim(),
          timeStr: zhDateFirst[1].trim(),
          to: '',
          cc: '',
          subject: ''
        },
        nextLineIdx: startIdx + consumed
      };
    }

    return null;
  }

  /**
   * 将单封包含嵌套历史引用的纯文本拆解为多轮独立消息（支持顶部回复、底部回复与 > 引用块剥离）
   */
  function splitRawChainIntoTurns(rawText, outerMeta, depth = 0) {
    const text = String(rawText || '').replace(/\r\n?/g, '\n').trim();
    if (!text) {
      return [];
    }
    if (depth > 8) {
      return [
        {
          sender: (outerMeta && outerMeta.sender) || '',
          to: (outerMeta && outerMeta.to) || '',
          cc: (outerMeta && outerMeta.cc) || '',
          timeStr: (outerMeta && outerMeta.timeStr) || '',
          body: text,
          structuralDepth: depth
        }
      ];
    }

    const lines = text.split('\n');
    const outerLines = [];
    const childTurns = [];
    let currentBlockMeta = null;
    let currentBlockLines = [];

    const flushCurrentBlock = (blockDepth) => {
      if (!currentBlockMeta) {
        return;
      }
      const bodyStr = currentBlockLines.join('\n').trim();
      if (bodyStr) {
        const sub = splitRawChainIntoTurns(bodyStr, currentBlockMeta, blockDepth);
        childTurns.push(...sub);
      }
      currentBlockMeta = null;
      currentBlockLines = [];
    };

    let i = 0;
    let blockSeq = 1;

    while (i < lines.length) {
      // 1. 检查多行块状头（From / Sent / To / Subject）
      const blockHit = tryParseBlockHeader(lines, i);
      if (blockHit) {
        flushCurrentBlock(depth + blockSeq);
        blockSeq += 1;
        currentBlockMeta = blockHit.header;
        i = blockHit.nextLineIdx;
        continue;
      }

      // 2. 若当前尚未进入块状历史邮件，检查单行引用头（On ... wrote: / 在 ... 写道：）
      if (!currentBlockMeta) {
        const inlineHit = tryParseInlineAttribution(lines, i);
        if (inlineHit) {
          let qCursor = inlineHit.nextLineIdx;
          while (qCursor < lines.length && !lines[qCursor].trim()) {
            qCursor += 1;
          }

          // 情况 A：紧跟 > 引用行（既兼容顶部回复，也精准兼容把新回复写在 > 下方的“底部回复”！）
          if (qCursor < lines.length && /^\s*>/.test(lines[qCursor])) {
            const quotedLines = [];
            while (qCursor < lines.length) {
              const l = lines[qCursor];
              if (/^\s*>/.test(l)) {
                quotedLines.push(l.replace(/^\s*>\s?/, ''));
                qCursor += 1;
              } else if (!l.trim() && qCursor + 1 < lines.length && /^\s*>/.test(lines[qCursor + 1])) {
                quotedLines.push('');
                qCursor += 1;
              } else {
                break;
              }
            }

            const unquotedQuoteBody = quotedLines.join('\n').trim();
            if (unquotedQuoteBody) {
              const innerTurns = splitRawChainIntoTurns(unquotedQuoteBody, inlineHit.header, depth + blockSeq);
              blockSeq += 1;
              childTurns.push(...innerTurns);
            }
            // 注意：qCursor 之后的非 > 文本继续归属外层邮件（即底部回复的最新内容！）
            i = qCursor;
            continue;
          }

          // 情况 B：无 > 前缀（客户端直接把历史正文附在“写道：”下方）
          flushCurrentBlock(depth + blockSeq);
          blockSeq += 1;
          currentBlockMeta = inlineHit.header;
          i = inlineHit.nextLineIdx;
          continue;
        }
      }

      if (currentBlockMeta) {
        currentBlockLines.push(lines[i]);
      } else {
        outerLines.push(lines[i]);
      }
      i += 1;
    }

    flushCurrentBlock(depth + blockSeq);

    const results = [];
    const outerBody = outerLines.join('\n').trim();
    if (outerBody) {
      results.push({
        sender: (outerMeta && outerMeta.sender) || '',
        to: (outerMeta && outerMeta.to) || '',
        cc: (outerMeta && outerMeta.cc) || '',
        timeStr: (outerMeta && outerMeta.timeStr) || '',
        body: outerBody,
        structuralDepth: depth
      });
    }

    results.push(...childTurns);
    return results;
  }

  /**
   * 剥离单张阅读区卡片正文中重复附带的下层引用尾巴，仅保留该卡片当轮新增内容
   */
  function extractTopTurnBodyOnly(cardBodyText) {
    const turns = splitRawChainIntoTurns(cardBodyText, {}, 0);
    if (turns.length === 0) {
      return '';
    }
    const topMost = turns.find((t) => t.structuralDepth === 0);
    return topMost ? topMost.body : turns[0].body;
  }

  /**
   * 去重内容高度一致的轮次（防止阅读区卡片与卡片内未剥净引用重复出现）
   */
  function deduplicateTurns(turns) {
    const result = [];
    const norm = (s) => String(s || '').replace(/\s+/g, '').slice(0, 160).toLowerCase();

    for (const t of turns) {
      const key = norm(t.body);
      if (!key) {
        continue;
      }
      const existing = result.find((r) => norm(r.body) === key);
      if (existing) {
        if (!existing.sender && t.sender) existing.sender = t.sender;
        if (!existing.timeStr && t.timeStr) existing.timeStr = t.timeStr;
        if (!existing.to && t.to) existing.to = t.to;
        if (t.isReplyTargetCard) existing.isReplyTargetCard = true;
        continue;
      }
      result.push({ ...t });
    }
    return result;
  }

  /**
   * 核心入口：综合阅读区多卡片、引用链文本、写信框收件人及“我的身份”，
   * 输出按时间【从早到晚】排好序的往来列表，并锁定【当前回复对象】与【最新待回来信】
   */
  function analyzeEmailThread(rawContext, options) {
    const ctx = rawContext || {};
    const opts = options || {};
    const nowMs = typeof opts.nowMs === 'number' ? opts.nowMs : Date.now();

    const composeTo = Array.isArray(ctx.composeTo)
      ? ctx.composeTo.map((s) => String(s || '').trim()).filter(Boolean)
      : [];
    const composeCc = Array.isArray(ctx.composeCc)
      ? ctx.composeCc.map((s) => String(s || '').trim()).filter(Boolean)
      : [];
    const selfIdentity = String(ctx.selfIdentity || opts.selfIdentity || '').trim();
    const subject = String(ctx.subject || '').trim();

    let rawTurns = [];
    const cards = Array.isArray(ctx.cards) ? ctx.cards.filter((c) => c && String(c.body || '').trim()) : [];

    if (cards.length >= 2) {
      // 多张展开卡片：同时记录原始全文（用于引用包含度判断方向）与当轮净正文
      rawTurns = cards.map((card, idx) => ({
        sender: String(card.sender || '').trim(),
        to: String(card.to || '').trim(),
        cc: String(card.cc || '').trim(),
        timeStr: String(card.timeStr || '').trim(),
        rawFullBody: String(card.body || '').trim(),
        body: extractTopTurnBodyOnly(card.body) || String(card.body || '').trim(),
        isReplyTargetCard: Boolean(card.isReplyTargetCard),
        cardIndex: idx,
        structuralDepth: null
      }));
    } else if (cards.length === 1) {
      const single = cards[0];
      rawTurns = splitRawChainIntoTurns(single.body, {
        sender: single.sender,
        to: single.to,
        cc: single.cc,
        timeStr: single.timeStr
      });
      if (single.isReplyTargetCard && rawTurns.length > 0) {
        rawTurns[0].isReplyTargetCard = true;
      }
    } else if (ctx.quotedChainText || ctx.threadText) {
      rawTurns = splitRawChainIntoTurns(ctx.quotedChainText || ctx.threadText, {
        sender: ctx.sender || '',
        to: '',
        cc: '',
        timeStr: ctx.timeStr || ''
      });
    }

    rawTurns = deduplicateTurns(rawTurns);

    // 解析各轮次时间戳
    for (const turn of rawTurns) {
      turn.timestampMs = parseFlexibleTimestamp(turn.timeStr, nowMs);
    }

    // 排列为严格的时间升序（index 0 = 最早，index length-1 = 最新）
    let orderedTurns = [...rawTurns];
    if (orderedTurns.length >= 2) {
      const withTs = orderedTurns.filter((t) => typeof t.timestampMs === 'number');

      if (withTs.length >= 2 && withTs[0].timestampMs !== withTs[withTs.length - 1].timestampMs) {
        // 判断列表整体趋势（升序还是降序），为缺失时间戳的外层轮次赋予合理兜底值
        const ascendingTrend = withTs[0].timestampMs < withTs[withTs.length - 1].timestampMs;
        const maxTs = Math.max(...withTs.map((t) => t.timestampMs));
        const minTs = Math.min(...withTs.map((t) => t.timestampMs));

        orderedTurns = orderedTurns
          .map((t, idx) => {
            let sortScore = t.timestampMs;
            if (typeof sortScore !== 'number') {
              if (t.structuralDepth === 0) {
                // 外层未标头回复永远比它引用的内层历史更新
                sortScore = maxTs + 1000;
              } else if (ascendingTrend) {
                sortScore = idx === 0 ? minTs - 1000 : maxTs + idx;
              } else {
                sortScore = idx === 0 ? maxTs + 1000 : minTs - idx;
              }
            }
            return { turn: t, sortScore, idx };
          })
          .sort((a, b) => (a.sortScore !== b.sortScore ? a.sortScore - b.sortScore : a.idx - b.idx))
          .map((item) => item.turn);
      } else if (orderedTurns.some((t) => typeof t.structuralDepth === 'number' && t.structuralDepth > 0)) {
        // 来自单封嵌套引用拆分：structuralDepth 越大代表越早期，反转为从早到晚
        orderedTurns.sort((a, b) => (b.structuralDepth || 0) - (a.structuralDepth || 0));
      } else if (orderedTurns.every((t) => typeof t.cardIndex === 'number')) {
        // 多卡片但均无可读时间戳：利用“新邮件常包含旧邮件引用片段”启发式判别方向
        const firstFull = orderedTurns[0].rawFullBody || '';
        const lastSnippet = (orderedTurns[orderedTurns.length - 1].body || '').slice(0, 40).trim();
        if (lastSnippet.length >= 10 && firstFull.includes(lastSnippet) && firstFull.length > lastSnippet.length + 20) {
          // 第 0 张卡片包含了最后一张卡片的正文，说明第 0 张最新（顶部最新模式），反转为从早到晚
          orderedTurns.reverse();
        }
      }
    }

    // 标记每一封是否由“我自己”发出
    const composeToStr = composeTo.join('; ');
    for (const turn of orderedTurns) {
      let fromSelf = false;
      if (selfIdentity && turn.sender && isSameIdentity(turn.sender, selfIdentity)) {
        fromSelf = true;
      } else if (
        !selfIdentity &&
        composeTo.length > 0 &&
        turn.sender &&
        !composeTo.some((rcpt) => isSameIdentity(turn.sender, rcpt)) &&
        !composeCc.some((rcpt) => isSameIdentity(turn.sender, rcpt)) &&
        turn.to &&
        composeTo.some((rcpt) => isSameIdentity(turn.to, rcpt))
      ) {
        fromSelf = true;
      }
      turn.isFromSelf = fromSelf;
    }

    // 锁定本次直接回复的目标来信：优先用户点击回复的那张卡片，其次最新一封“非自己发出”的来信
    let targetTurn = orderedTurns.find((t) => t.isReplyTargetCard) || null;
    if (!targetTurn) {
      for (let i = orderedTurns.length - 1; i >= 0; i -= 1) {
        if (!orderedTurns[i].isFromSelf) {
          targetTurn = orderedTurns[i];
          break;
        }
      }
    }
    if (!targetTurn && orderedTurns.length > 0) {
      targetTurn = orderedTurns[orderedTurns.length - 1];
    }

    // 确定当前回复的收件人对象（优先取写信框 To 字段真实收件人，其次取目标来信发件人）
    let replyToRecipient = '';
    if (composeToStr) {
      replyToRecipient = composeToStr;
    } else if (targetTurn && targetTurn.sender && !targetTurn.isFromSelf) {
      replyToRecipient = targetTurn.sender;
    } else if (ctx.sender && (!selfIdentity || !isSameIdentity(ctx.sender, selfIdentity))) {
      replyToRecipient = String(ctx.sender).trim();
    }

    const langSample = (targetTurn && targetTurn.body) || subject || '';
    const detectedLanguage = detectLanguage(langSample);

    // 清理内部临时字段并赋予从 1 开始的顺序编号
    const cleanTurns = orderedTurns.map((t, i) => ({
      order: i + 1,
      sender: t.sender || '',
      to: t.to || '',
      cc: t.cc || '',
      timeStr: t.timeStr || '',
      timestampMs: t.timestampMs,
      body: t.body,
      isFromSelf: Boolean(t.isFromSelf),
      isTargetTurn: t === targetTurn
    }));

    const cleanTarget = cleanTurns.find((t) => t.isTargetTurn) || null;

    return {
      subject,
      replyToRecipient,
      composeTo,
      composeCc,
      selfIdentity,
      detectedLanguage,
      turnCount: cleanTurns.length,
      targetTurn: cleanTarget,
      chronologicalTurns: cleanTurns
    };
  }

  /**
   * 将结构化线程分析结果格式化为清晰、防混淆的大模型上下文文本
   */
  function formatStructuredThreadForPrompt(analysis) {
    if (!analysis || !Array.isArray(analysis.chronologicalTurns) || analysis.chronologicalTurns.length === 0) {
      return '';
    }

    const lines = [];
    const target = analysis.targetTurn;

    if (target) {
      const who = target.sender || analysis.replyToRecipient || '对方发件人';
      const when = target.timeStr ? ` | 时间：${target.timeStr}` : '';
      lines.push(`【★ 本次需要你直接回应的最新目标来信（第 ${target.order}/${analysis.turnCount} 封 | 来自：${who}${when}）】`);
      lines.push(target.body.slice(0, 3800));
    }

    if (analysis.chronologicalTurns.length > 1) {
      lines.push('');
      lines.push('【按时间从早到晚排列的完整往来脉络（仅供背景参考，切勿把早期已解决的问题当成最新诉求，也切勿把“我”此前发出的内容当成对方来信）】');

      // 若轮次很多，优先保留第1封起因与最近5封
      const all = analysis.chronologicalTurns;
      const selected =
        all.length <= 6
          ? all
          : [all[0], { omittedCount: all.length - 6 }, ...all.slice(-5)];

      for (const item of selected) {
        if (item.omittedCount) {
          lines.push(`...（中间省略 ${item.omittedCount} 封较早历史邮件）...`);
          continue;
        }
        const roleTag = item.isFromSelf
          ? '我（发信人自己）'
          : item.sender || '对方';
        const toTag = item.to ? ` -> 收件人：${item.to}` : '';
        const timeTag = item.timeStr ? ` | ${item.timeStr}` : '';
        const latestFlag = item.isTargetTurn ? ' ★最新待回' : '';
        lines.push(`--- [第 ${item.order} 封${latestFlag}${timeTag} | 发件人：${roleTag}${toTag}] ---`);
        lines.push(item.body.slice(0, 1200));
      }
    }

    return lines.join('\n').trim();
  }

  const exported = {
    detectLanguage,
    detectInstructionLanguageOverride,
    parseFlexibleTimestamp,
    extractIdentityTokens,
    isSameIdentity,
    tryParseBlockHeader,
    tryParseInlineAttribution,
    splitRawChainIntoTurns,
    extractTopTurnBodyOnly,
    analyzeEmailThread,
    formatStructuredThreadForPrompt
  };

  root.OutlookThreadParser = exported;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  }
})(typeof globalThis !== 'undefined' ? globalThis : self);
