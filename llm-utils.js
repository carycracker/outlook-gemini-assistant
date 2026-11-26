/**
 * llm-utils.js
 * 多模型 API 适配与提示词构建模块（支持 Gemini 官方 API、DeepSeek 官方 API 与 OpenAI 兼容接口）。
 * 同时兼容 Service Worker (importScripts) 与 Node.js 单元测试环境。
 */
(function (root) {
  'use strict';

  const ThreadParser =
    root.OutlookThreadParser ||
    (typeof require === 'function'
      ? (() => {
          try {
            return require('./thread-parser.js');
          } catch (_) {
            return null;
          }
        })()
      : null);

  const PROVIDER_PRESETS = {
    gemini: {
      label: 'Google Gemini API',
      defaultBaseUrl: 'https://generativelanguage.googleapis.com',
      defaultModel: 'gemini-3.8-flash',
      models: [
        'gemini-3.8-flash',
        'gemini-3.5-flash-lite',
        'gemini-4-hydrogen',
        'gemini-4-argon',
        'gemini-4-neon',
        'gemini-2.5-flash'
      ]
    },
    deepseek: {
      label: 'DeepSeek 官方 API',
      defaultBaseUrl: 'https://api.deepseek.com',
      defaultModel: 'deepseek-chat',
      models: [
        'deepseek-chat',
        'deepseek-reasoner'
      ]
    },
    openai: {
      label: 'OpenAI 兼容格式 API',
      defaultBaseUrl: 'https://api.openai.com/v1',
      defaultModel: 'gpt-4.1-mini',
      models: [
        'gpt-4.1-mini',
        'gpt-4.1',
        'gpt-4o-mini',
        'gpt-4o'
      ]
    }
  };

  const DEFAULT_CONFIG = {
    provider: 'gemini',
    providerConfigs: {
      gemini: {
        apiKey: '',
        baseUrl: PROVIDER_PRESETS.gemini.defaultBaseUrl,
        model: PROVIDER_PRESETS.gemini.defaultModel
      },
      deepseek: {
        apiKey: '',
        baseUrl: PROVIDER_PRESETS.deepseek.defaultBaseUrl,
        model: PROVIDER_PRESETS.deepseek.defaultModel
      },
      openai: {
        apiKey: '',
        baseUrl: PROVIDER_PRESETS.openai.defaultBaseUrl,
        model: PROVIDER_PRESETS.openai.defaultModel
      }
    },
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
    importanceCriteria:
      '紧急重要：截稿/审批/故障/领导或重要事务急件；待办：需回复、填报、参会或跟进的工作事项；特定人物：来自或正文提及重点人物名单的邮件；购物发票：网购订单、快递通知、电子发票或账单凭证；过滤普通广告、系统通知与验证码。',
    replyTone: '专业礼貌、简洁清晰、重点突出',
    signatureSpec:
      '正文结束后空一行写礼貌致意（如“此致\n敬礼”或“Best regards,”），再换行留出署名位（如“[您的姓名]”）；不要编造未提供的电话或职称。',
    replyLanguageMode: 'auto',
    selfIdentity: '',
    avoidDuplicateSignature: true,
    zhConfig: {
      tone: '专业得体、简洁清晰、重点突出',
      salutationRule: '根据收件人身份使用得体中文称呼（如“X老师您好：”“尊敬的X教授：”），全角冒号结尾并空一行开始正文。',
      bodyTemplate: '先简明回应对方最新来信的核心事项或确认收到，再分段或使用“1. 2. ”条理清晰说明具体答复与安排。',
      signatureSpec: '祝好！\n[您的姓名]',
      fontFamily: 'Aptos, "Microsoft YaHei", "Segoe UI", Calibri, Arial, sans-serif',
      fontSize: '11pt',
      lineHeight: '1.6'
    },
    enConfig: {
      tone: 'Polite, concise, idiomatic academic and professional English',
      salutationRule: 'Use an appropriate salutation (e.g., "Dear Prof. [Last Name]," / "Dear Dr. [Last Name]," / "Hi [First Name],") ending with a comma, followed by a blank line.',
      bodyTemplate: 'Open with a brief courteous acknowledgment of the latest email, address key questions or action items in clear paragraphs, and close politely.',
      signatureSpec: 'Best regards,\n[Your Name]',
      fontFamily: 'Aptos, Calibri, "Segoe UI", Arial, sans-serif',
      fontSize: '11pt',
      lineHeight: '1.5'
    },
    shortcut: 'Alt+G',
    fontFamily: 'Aptos, "Microsoft YaHei", "Segoe UI", Calibri, Arial, sans-serif',
    fontSize: '11pt',
    lineHeight: '1.6'
  };

  /**
   * 合并单语种模板与排版子配置
   */
  function mergeLangSubConfig(userSub, defSub, fallbackTone, fallbackFont) {
    const u = userSub && typeof userSub === 'object' ? userSub : {};
    return {
      tone: typeof u.tone === 'string' && u.tone.trim() ? u.tone.trim() : fallbackTone || defSub.tone,
      salutationRule:
        typeof u.salutationRule === 'string' && u.salutationRule.trim()
          ? u.salutationRule.trim()
          : defSub.salutationRule,
      bodyTemplate:
        typeof u.bodyTemplate === 'string' && u.bodyTemplate.trim()
          ? u.bodyTemplate.trim()
          : defSub.bodyTemplate,
      signatureSpec:
        typeof u.signatureSpec === 'string'
          ? u.signatureSpec.trim()
          : defSub.signatureSpec,
      fontFamily:
        typeof u.fontFamily === 'string' && u.fontFamily.trim()
          ? u.fontFamily.trim()
          : fallbackFont || defSub.fontFamily,
      fontSize:
        typeof u.fontSize === 'string' && u.fontSize.trim() ? u.fontSize.trim() : defSub.fontSize,
      lineHeight:
        typeof u.lineHeight === 'string' && u.lineHeight.trim() ? u.lineHeight.trim() : defSub.lineHeight
    };
  }

  /**
   * 合并用户保存的配置与默认配置，确保各厂商凭据与中英文双套模板完整存在
   */
  function mergeConfig(stored) {
    const src = stored && typeof stored === 'object' ? stored : {};
    const provider = PROVIDER_PRESETS[src.provider] ? src.provider : DEFAULT_CONFIG.provider;
    const storedProviders =
      src.providerConfigs && typeof src.providerConfigs === 'object' ? src.providerConfigs : {};

    const providerConfigs = {};
    for (const key of Object.keys(PROVIDER_PRESETS)) {
      const defP = DEFAULT_CONFIG.providerConfigs[key];
      const userP = storedProviders[key] && typeof storedProviders[key] === 'object' ? storedProviders[key] : {};
      providerConfigs[key] = {
        apiKey: typeof userP.apiKey === 'string' ? userP.apiKey.trim() : defP.apiKey,
        baseUrl:
          typeof userP.baseUrl === 'string' && userP.baseUrl.trim()
            ? userP.baseUrl.trim()
            : defP.baseUrl,
        model:
          typeof userP.model === 'string' && userP.model.trim()
            ? userP.model.trim()
            : defP.model
      };
    }

    const legacyTone =
      typeof src.replyTone === 'string' && src.replyTone.trim() ? src.replyTone.trim() : '';
    const legacyFont =
      typeof src.fontFamily === 'string' && src.fontFamily.trim() ? src.fontFamily.trim() : '';

    const replyLanguageMode =
      src.replyLanguageMode === 'zh' || src.replyLanguageMode === 'en' || src.replyLanguageMode === 'auto'
        ? src.replyLanguageMode
        : DEFAULT_CONFIG.replyLanguageMode;

    const zhConfig = mergeLangSubConfig(
      src.zhConfig,
      DEFAULT_CONFIG.zhConfig,
      !src.zhConfig && legacyTone ? legacyTone : '',
      !src.zhConfig && legacyFont ? legacyFont : ''
    );
    const enConfig = mergeLangSubConfig(src.enConfig, DEFAULT_CONFIG.enConfig, '', '');

    const rawCats =
      src.enabledScanCategories && typeof src.enabledScanCategories === 'object'
        ? src.enabledScanCategories
        : {};
    const enabledScanCategories = {
      urgent:
        typeof rawCats.urgent === 'boolean'
          ? rawCats.urgent
          : DEFAULT_CONFIG.enabledScanCategories.urgent,
      todo:
        typeof rawCats.todo === 'boolean'
          ? rawCats.todo
          : DEFAULT_CONFIG.enabledScanCategories.todo,
      vip:
        typeof rawCats.vip === 'boolean'
          ? rawCats.vip
          : DEFAULT_CONFIG.enabledScanCategories.vip,
      invoice:
        typeof rawCats.invoice === 'boolean'
          ? rawCats.invoice
          : DEFAULT_CONFIG.enabledScanCategories.invoice
    };

    const preloadNum = Number(src.preloadMaxItems);
    const preloadMaxItems =
      Number.isFinite(preloadNum) && preloadNum >= 10 && preloadNum <= 200
        ? Math.round(preloadNum)
        : DEFAULT_CONFIG.preloadMaxItems;

    return {
      provider,
      providerConfigs,
      autoScanEnabled:
        typeof src.autoScanEnabled === 'boolean' ? src.autoScanEnabled : DEFAULT_CONFIG.autoScanEnabled,
      scanUnreadOnly:
        typeof src.scanUnreadOnly === 'boolean' ? src.scanUnreadOnly : DEFAULT_CONFIG.scanUnreadOnly,
      scanFastMode:
        src.scanFastMode === 'same' || src.scanFastMode === 'auto'
          ? src.scanFastMode
          : DEFAULT_CONFIG.scanFastMode,
      preloadBelowFold:
        typeof src.preloadBelowFold === 'boolean'
          ? src.preloadBelowFold
          : DEFAULT_CONFIG.preloadBelowFold,
      preloadMaxItems,
      enabledScanCategories,
      vipContacts:
        typeof src.vipContacts === 'string' ? src.vipContacts.trim() : DEFAULT_CONFIG.vipContacts,
      invoiceKeywords:
        typeof src.invoiceKeywords === 'string' && src.invoiceKeywords.trim()
          ? src.invoiceKeywords.trim()
          : DEFAULT_CONFIG.invoiceKeywords,
      importanceCriteria:
        typeof src.importanceCriteria === 'string' && src.importanceCriteria.trim()
          ? src.importanceCriteria.trim()
          : DEFAULT_CONFIG.importanceCriteria,
      replyTone: legacyTone || zhConfig.tone,
      signatureSpec:
        typeof src.signatureSpec === 'string'
          ? src.signatureSpec.trim()
          : DEFAULT_CONFIG.signatureSpec,
      replyLanguageMode,
      selfIdentity: typeof src.selfIdentity === 'string' ? src.selfIdentity.trim() : DEFAULT_CONFIG.selfIdentity,
      avoidDuplicateSignature:
        typeof src.avoidDuplicateSignature === 'boolean'
          ? src.avoidDuplicateSignature
          : DEFAULT_CONFIG.avoidDuplicateSignature,
      zhConfig,
      enConfig,
      shortcut:
        typeof src.shortcut === 'string' && src.shortcut.trim()
          ? src.shortcut.trim()
          : DEFAULT_CONFIG.shortcut,
      fontFamily: legacyFont || zhConfig.fontFamily,
      fontSize:
        typeof src.fontSize === 'string' && src.fontSize.trim()
          ? src.fontSize.trim()
          : zhConfig.fontSize,
      lineHeight:
        typeof src.lineHeight === 'string' && src.lineHeight.trim()
          ? src.lineHeight.trim()
          : zhConfig.lineHeight
    };
  }

  /**
   * 提取当前激活厂商的请求配置
   */
  function resolveActiveProviderConfig(config) {
    const merged = mergeConfig(config);
    const active = merged.providerConfigs[merged.provider] || merged.providerConfigs.gemini;
    return {
      provider: merged.provider,
      apiKey: (active.apiKey || '').trim(),
      baseUrl: (active.baseUrl || PROVIDER_PRESETS[merged.provider].defaultBaseUrl).replace(/\/+$/, ''),
      model: (active.model || PROVIDER_PRESETS[merged.provider].defaultModel).trim()
    };
  }

  /**
   * 为列表自动扫描选择高速轻量模型（若配置为 auto，则将重型/推理模型自动路由到低延迟模型并保留回退路径）
   */
  function resolveScanProviderConfig(config) {
    const merged = mergeConfig(config);
    const base = resolveActiveProviderConfig(merged);
    if (merged.scanFastMode === 'same') {
      return { ...base, fallbackModel: null };
    }

    if (base.provider === 'deepseek' && /deepseek-reasoner/i.test(base.model)) {
      return {
        ...base,
        model: 'deepseek-chat',
        fallbackModel: base.model
      };
    }

    if (
      base.provider === 'gemini' &&
      /generativelanguage\.googleapis\.com/i.test(base.baseUrl) &&
      (/^(gemini-4-|gemini-3\.1-pro|.*-pro)/i.test(base.model) || base.model === 'gemini-3.8-flash')
    ) {
      return {
        ...base,
        model: 'gemini-3.5-flash-lite',
        fallbackModel: base.model
      };
    }

    return { ...base, fallbackModel: null };
  }

  /**
   * 判断是否为本地自托管模型服务（允许无 API Key 调用）
   */
  function isLocalEndpoint(baseUrl) {
    return /^https?:\/\/(localhost|127\.0\.0\.1|\[::1\])(:\d+)?(\/|$)/i.test(baseUrl || '');
  }

  /**
   * 判断模型是否属于推理类模型（不支持 temperature 或 json_object 参数）
   */
  function isReasoningModel(modelName) {
    const m = String(modelName || '').toLowerCase();
    return m.includes('reasoner') || /^o[134]($|[-_])/i.test(m);
  }

  /**
   * 构造各厂商原生 HTTP 请求参数
   */
  function buildProviderRequest(activeCfg, options) {
    const opts = options || {};
    const provider = PROVIDER_PRESETS[activeCfg.provider] ? activeCfg.provider : 'gemini';
    const baseUrl = String(activeCfg.baseUrl || PROVIDER_PRESETS[provider].defaultBaseUrl).replace(/\/+$/, '');
    const model = String(activeCfg.model || PROVIDER_PRESETS[provider].defaultModel).trim();
    const apiKey = String(activeCfg.apiKey || '').trim();
    const systemPrompt = String(opts.systemPrompt || '');
    const userPrompt = String(opts.userPrompt || '');
    const expectJson = Boolean(opts.expectJson);
    const temperature = typeof opts.temperature === 'number' ? opts.temperature : 0.3;

    if (!apiKey && !(provider === 'openai' && isLocalEndpoint(baseUrl))) {
      throw new Error(`尚未配置 ${PROVIDER_PRESETS[provider].label} 的 API Key，请在扩展弹窗中填写后重试。`);
    }

    if (provider === 'gemini') {
      const generationConfig = { temperature };
      if (expectJson) {
        generationConfig.responseMimeType = 'application/json';
      }
      return {
        url: `${baseUrl}/v1beta/models/${encodeURIComponent(model)}:generateContent`,
        headers: {
          'Content-Type': 'application/json',
          'x-goog-api-key': apiKey
        },
        body: {
          systemInstruction: {
            parts: [{ text: systemPrompt }]
          },
          contents: [
            {
              role: 'user',
              parts: [{ text: userPrompt }]
            }
          ],
          generationConfig
        }
      };
    }

    // DeepSeek 与 OpenAI 兼容格式统一走 /chat/completions
    const endpoint = /\/chat\/completions$/i.test(baseUrl) ? baseUrl : `${baseUrl}/chat/completions`;
    const headers = {
      'Content-Type': 'application/json'
    };
    if (apiKey) {
      headers.Authorization = `Bearer ${apiKey}`;
    }

    const body = {
      model,
      messages: [
        { role: 'system', content: systemPrompt },
        { role: 'user', content: userPrompt }
      ]
    };

    if (!isReasoningModel(model)) {
      body.temperature = temperature;
      if (expectJson) {
        body.response_format = { type: 'json_object' };
      }
    }

    return {
      url: endpoint,
      headers,
      body
    };
  }

  /**
   * 从各厂商响应 JSON 中提取纯文本（自动过滤 Gemini 的 thought 思考分片）
   */
  function extractTextFromProviderResponse(provider, json) {
    if (!json || typeof json !== 'object') {
      throw new Error('模型返回了无效的响应格式。');
    }

    if (json.error && json.error.message) {
      throw new Error(`模型服务报错：${json.error.message}`);
    }

    if (provider === 'gemini') {
      if (json.promptFeedback && json.promptFeedback.blockReason) {
        throw new Error(`请求内容被安全策略拦截（${json.promptFeedback.blockReason}）。`);
      }
      const candidate = Array.isArray(json.candidates) ? json.candidates[0] : null;
      if (!candidate) {
        throw new Error('Gemini 未返回有效候选结果。');
      }
      if (candidate.finishReason === 'SAFETY' || candidate.finishReason === 'PROHIBITED_CONTENT') {
        throw new Error(`生成内容因安全策略中止（${candidate.finishReason}）。`);
      }
      const parts = candidate.content && Array.isArray(candidate.content.parts) ? candidate.content.parts : [];
      const text = parts
        .filter((part) => part && typeof part.text === 'string' && !part.thought)
        .map((part) => part.text)
        .join('')
        .trim();

      if (!text) {
        throw new Error('Gemini 返回结果为空，请检查模型名称或稍后重试。');
      }
      return text;
    }

    // DeepSeek / OpenAI 兼容格式
    const choice = Array.isArray(json.choices) ? json.choices[0] : null;
    const content = choice && choice.message ? choice.message.content : '';
    if (typeof content === 'string' && content.trim()) {
      return content.trim();
    }
    if (Array.isArray(content)) {
      const joined = content
        .map((item) => (typeof item === 'string' ? item : item && item.text ? item.text : ''))
        .join('')
        .trim();
      if (joined) {
        return joined;
      }
    }
    throw new Error('模型返回的文本内容为空。');
  }

  /**
   * 尝试解析带 Markdown 代码块或前后缀杂质的 JSON 文本
   */
  function parseLooseJson(rawText) {
    const cleaned = String(rawText || '').trim();
    if (!cleaned) {
      throw new Error('空响应无法解析 JSON');
    }

    try {
      return JSON.parse(cleaned);
    } catch (_) {
      // 剥离 ```json ... ``` 代码块后再试
    }

    const fencedMatch = cleaned.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
    if (fencedMatch && fencedMatch[1]) {
      try {
        return JSON.parse(fencedMatch[1].trim());
      } catch (_) {
        // 继续尝试截取最外层对象或数组
      }
    }

    const firstBrace = cleaned.indexOf('{');
    const lastBrace = cleaned.lastIndexOf('}');
    const firstBracket = cleaned.indexOf('[');
    const lastBracket = cleaned.lastIndexOf(']');

    let slice = '';
    if (firstBrace !== -1 && lastBrace > firstBrace && (firstBracket === -1 || firstBrace < firstBracket)) {
      slice = cleaned.slice(firstBrace, lastBrace + 1);
    } else if (firstBracket !== -1 && lastBracket > firstBracket) {
      slice = cleaned.slice(firstBracket, lastBracket + 1);
    }

    if (slice) {
      return JSON.parse(slice);
    }
    throw new Error('模型未返回可解析的 JSON 数据');
  }

  const SCAN_CATEGORIES = {
    urgent: { key: 'urgent', label: '紧急重要', icon: '⚡' },
    todo: { key: 'todo', label: '待办', icon: '📌' },
    vip: { key: 'vip', label: '重点人物', icon: '★' },
    invoice: { key: 'invoice', label: '购物发票', icon: '🧾' }
  };

  /**
   * 解析用户配置的多分隔符关键词列表（重点人物名单或发票关键词）
   */
  function parseTokenList(rawStr) {
    return String(rawStr || '')
      .split(/[,，;；\n\r]+/)
      .map((s) => s.trim())
      .filter((s) => s.length >= 2);
  }

  function parseVipContacts(rawStr) {
    return parseTokenList(rawStr);
  }

  /**
   * 0ms 本地规则快筛：
   * 1. 即时识别“来自或正文提及”特定人物名单（VIP）
   * 2. 即时识别购物/订单/电子发票并跳过冗余大模型调用（除非同时命中 VIP 或强工作急件词）
   * 3. 秒级跳过纯验证码通知
   */
  function evaluateLocalEmailRules(item, config) {
    const cfg = mergeConfig(config);
    const enabled = cfg.enabledScanCategories || {};
    const sender = String((item && item.sender) || '');
    const subject = String((item && item.subject) || '');
    const preview = String((item && item.preview) || '');

    const senderLow = sender.toLowerCase();
    const subjectLow = subject.toLowerCase();
    const previewLow = preview.toLowerCase();
    const allLow = `${senderLow}\n${subjectLow}\n${previewLow}`;

    let vipHit = false;
    let vipMatchToken = '';
    let vipSource = '';

    if (enabled.vip) {
      const vips = parseVipContacts(cfg.vipContacts);
      for (const token of vips) {
        const low = token.toLowerCase();
        if (senderLow.includes(low)) {
          vipHit = true;
          vipMatchToken = token;
          vipSource = 'sender';
          break;
        }
        if (subjectLow.includes(low) || previewLow.includes(low)) {
          vipHit = true;
          vipMatchToken = token;
          vipSource = 'mention';
          break;
        }
      }
    }

    let vipShortLabel = '重点人物';
    if (vipMatchToken) {
      if (vipMatchToken.includes('@')) {
        const localPart = vipMatchToken.split('@')[0];
        vipShortLabel = localPart.length <= 10 ? localPart : '重点人物';
      } else {
        vipShortLabel = vipMatchToken.length <= 8 ? vipMatchToken : `${vipMatchToken.slice(0, 7)}…`;
      }
    }

    let invoiceHit = false;
    let invoiceToken = '';
    if (enabled.invoice) {
      const invTokens = parseTokenList(cfg.invoiceKeywords);
      for (const kw of invTokens) {
        if (allLow.includes(kw.toLowerCase())) {
          invoiceHit = true;
          invoiceToken = kw;
          break;
        }
      }
    }

    const hasStrongUrgentWorkWord =
      /(紧急|急件|加急|截止|deadline|答辩|结题|评审|督办|故障|报警|报销审批|财务审核|urgent|asap)/i.test(
        `${subject} ${preview}`
      );
    const isVerificationCode =
      /(验证码|动态密码|一次性密码|安全代码|verification code|one-time passcode|security code|\bOTP\b)/i.test(
        `${subject} ${preview}`
      );

    let skipLlm = false;
    let localCategory = 'none';
    let localReason = '';

    if (vipHit) {
      localCategory = 'vip';
      localReason =
        vipSource === 'sender'
          ? `来自重点人物：${vipMatchToken}`
          : `正文/主题提及：${vipMatchToken}`;
    } else if (invoiceHit && !hasStrongUrgentWorkWord) {
      skipLlm = true;
      localCategory = 'invoice';
      localReason = `命中购物/发票关键词（${invoiceToken}）`;
    } else if (isVerificationCode && !hasStrongUrgentWorkWord) {
      skipLlm = true;
      localCategory = 'none';
      localReason = '系统验证码通知';
    }

    return {
      vipHit,
      vipMatchToken,
      vipShortLabel,
      vipSource,
      invoiceHit,
      invoiceToken,
      skipLlm,
      localCategory,
      localReason
    };
  }

  /**
   * 合成多维度彩色标签数组（当重点人物与紧急重要/待办重叠时，同时保留紫色人物标与红/黄分类标）
   */
  function composeScanBadgeResult(id, rawCategory, reason, localEval, llmVipFlag, config) {
    const cfg = mergeConfig(config);
    const enabled = cfg.enabledScanCategories || {};
    const local = localEval || {};

    let cat = String(rawCategory || 'none').toLowerCase().trim();
    if (!['urgent', 'todo', 'vip', 'invoice', 'none'].includes(cat)) {
      cat = 'none';
    }
    if (cat === 'none' && local.invoiceHit && enabled.invoice) {
      cat = 'invoice';
    }

    const badges = [];
    const vipActive = Boolean((local.vipHit || llmVipFlag || cat === 'vip') && enabled.vip);

    if (vipActive) {
      const vipLabel = local.vipHit ? local.vipShortLabel : '重点人物';
      const vipReason = local.vipHit
        ? local.localReason
        : reason || '来自或提及重点关注人物';
      badges.push({
        type: 'vip',
        icon: SCAN_CATEGORIES.vip.icon,
        label: vipLabel,
        reason: vipReason
      });
    }

    if ((cat === 'urgent' || cat === 'todo' || cat === 'invoice') && enabled[cat]) {
      const meta = SCAN_CATEGORIES[cat];
      badges.push({
        type: cat,
        icon: meta.icon,
        label: meta.label,
        reason: reason || (cat === 'invoice' && local.localReason) || meta.label
      });
    }

    const primaryCategory =
      cat === 'urgent' || cat === 'todo' || cat === 'invoice'
        ? enabled[cat]
          ? cat
          : vipActive
            ? 'vip'
            : 'none'
        : vipActive
          ? 'vip'
          : 'none';

    const priority =
      primaryCategory === 'urgent' || vipActive
        ? 'high'
        : primaryCategory === 'todo'
          ? 'medium'
          : 'low';

    const finalReason =
      String(reason || '').trim() ||
      local.localReason ||
      (badges[0] && badges[0].reason) ||
      '常规通知或非紧急邮件';

    return {
      id: String(id),
      important: badges.length > 0,
      category: primaryCategory,
      priority,
      reason: finalReason.length > 40 ? `${finalReason.slice(0, 39)}…` : finalReason,
      badges
    };
  }

  /**
   * 解析邮件列表扫描结果（兼容极简索引格式 {"r":[{"i":0,"c":"urgent","v":true,"m":"..."}]} 与旧版格式），并与本地 VIP/发票规则融合
   */
  function parseImportantScanResponse(rawText, items, config) {
    const parsed = parseLooseJson(rawText);
    const rawList = Array.isArray(parsed)
      ? parsed
      : parsed && Array.isArray(parsed.r)
        ? parsed.r
        : parsed && Array.isArray(parsed.results)
          ? parsed.results
          : parsed && Array.isArray(parsed.items)
            ? parsed.items
            : [];

    const byIndex = new Map();
    const byId = new Map();
    for (const entry of rawList) {
      if (!entry || typeof entry !== 'object') {
        continue;
      }
      if (entry.i != null && Number.isFinite(Number(entry.i))) {
        byIndex.set(Number(entry.i), entry);
      }
      if (entry.id != null) {
        byId.set(String(entry.id), entry);
      }
    }

    const sourceItems = Array.isArray(items) ? items : [];
    return sourceItems.map((item, idx) => {
      const id = String(item.id);
      const match = byIndex.get(idx) || byId.get(id) || {};
      const localEval = evaluateLocalEmailRules(item, config);

      let cat = match.c != null ? String(match.c).toLowerCase().trim() : '';
      if (!cat && match.category != null) {
        cat = String(match.category).toLowerCase().trim();
      }
      if (!cat) {
        if (match.important) {
          const pr = String(match.priority || '').toLowerCase();
          cat = pr === 'medium' ? 'todo' : 'urgent';
        } else {
          cat = 'none';
        }
      }

      const llmVipFlag = Boolean(match.v || match.vip || cat === 'vip');
      const rawReason =
        typeof match.m === 'string'
          ? match.m.trim().replace(/\s+/g, ' ')
          : typeof match.reason === 'string'
            ? match.reason.trim().replace(/\s+/g, ' ')
            : '';

      return composeScanBadgeResult(id, cat, rawReason, localEval, llmVipFlag, config);
    });
  }

  /**
   * 构建高速紧凑型邮件列表多维分类提示词（支持紧急重要 / 待办 / 特定人物 / 购物发票）
   */
  function buildScanPrompt(items, config) {
    const cfg = mergeConfig(config);
    const compactItems = (Array.isArray(items) ? items : []).map((item, idx) => ({
      i: idx,
      u: item.isUnread ? 1 : 0,
      f: String(item.sender || '').slice(0, 60),
      s: String(item.subject || '').slice(0, 110),
      p: String(item.preview || '').slice(0, 130)
    }));

    const vips = parseVipContacts(cfg.vipContacts);
    const vipRule =
      vips.length > 0
        ? `重点人物名单：${vips.join('、')}。若发件人(f)是名单中人物，或主题/摘要(s/p)明确提及其中人物，请令 "v":true（且若属于工作事务，c 仍按 urgent/todo 分类）。`
        : '若发件人或内容涉及明确的关键领导/导师/重要合作方，可置 "v":true；否则 "v":false。';

    const systemPrompt = [
      '你是高速办公邮件分类器。对输入每封邮件按序号 i 输出分类结果，严格返回纯 JSON，不要任何解释或 Markdown：',
      '{"r":[{"i":0,"c":"urgent","v":false,"m":"15字内中文理由"}]}',
      '分类字段 c 仅可取以下 5 个值之一：',
      '- "urgent"：紧急重要（近期截稿、审批催办、严重故障、明确加急的科研/行政事务）',
      '- "todo"：常规待办（需要回复确认、填写提交、安排会议或跟进的工作事项）',
      '- "vip"：无明确紧急待办但来自或提及重点人物的重要通知',
      '- "invoice"：购物订单、快递发货、电子发票、支付账单或报销回执',
      '- "none"：普通广告促销、订阅简报、验证码、无关系统群发通知',
      vipRule,
      `补充判定标准：${cfg.importanceCriteria}`,
      '要求：r 数组必须完整覆盖所有序号 i，理由 m 控制在 15 字以内，尽量简短以加速输出。'
    ].join('\n');

    const userPrompt = JSON.stringify(compactItems);
    return { systemPrompt, userPrompt };
  }

  /**
   * 综合快捷面板临时选择、用户指令、全局配置与目标邮件语种，判定本次输出应使用的语言 ('zh' | 'en')
   */
  function resolveReplyLanguage(emailContext, cfg, customInstruction, draftText, analysis) {
    const ctx = emailContext || {};
    if (ctx.forceLanguage === 'zh' || ctx.forceLanguage === 'en') {
      return ctx.forceLanguage;
    }
    if (ThreadParser) {
      const instrOverride = ThreadParser.detectInstructionLanguageOverride(customInstruction);
      if (instrOverride) {
        return instrOverride;
      }
    }
    if (cfg.replyLanguageMode === 'zh' || cfg.replyLanguageMode === 'en') {
      return cfg.replyLanguageMode;
    }
    if (draftText && String(draftText).trim() && ThreadParser) {
      return ThreadParser.detectLanguage(draftText);
    }
    if (analysis && (analysis.detectedLanguage === 'zh' || analysis.detectedLanguage === 'en')) {
      return analysis.detectedLanguage;
    }
    if (ThreadParser) {
      return ThreadParser.detectLanguage(ctx.threadText || ctx.subject || '');
    }
    return 'zh';
  }

  /**
   * 构建按需回复生成提示词（区分中英文回复模板/落款，并基于时间正序区分回复对象与最新来信）
   */
  function buildReplyPrompt(emailContext, config, customInstruction) {
    const cfg = mergeConfig(config);
    const ctx = emailContext || {};
    const subject = String(ctx.subject || '（无主题）').trim();

    const analysis =
      ctx.threadAnalysis ||
      (ThreadParser
        ? ThreadParser.analyzeEmailThread(ctx, { selfIdentity: cfg.selfIdentity })
        : null);

    const targetLanguage = resolveReplyLanguage(ctx, cfg, customInstruction, '', analysis);
    const langCfg = targetLanguage === 'en' ? cfg.enConfig : cfg.zhConfig;
    const hasEditorSig = Boolean(ctx.hasEditorSignature);

    let closingRuleText = '';
    if (targetLanguage === 'en') {
      if (cfg.avoidDuplicateSignature && hasEditorSig) {
        closingRuleText =
          'The compose editor ALREADY contains the user\'s signature block below the cursor. End with ONLY a short polite closing line (e.g., "Best regards," or "Sincerely,") and DO NOT append "[Your Name]", titles, or contact info.';
      } else {
        closingRuleText = `Sign-off / Closing format:\n${langCfg.signatureSpec || 'Best regards,\\n[Your Name]'}`;
      }
    } else if (cfg.avoidDuplicateSignature && hasEditorSig) {
      closingRuleText =
        '当前编辑器光标下方【已存在用户的固定邮件签名档】（含姓名/单位/电话）。正文结尾仅需保留简短礼貌致意（如“祝好！”或“此致\\n敬礼！”），切勿再输出“[您的姓名]”占位符或重复生成单位联系方式。';
    } else {
      closingRuleText = `落款与结尾格式：\n${langCfg.signatureSpec || '祝好！\\n[您的姓名]'}`;
    }

    const systemPrompt =
      targetLanguage === 'en'
        ? [
            'You are an expert academic and business email assistant drafting a reply for Outlook Web.',
            '【Language Requirement】Write the entire reply strictly in natural, idiomatic English.',
            `【Tone & Style】${langCfg.tone}`,
            `【Salutation Rule】${langCfg.salutationRule}`,
            `【Body Structure Template】${langCfg.bodyTemplate}`,
            `【Closing & Signature Rule】${closingRuleText}`,
            '【Recipient & Thread Disambiguation Rules】',
            '1. Address your reply strictly to the【Current Reply Recipient (To)】, NEVER to【My Own Identity (Self)】.',
            '2. Focus directly on answering the【★ Latest Target Incoming Email】. Earlier emails in the chronological history are for background context only—do not confuse resolved historical questions or bottom/top-posted order.',
            '【Strict Formatting Rules】',
            '1. Output ONLY the ready-to-send email body. Do NOT output "Subject:" or any meta commentary.',
            '2. NEVER use Markdown syntax (no **bold**, # headings, ``` code fences, or > blockquotes). Use "1. " or "• " if listing items.',
            '3. Separate paragraphs with exactly ONE blank line (\\n\\n): blank line after salutation, blank line between paragraphs, blank line before closing; use single newline (\\n) inside multi-line sign-offs.',
            '4. Never fabricate unmentioned dates, numbers, commitments, or contact details.'
          ].join('\n')
        : [
            '你是一位专业的高校学术与行政办公邮件撰写助手，正在为 Outlook 网页版起草正式邮件回复。',
            '【语言要求】请严格使用地道、规范的简体中文撰写整封回复。',
            `【语气与风格】${langCfg.tone}`,
            `【称呼规范】${langCfg.salutationRule}`,
            `【正文结构模板】${langCfg.bodyTemplate}`,
            `【落款与结尾规范】${closingRuleText}`,
            '【回复对象与多轮往来防混淆铁律】',
            '1. 称呼与行文对象必须严格针对【当前回复对象（收件人 To）】，绝对不要把【我的身份（发信人自己）】误当成收件人来称呼或回复！',
            '2. 必须重点围绕【★ 本次需要直接回应的最新目标来信】作答；下方按时间从早到晚排列的历史记录仅供了解前因后果，切勿因原邮件顶部回复/底部回复混排而答错轮次。',
            '【排版输出铁律】',
            '1. 只输出可直接放入邮件正文的文本，不要输出“主题：”或任何解释说明。',
            '2. 严禁使用任何 Markdown 语法（禁止出现 **粗体**、# 标题、``` 代码块或 > 引用符）；分点请使用“1. ”或“• ”。',
            '3. 段落之间严格使用一个空行（\\n\\n）分隔：称呼后空一行开始正文，各段落之间空一行，正文与结尾致意之间空一行；落款内部使用单个换行符（\\n）。',
            '4. 严禁虚构邮件与指令中未提及的时间、数据、承诺或联系方式。'
          ].join('\n');

    const replyTo =
      (analysis && analysis.replyToRecipient) ||
      (Array.isArray(ctx.composeTo) && ctx.composeTo.length > 0 ? ctx.composeTo.join('; ') : '') ||
      String(ctx.sender || '').trim();
    const ccList =
      analysis && Array.isArray(analysis.composeCc) && analysis.composeCc.length > 0
        ? analysis.composeCc.join('; ')
        : '';
    const selfWho = (analysis && analysis.selfIdentity) || cfg.selfIdentity || String(ctx.selfIdentity || '').trim();

    const structuredThread =
      analysis && ThreadParser ? ThreadParser.formatStructuredThreadForPrompt(analysis) : '';
    const fallbackThread = String(ctx.threadText || '').trim();

    const parts = [
      `【当前邮件主题】${subject}`,
      replyTo ? `【当前回复对象（收件人 To）】${replyTo}` : '',
      ccList ? `【抄送对象（Cc）】${ccList}` : '',
      selfWho ? `【我的身份（发信人自己，切勿将我当成收件人）】${selfWho}` : '',
      structuredThread || `【邮件往来正文】\n${fallbackThread || '（未能提取到正文，请根据用户指令撰写）'}`
    ];

    if (customInstruction && String(customInstruction).trim()) {
      parts.push(`【用户补充指令】\n${String(customInstruction).trim()}`);
    } else {
      parts.push(
        targetLanguage === 'en'
          ? '【Task】Write a clear, polite reply directly addressing the latest target email above.'
          : '【任务】请针对上述最新目标来信，为当前回复对象撰写一封得体、可直接发送的中文回复正文。'
      );
    }

    return {
      systemPrompt,
      userPrompt: parts.filter(Boolean).join('\n\n'),
      targetLanguage,
      analysis
    };
  }

  /**
   * 构建草稿润色/修订提示词（自动区分中英文语气与落款规范）
   */
  function buildPolishPrompt(draftText, emailContext, config, customInstruction, isPartialSelection) {
    const cfg = mergeConfig(config);
    const ctx = emailContext || {};
    const subject = String(ctx.subject || '').trim();

    const analysis =
      ctx.threadAnalysis ||
      (ThreadParser
        ? ThreadParser.analyzeEmailThread(ctx, { selfIdentity: cfg.selfIdentity })
        : null);

    const targetLanguage = resolveReplyLanguage(ctx, cfg, customInstruction, draftText, analysis);
    const langCfg = targetLanguage === 'en' ? cfg.enConfig : cfg.zhConfig;
    const hasEditorSig = Boolean(ctx.hasEditorSignature);

    let fullDraftSigHint = '';
    if (isPartialSelection) {
      fullDraftSigHint =
        targetLanguage === 'en'
          ? 'IMPORTANT: The user selected ONLY a【partial excerpt】of their draft. Output ONLY the revised excerpt—do NOT add any extra greeting/salutation or sign-off unless already present in the excerpt.'
          : '注意：当前用户仅选中了草稿中的【局部片段】。请只返回修订后的该片段，不要擅自补充额外的开篇称呼或结尾落款（除非原片段中本来就有）。';
    } else if (cfg.avoidDuplicateSignature && hasEditorSig) {
      fullDraftSigHint =
        targetLanguage === 'en'
          ? 'The editor already has a signature block below the draft; keep at most a short closing phrase (e.g., "Best regards,") without adding "[Your Name]" or contact details.'
          : '编辑器下方已有固定签名档，若原草稿无署名，结尾最多保留简短致意（如“祝好！”），不要额外添加“[您的姓名]”或联系方式。';
    } else {
      fullDraftSigHint =
        targetLanguage === 'en'
          ? `If the full draft needs a clean closing, follow: ${langCfg.signatureSpec || 'Best regards,\\n[Your Name]'}`
          : `如草稿包含完整正文但缺少规范收尾，可参考落款规范：${langCfg.signatureSpec || '祝好！\\n[您的姓名]'}`;
    }

    const systemPrompt =
      targetLanguage === 'en'
        ? [
            'You are an expert academic and business email editor polishing an Outlook email draft.',
            '【Language】Output strictly in English (unless user instructions explicitly ask to translate).',
            `【Target Tone & Style】${langCfg.tone}`,
            fullDraftSigHint,
            '【Strict Formatting Rules】',
            '1. Output ONLY the revised text without explanations, notes, or diff commentary.',
            '2. NEVER use Markdown syntax (**bold**, __, #, ```). Use "1. " or "• " for lists.',
            '3. Separate paragraphs with a single blank line (\\n\\n), preserving all factual details, names, and numbers.'
          ].join('\n')
        : [
            '你是一位精通高校学术与商务邮件写作的修订专家，正在润色 Outlook 邮件草稿。',
            '【语言要求】保持简体中文输出（除非用户在修订要求中明确要求翻译为其他语言）。',
            `【目标语气与风格】${langCfg.tone}`,
            fullDraftSigHint,
            '【排版输出铁律】',
            '1. 仅输出修订后的正文文本，不要输出“修改说明”或任何前后解释文字。',
            '2. 严禁使用任何 Markdown 标记（如 **、__、#、```）；分点列表请使用“1. ”或“• ”。',
            '3. 段落之间使用一个空行（\\n\\n）清晰分隔，完整保留原草稿中的核心事实、人名与数字。'
          ].join('\n');

    const structuredThread =
      analysis && ThreadParser ? ThreadParser.formatStructuredThreadForPrompt(analysis) : '';
    const refThread = structuredThread || String(ctx.threadText || '').trim();
    const replyTo = (analysis && analysis.replyToRecipient) || '';

    const parts = [
      `【待润色${isPartialSelection ? '选中片段' : '草稿全文'}】\n${String(draftText || '').trim()}`
    ];

    if (customInstruction && String(customInstruction).trim()) {
      parts.push(`【用户修订要求】\n${String(customInstruction).trim()}`);
    }
    if (subject || refThread || replyTo) {
      parts.push(
        [
          '【参考原邮件背景】',
          subject ? `主题：${subject}` : '',
          replyTo ? `当前收件人：${replyTo}` : '',
          refThread ? refThread.slice(0, 2500) : ''
        ]
          .filter(Boolean)
          .join('\n')
      );
    }

    return {
      systemPrompt,
      userPrompt: parts.join('\n\n'),
      targetLanguage
    };
  }

  const exported = {
    PROVIDER_PRESETS,
    SCAN_CATEGORIES,
    DEFAULT_CONFIG,
    mergeConfig,
    resolveActiveProviderConfig,
    resolveScanProviderConfig,
    isLocalEndpoint,
    isReasoningModel,
    buildProviderRequest,
    extractTextFromProviderResponse,
    parseLooseJson,
    parseVipContacts,
    evaluateLocalEmailRules,
    composeScanBadgeResult,
    parseImportantScanResponse,
    resolveReplyLanguage,
    buildScanPrompt,
    buildReplyPrompt,
    buildPolishPrompt
  };

  root.OutlookLLMUtils = exported;
  if (typeof module !== 'undefined' && module.exports) {
    module.exports = exported;
  }
})(typeof globalThis !== 'undefined' ? globalThis : self);
