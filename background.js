/**
 * background.js
 * MV3 Service Worker：
 * 1. 注册并维护 Outlook 网页版右键菜单
 * 2. 统一代理 Gemini / DeepSeek / OpenAI 兼容接口的跨域请求，规避页面 CSP 限制
 * 3. 管理配置读取与连接测试
 */
'use strict';

importScripts('thread-parser.js', 'llm-utils.js');

const {
  PROVIDER_PRESETS,
  mergeConfig,
  resolveActiveProviderConfig,
  resolveScanProviderConfig,
  buildProviderRequest,
  extractTextFromProviderResponse,
  parseImportantScanResponse,
  buildScanPrompt,
  buildReplyPrompt,
  buildPolishPrompt
} = self.OutlookLLMUtils;

const OUTLOOK_URL_PATTERNS = [
  'https://outlook.office.com/*',
  'https://outlook.office365.com/*',
  'https://outlook.live.com/*',
  'https://outlook.cloud.microsoft/*'
];

const MENU_ITEMS = [
  {
    id: 'oga-generate-reply',
    title: 'Gemini：基于当前邮件生成回复',
    contexts: ['page', 'editable', 'selection']
  },
  {
    id: 'oga-polish-draft',
    title: 'Gemini：润色/修订选中草稿',
    contexts: ['editable', 'selection', 'page']
  },
  {
    id: 'oga-custom-reply',
    title: 'Gemini：输入指令生成/修改回复...',
    contexts: ['page', 'editable', 'selection']
  }
];

/**
 * 重建右键菜单，避免重复注册报错
 */
function setupContextMenus() {
  chrome.contextMenus.removeAll(() => {
    void chrome.runtime.lastError;
    for (const item of MENU_ITEMS) {
      chrome.contextMenus.create(
        {
          id: item.id,
          title: item.title,
          contexts: item.contexts,
          documentUrlPatterns: OUTLOOK_URL_PATTERNS
        },
        () => {
          if (chrome.runtime.lastError) {
            console.warn('[OGA] 注册右键菜单警告:', chrome.runtime.lastError.message);
          }
        }
      );
    }
  });
}

chrome.runtime.onInstalled.addListener(() => {
  setupContextMenus();
});

chrome.runtime.onStartup.addListener(() => {
  setupContextMenus();
});

/**
 * 响应右键菜单点击，将动作派发至当前活动标签页的 content.js
 */
chrome.contextMenus.onClicked.addListener((info, tab) => {
  if (!tab || typeof tab.id !== 'number') {
    return;
  }
  chrome.tabs.sendMessage(
    tab.id,
    {
      type: 'OGA_CONTEXT_ACTION',
      action: info.menuItemId,
      selectionText: info.selectionText || ''
    },
    () => {
      if (chrome.runtime.lastError) {
        console.warn('[OGA] 发送右键消息失败（请刷新 Outlook 页面后重试）:', chrome.runtime.lastError.message);
      }
    }
  );
});

/**
 * 响应 Chrome 全局扩展快捷键（默认 Alt+G），唤起快捷指令浮层
 */
if (chrome.commands && chrome.commands.onCommand) {
  chrome.commands.onCommand.addListener((command) => {
    if (command !== 'open-assistant') {
      return;
    }
    chrome.tabs.query({ active: true, currentWindow: true }, (tabs) => {
      const activeTab = Array.isArray(tabs) ? tabs[0] : null;
      if (!activeTab || typeof activeTab.id !== 'number') {
        return;
      }
      chrome.tabs.sendMessage(activeTab.id, { type: 'OGA_OPEN_ASSISTANT' }, () => {
        void chrome.runtime.lastError;
      });
    });
  });
}

/**
 * 读取并合并本地存储的扩展配置
 */
async function loadStoredConfig() {
  const res = await chrome.storage.local.get('ogaConfig');
  return mergeConfig(res && res.ogaConfig ? res.ogaConfig : {});
}

/**
 * 解析 HTTP 错误状态码为可读中文提示
 */
function formatHttpError(providerLabel, status, errJson, rawBody) {
  const apiMsg =
    (errJson && errJson.error && errJson.error.message) ||
    (errJson && typeof errJson.message === 'string' && errJson.message) ||
    '';

  if (status === 401 || status === 403) {
    return `${providerLabel} 鉴权失败（HTTP ${status}），请检查 API Key 是否有效${apiMsg ? `：${apiMsg}` : ''}`;
  }
  if (status === 404) {
    return `${providerLabel} 接口或模型不存在（HTTP 404），请检查模型名称与 Base URL${apiMsg ? `：${apiMsg}` : ''}`;
  }
  if (status === 429) {
    return `${providerLabel} 请求过于频繁或额度不足（HTTP 429），请稍后再试${apiMsg ? `：${apiMsg}` : ''}`;
  }
  if (status >= 500) {
    return `${providerLabel} 服务端异常（HTTP ${status}），请稍后重试`;
  }
  return `${providerLabel} 请求失败（HTTP ${status}）：${apiMsg || String(rawBody || '').slice(0, 180)}`;
}

/**
 * 使用已解析的激活配置执行大模型 HTTP 请求（支持超时控制并附带 httpStatus）
 */
async function invokeLLMWithActiveConfig(activeCfg, promptOptions, timeoutMs = 45000) {
  const providerLabel = (PROVIDER_PRESETS[activeCfg.provider] && PROVIDER_PRESETS[activeCfg.provider].label) || activeCfg.provider;
  const reqSpec = buildProviderRequest(activeCfg, promptOptions);

  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);

  try {
    const response = await fetch(reqSpec.url, {
      method: 'POST',
      headers: reqSpec.headers,
      body: JSON.stringify(reqSpec.body),
      signal: controller.signal
    });

    const rawText = await response.text();
    let parsedJson = null;
    try {
      parsedJson = rawText ? JSON.parse(rawText) : null;
    } catch (_) {
      parsedJson = null;
    }

    if (!response.ok) {
      const err = new Error(formatHttpError(providerLabel, response.status, parsedJson, rawText));
      err.httpStatus = response.status;
      throw err;
    }

    if (!parsedJson) {
      throw new Error(`${providerLabel} 返回了非 JSON 响应。`);
    }

    return extractTextFromProviderResponse(activeCfg.provider, parsedJson);
  } catch (err) {
    if (err && err.name === 'AbortError') {
      throw new Error(`${providerLabel} 响应超时（>${Math.round(timeoutMs / 1000)}秒），请检查网络或切换更快的模型。`);
    }
    throw err;
  } finally {
    clearTimeout(timer);
  }
}

/**
 * 统一执行大模型 HTTP 请求
 */
async function invokeLLM(config, promptOptions, timeoutMs = 45000) {
  const activeCfg = resolveActiveProviderConfig(config);
  return invokeLLMWithActiveConfig(activeCfg, promptOptions, timeoutMs);
}

/**
 * 专用于列表自动扫描：优先调用高速轻量模型，若遇 400/403/404 模型不可用则自动回退用户主模型
 */
async function invokeScanLLMWithFallback(config, promptOptions, timeoutMs = 25000) {
  const scanCfg = resolveScanProviderConfig(config);
  try {
    return await invokeLLMWithActiveConfig(scanCfg, promptOptions, timeoutMs);
  } catch (err) {
    if (
      scanCfg.fallbackModel &&
      scanCfg.fallbackModel !== scanCfg.model &&
      (err.httpStatus === 400 || err.httpStatus === 403 || err.httpStatus === 404)
    ) {
      return invokeLLMWithActiveConfig(
        { ...scanCfg, model: scanCfg.fallbackModel, fallbackModel: null },
        promptOptions,
        timeoutMs
      );
    }
    throw err;
  }
}

/**
 * 统一消息处理器
 */
chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (!message || typeof message !== 'object') {
    return false;
  }

  (async () => {
    try {
      switch (message.type) {
        case 'GET_CONFIG': {
          const config = await loadStoredConfig();
          sendResponse({ ok: true, config });
          return;
        }

        case 'TEST_CONNECTION': {
          const config = message.config ? mergeConfig(message.config) : await loadStoredConfig();
          const start = Date.now();
          const text = await invokeLLM(
            config,
            {
              systemPrompt: '你是连接测试助手，请用最简短的一句话确认可用。',
              userPrompt: '请仅回复：OK',
              expectJson: false,
              temperature: 0
            },
            15000
          );
          const latencyMs = Date.now() - start;
          sendResponse({ ok: true, latencyMs, preview: text.slice(0, 60) });
          return;
        }

        case 'SCAN_EMAIL_LIST': {
          const config = await loadStoredConfig();
          if (!config.autoScanEnabled) {
            sendResponse({ ok: true, results: [], disabled: true });
            return;
          }
          const items = Array.isArray(message.items) ? message.items : [];
          if (items.length === 0) {
            sendResponse({ ok: true, results: [] });
            return;
          }
          const { systemPrompt, userPrompt } = buildScanPrompt(items, config);
          const rawText = await invokeScanLLMWithFallback(
            config,
            {
              systemPrompt,
              userPrompt,
              expectJson: true,
              temperature: 0.1
            },
            25000
          );
          const results = parseImportantScanResponse(rawText, items, config);
          sendResponse({ ok: true, results });
          return;
        }

        case 'GENERATE_REPLY': {
          const config = await loadStoredConfig();
          const { systemPrompt, userPrompt, targetLanguage } = buildReplyPrompt(
            message.emailContext || {},
            config,
            message.customInstruction || ''
          );
          const text = await invokeLLM(
            config,
            {
              systemPrompt,
              userPrompt,
              expectJson: false,
              temperature: 0.4
            },
            45000
          );
          sendResponse({ ok: true, text, targetLanguage });
          return;
        }

        case 'POLISH_DRAFT': {
          const config = await loadStoredConfig();
          const { systemPrompt, userPrompt, targetLanguage } = buildPolishPrompt(
            message.draftText || '',
            message.emailContext || {},
            config,
            message.customInstruction || '',
            Boolean(message.isPartialSelection)
          );
          const text = await invokeLLM(
            config,
            {
              systemPrompt,
              userPrompt,
              expectJson: false,
              temperature: 0.3
            },
            45000
          );
          sendResponse({ ok: true, text, targetLanguage });
          return;
        }

        default:
          sendResponse({ ok: false, error: `未知消息类型: ${String(message.type)}` });
      }
    } catch (err) {
      sendResponse({
        ok: false,
        error: err && err.message ? err.message : String(err)
      });
    }
  })();

  return true;
});
