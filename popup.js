/**
 * popup.js
 * 扩展配置面板交互逻辑：
 * - 加载/保存配置至 chrome.storage.local
 * - 分厂商保留各自独立的 API Key、Base URL 与模型设置
 * - 独立管理中文与英文两套回复模板、称呼、落款、字体与行高规范
 * - 支持设置“我的身份”以防多轮往来混淆收发件人，并支持一键测试 API 连通性
 */
(() => {
  'use strict';

  const { PROVIDER_PRESETS, DEFAULT_CONFIG, mergeConfig } = window.OutlookLLMUtils;

  const els = {
    quickScanToggle: document.getElementById('quickScanToggle'),
    tabBtns: Array.from(document.querySelectorAll('.tab-btn')),
    tabPanels: Array.from(document.querySelectorAll('.tab-panel')),
    subtabBtns: Array.from(document.querySelectorAll('.subtab-btn')),
    subtabPanels: Array.from(document.querySelectorAll('.subtab-panel')),
    providerSelect: document.getElementById('providerSelect'),
    apiKeyInput: document.getElementById('apiKeyInput'),
    toggleKeyBtn: document.getElementById('toggleKeyBtn'),
    apiKeyHint: document.getElementById('apiKeyHint'),
    baseUrlInput: document.getElementById('baseUrlInput'),
    modelSelect: document.getElementById('modelSelect'),
    customModelWrap: document.getElementById('customModelWrap'),
    customModelInput: document.getElementById('customModelInput'),
    testConnBtn: document.getElementById('testConnBtn'),
    testStatusText: document.getElementById('testStatusText'),
    autoScanInput: document.getElementById('autoScanInput'),
    preloadBelowFoldInput: document.getElementById('preloadBelowFoldInput'),
    scanUnreadOnlyInput: document.getElementById('scanUnreadOnlyInput'),
    scanFastModeSelect: document.getElementById('scanFastModeSelect'),
    preloadNowBtn: document.getElementById('preloadNowBtn'),
    clearScanCacheBtn: document.getElementById('clearScanCacheBtn'),
    scanActionStatus: document.getElementById('scanActionStatus'),
    catUrgentInput: document.getElementById('catUrgentInput'),
    catTodoInput: document.getElementById('catTodoInput'),
    catVipInput: document.getElementById('catVipInput'),
    catInvoiceInput: document.getElementById('catInvoiceInput'),
    vipContactsInput: document.getElementById('vipContactsInput'),
    invoiceKeywordsInput: document.getElementById('invoiceKeywordsInput'),
    criteriaInput: document.getElementById('criteriaInput'),

    replyLangModeSelect: document.getElementById('replyLangModeSelect'),
    shortcutSelect: document.getElementById('shortcutSelect'),
    selfIdentityInput: document.getElementById('selfIdentityInput'),
    avoidDupSigInput: document.getElementById('avoidDupSigInput'),

    // 中文模板与格式
    zhToneInput: document.getElementById('zhToneInput'),
    zhSalutationInput: document.getElementById('zhSalutationInput'),
    zhBodyTemplateInput: document.getElementById('zhBodyTemplateInput'),
    zhSignatureInput: document.getElementById('zhSignatureInput'),
    zhFontFamilySelect: document.getElementById('zhFontFamilySelect'),
    zhFontSizeSelect: document.getElementById('zhFontSizeSelect'),
    zhLineHeightSelect: document.getElementById('zhLineHeightSelect'),

    // 英文模板与格式
    enToneInput: document.getElementById('enToneInput'),
    enSalutationInput: document.getElementById('enSalutationInput'),
    enBodyTemplateInput: document.getElementById('enBodyTemplateInput'),
    enSignatureInput: document.getElementById('enSignatureInput'),
    enFontFamilySelect: document.getElementById('enFontFamilySelect'),
    enFontSizeSelect: document.getElementById('enFontSizeSelect'),
    enLineHeightSelect: document.getElementById('enLineHeightSelect'),

    saveStatusText: document.getElementById('saveStatusText'),
    resetBtn: document.getElementById('resetBtn'),
    saveBtn: document.getElementById('saveBtn')
  };

  let workingConfig = mergeConfig(DEFAULT_CONFIG);
  let activeProviderInUi = workingConfig.provider;

  function setStatus(targetEl, text, tone = '') {
    targetEl.textContent = text;
    targetEl.className = `status-text${tone ? ` ${tone}` : ''}`;
  }

  /**
   * 填充当前选中厂商对应的预设模型下拉列表
   */
  function populateModelOptions(provider, selectedModel) {
    const preset = PROVIDER_PRESETS[provider] || PROVIDER_PRESETS.gemini;
    const models = preset.models || [];
    els.modelSelect.innerHTML = '';

    for (const m of models) {
      const opt = document.createElement('option');
      opt.value = m;
      opt.textContent = m;
      els.modelSelect.appendChild(opt);
    }

    const customOpt = document.createElement('option');
    customOpt.value = '__custom__';
    customOpt.textContent = '自定义模型...';
    els.modelSelect.appendChild(customOpt);

    if (models.includes(selectedModel)) {
      els.modelSelect.value = selectedModel;
      els.customModelWrap.classList.add('hidden');
      els.customModelInput.value = '';
    } else {
      els.modelSelect.value = '__custom__';
      els.customModelWrap.classList.remove('hidden');
      els.customModelInput.value = selectedModel || preset.defaultModel;
    }
  }

  /**
   * 将当前表单中某个厂商的凭据暂存回 workingConfig
   */
  function captureCurrentProviderFields(providerKey) {
    const p = PROVIDER_PRESETS[providerKey] ? providerKey : 'gemini';
    const selectedModel =
      els.modelSelect.value === '__custom__'
        ? els.customModelInput.value.trim() || PROVIDER_PRESETS[p].defaultModel
        : els.modelSelect.value;

    workingConfig.providerConfigs[p] = {
      apiKey: els.apiKeyInput.value.trim(),
      baseUrl: els.baseUrlInput.value.trim() || PROVIDER_PRESETS[p].defaultBaseUrl,
      model: selectedModel
    };
  }

  /**
   * 将 workingConfig 中指定厂商的值渲染到输入框
   */
  function renderProviderFields(providerKey) {
    const p = PROVIDER_PRESETS[providerKey] ? providerKey : 'gemini';
    const pCfg = workingConfig.providerConfigs[p] || DEFAULT_CONFIG.providerConfigs[p];
    els.providerSelect.value = p;
    els.apiKeyInput.value = pCfg.apiKey || '';
    els.baseUrlInput.value = pCfg.baseUrl || PROVIDER_PRESETS[p].defaultBaseUrl;
    els.baseUrlInput.placeholder = PROVIDER_PRESETS[p].defaultBaseUrl;
    populateModelOptions(p, pCfg.model || PROVIDER_PRESETS[p].defaultModel);

    if (p === 'gemini') {
      els.apiKeyHint.textContent = '支持 Google AI Studio API Key（请求头 x-goog-api-key）。';
    } else if (p === 'deepseek') {
      els.apiKeyHint.textContent = '使用 DeepSeek 官方 Key，默认地址 https://api.deepseek.com。';
    } else {
      els.apiKeyHint.textContent = '兼容 OpenAI /chat/completions 接口；本地 localhost 服务可不填 Key。';
    }
    activeProviderInUi = p;
  }

  /**
   * 读取所有表单项构造完整配置对象
   */
  function collectFullConfig() {
    captureCurrentProviderFields(activeProviderInUi);
    return mergeConfig({
      ...workingConfig,
      provider: els.providerSelect.value,
      autoScanEnabled: els.autoScanInput.checked,
      preloadBelowFold: els.preloadBelowFoldInput.checked,
      scanUnreadOnly: els.scanUnreadOnlyInput.checked,
      scanFastMode: els.scanFastModeSelect.value,
      enabledScanCategories: {
        urgent: els.catUrgentInput.checked,
        todo: els.catTodoInput.checked,
        vip: els.catVipInput.checked,
        invoice: els.catInvoiceInput.checked
      },
      vipContacts: els.vipContactsInput.value.trim(),
      invoiceKeywords: els.invoiceKeywordsInput.value.trim(),
      importanceCriteria: els.criteriaInput.value.trim(),
      replyLanguageMode: els.replyLangModeSelect.value,
      shortcut: els.shortcutSelect.value,
      selfIdentity: els.selfIdentityInput.value.trim(),
      avoidDuplicateSignature: els.avoidDupSigInput.checked,
      zhConfig: {
        tone: els.zhToneInput.value.trim(),
        salutationRule: els.zhSalutationInput.value.trim(),
        bodyTemplate: els.zhBodyTemplateInput.value.trim(),
        signatureSpec: els.zhSignatureInput.value.trim(),
        fontFamily: els.zhFontFamilySelect.value,
        fontSize: els.zhFontSizeSelect.value,
        lineHeight: els.zhLineHeightSelect.value
      },
      enConfig: {
        tone: els.enToneInput.value.trim(),
        salutationRule: els.enSalutationInput.value.trim(),
        bodyTemplate: els.enBodyTemplateInput.value.trim(),
        signatureSpec: els.enSignatureInput.value.trim(),
        fontFamily: els.enFontFamilySelect.value,
        fontSize: els.enFontSizeSelect.value,
        lineHeight: els.enLineHeightSelect.value
      },
      replyTone: els.zhToneInput.value.trim(),
      signatureSpec: els.zhSignatureInput.value.trim(),
      fontFamily: els.zhFontFamilySelect.value,
      fontSize: els.zhFontSizeSelect.value,
      lineHeight: els.zhLineHeightSelect.value
    });
  }

  function ensureSelectOption(selectEl, val) {
    const exists = Array.from(selectEl.options).some((o) => o.value === val);
    if (!exists && val) {
      const opt = document.createElement('option');
      opt.value = val;
      opt.textContent = val;
      selectEl.appendChild(opt);
    }
    selectEl.value = val;
  }

  function renderAllFields(cfg) {
    workingConfig = mergeConfig(cfg);
    renderProviderFields(workingConfig.provider);

    els.autoScanInput.checked = Boolean(workingConfig.autoScanEnabled);
    els.quickScanToggle.checked = Boolean(workingConfig.autoScanEnabled);
    els.preloadBelowFoldInput.checked = Boolean(workingConfig.preloadBelowFold);
    els.scanUnreadOnlyInput.checked = Boolean(workingConfig.scanUnreadOnly);
    ensureSelectOption(els.scanFastModeSelect, workingConfig.scanFastMode);

    const cats = workingConfig.enabledScanCategories || {};
    els.catUrgentInput.checked = Boolean(cats.urgent);
    els.catTodoInput.checked = Boolean(cats.todo);
    els.catVipInput.checked = Boolean(cats.vip);
    els.catInvoiceInput.checked = Boolean(cats.invoice);

    els.vipContactsInput.value = workingConfig.vipContacts || '';
    els.invoiceKeywordsInput.value = workingConfig.invoiceKeywords || '';
    els.criteriaInput.value = workingConfig.importanceCriteria;

    ensureSelectOption(els.replyLangModeSelect, workingConfig.replyLanguageMode);
    ensureSelectOption(els.shortcutSelect, workingConfig.shortcut);
    els.selfIdentityInput.value = workingConfig.selfIdentity || '';
    els.avoidDupSigInput.checked = Boolean(workingConfig.avoidDuplicateSignature);

    // 中文
    els.zhToneInput.value = workingConfig.zhConfig.tone;
    els.zhSalutationInput.value = workingConfig.zhConfig.salutationRule;
    els.zhBodyTemplateInput.value = workingConfig.zhConfig.bodyTemplate;
    els.zhSignatureInput.value = workingConfig.zhConfig.signatureSpec;
    ensureSelectOption(els.zhFontFamilySelect, workingConfig.zhConfig.fontFamily);
    ensureSelectOption(els.zhFontSizeSelect, workingConfig.zhConfig.fontSize);
    ensureSelectOption(els.zhLineHeightSelect, workingConfig.zhConfig.lineHeight);

    // 英文
    els.enToneInput.value = workingConfig.enConfig.tone;
    els.enSalutationInput.value = workingConfig.enConfig.salutationRule;
    els.enBodyTemplateInput.value = workingConfig.enConfig.bodyTemplate;
    els.enSignatureInput.value = workingConfig.enConfig.signatureSpec;
    ensureSelectOption(els.enFontFamilySelect, workingConfig.enConfig.fontFamily);
    ensureSelectOption(els.enFontSizeSelect, workingConfig.enConfig.fontSize);
    ensureSelectOption(els.enLineHeightSelect, workingConfig.enConfig.lineHeight);

    setStatus(els.saveStatusText, `按 ${workingConfig.shortcut} 呼出面板，自动区分中英文与往来顺序`);
  }

  async function persistConfig(cfg, tipText = '配置已保存') {
    await chrome.storage.local.set({ ogaConfig: cfg });
    workingConfig = cfg;
    setStatus(els.saveStatusText, tipText, 'ok');
  }

  // 主标签页切换
  for (const btn of els.tabBtns) {
    btn.addEventListener('click', () => {
      const target = btn.dataset.tab;
      els.tabBtns.forEach((b) => b.classList.toggle('active', b === btn));
      els.tabPanels.forEach((p) => p.classList.toggle('active', p.dataset.panel === target));
    });
  }

  // 中英文子标签切换
  for (const btn of els.subtabBtns) {
    btn.addEventListener('click', () => {
      const target = btn.dataset.langtab;
      els.subtabBtns.forEach((b) => b.classList.toggle('active', b === btn));
      els.subtabPanels.forEach((p) => p.classList.toggle('active', p.dataset.langpanel === target));
    });
  }

  // 厂商切换：保留原厂商已填凭据
  els.providerSelect.addEventListener('change', () => {
    captureCurrentProviderFields(activeProviderInUi);
    const nextProvider = els.providerSelect.value;
    workingConfig.provider = nextProvider;
    renderProviderFields(nextProvider);
    setStatus(els.testStatusText, '已切换接口，可点击“测试连接”验证');
  });

  // 模型选择切换自定义输入
  els.modelSelect.addEventListener('change', () => {
    if (els.modelSelect.value === '__custom__') {
      els.customModelWrap.classList.remove('hidden');
      els.customModelInput.focus();
    } else {
      els.customModelWrap.classList.add('hidden');
    }
  });

  // 密钥明文/密文切换
  els.toggleKeyBtn.addEventListener('click', () => {
    const isHidden = els.apiKeyInput.type === 'password';
    els.apiKeyInput.type = isHidden ? 'text' : 'password';
    els.toggleKeyBtn.textContent = isHidden ? '隐藏' : '显示';
  });

  // 头部与面板内的列表自动扫描开关双向同步并即时生效
  const syncScanToggle = async (checked) => {
    els.quickScanToggle.checked = checked;
    els.autoScanInput.checked = checked;
    const cfg = collectFullConfig();
    cfg.autoScanEnabled = checked;
    await persistConfig(cfg, checked ? '已开启列表自动扫描' : '已关闭列表自动扫描');
  };

  els.quickScanToggle.addEventListener('change', () => {
    void syncScanToggle(els.quickScanToggle.checked);
  });

  els.autoScanInput.addEventListener('change', () => {
    void syncScanToggle(els.autoScanInput.checked);
  });

  /**
   * 向当前活动的 Outlook 标签页派发列表扫描相关动作
   */
  async function sendActionToActiveOutlookTab(payload, successMsg) {
    try {
      const tabs = await chrome.tabs.query({ active: true, currentWindow: true });
      const tab = Array.isArray(tabs) ? tabs[0] : null;
      if (!tab || typeof tab.id !== 'number') {
        setStatus(els.scanActionStatus, '未找到活动标签页', 'err');
        return;
      }
      chrome.tabs.sendMessage(tab.id, payload, () => {
        if (chrome.runtime.lastError) {
          setStatus(els.scanActionStatus, '请先切换或刷新 Outlook 网页版标签页', 'err');
          return;
        }
        setStatus(els.scanActionStatus, successMsg, 'ok');
      });
    } catch (err) {
      setStatus(els.scanActionStatus, err && err.message ? err.message : '发送指令失败', 'err');
    }
  }

  els.preloadNowBtn.addEventListener('click', async () => {
    const cfg = collectFullConfig();
    await persistConfig(cfg, '配置已保存');
    await sendActionToActiveOutlookTab(
      { type: 'OGA_PRELOAD_SCAN', maxItems: cfg.preloadMaxItems || 80 },
      '已触发下方列表预扫（请看页面右下角进度提示）'
    );
  });

  els.clearScanCacheBtn.addEventListener('click', async () => {
    const cfg = collectFullConfig();
    await persistConfig(cfg, '配置已保存');
    await sendActionToActiveOutlookTab(
      { type: 'OGA_CLEAR_SCAN_CACHE' },
      '已清空缓存并触发重新扫描'
    );
  });

  // 测试连接
  els.testConnBtn.addEventListener('click', () => {
    const cfg = collectFullConfig();
    els.testConnBtn.disabled = true;
    setStatus(els.testStatusText, '正在测试接口连通性...');

    chrome.runtime.sendMessage({ type: 'TEST_CONNECTION', config: cfg }, (resp) => {
      els.testConnBtn.disabled = false;
      if (chrome.runtime.lastError) {
        setStatus(els.testStatusText, `通信失败：${chrome.runtime.lastError.message}`, 'err');
        return;
      }
      if (resp && resp.ok) {
        setStatus(els.testStatusText, `连接成功（${resp.latencyMs}ms）：${resp.preview}`, 'ok');
      } else {
        setStatus(els.testStatusText, (resp && resp.error) || '连接测试失败', 'err');
      }
    });
  });

  // 保存配置
  els.saveBtn.addEventListener('click', async () => {
    const cfg = collectFullConfig();
    await persistConfig(cfg, '配置已保存并立即生效');
  });

  // 恢复默认（保留当前已输入的各厂商 API Key，防止误删密钥）
  els.resetBtn.addEventListener('click', async () => {
    captureCurrentProviderFields(activeProviderInUi);
    const preservedKeys = {
      gemini: workingConfig.providerConfigs.gemini.apiKey,
      deepseek: workingConfig.providerConfigs.deepseek.apiKey,
      openai: workingConfig.providerConfigs.openai.apiKey
    };
    const nextCfg = mergeConfig(DEFAULT_CONFIG);
    for (const k of Object.keys(preservedKeys)) {
      nextCfg.providerConfigs[k].apiKey = preservedKeys[k];
    }
    renderAllFields(nextCfg);
    await persistConfig(nextCfg, '已恢复默认参数（保留 API Key）');
  });

  // 初始化加载
  chrome.storage.local.get('ogaConfig', (res) => {
    const cfg = mergeConfig(res && res.ogaConfig ? res.ogaConfig : {});
    renderAllFields(cfg);
  });
})();
