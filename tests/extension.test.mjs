import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const require = createRequire(import.meta.url);
const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, '..');

const ThreadParser = require(path.join(ROOT, 'thread-parser.js'));
const LLMUtils = require(path.join(ROOT, 'llm-utils.js'));
const Formatter = require(path.join(ROOT, 'formatter.js'));

test('manifest.json 符合 MV3 与必要权限规范，且所有引用文件均存在', () => {
  const manifestPath = path.join(ROOT, 'manifest.json');
  const manifest = JSON.parse(fs.readFileSync(manifestPath, 'utf8'));

  assert.equal(manifest.manifest_version, 3);
  assert.ok(manifest.permissions.includes('contextMenus'));
  assert.ok(manifest.permissions.includes('storage'));
  assert.ok(manifest.permissions.includes('activeTab'));
  assert.ok(manifest.host_permissions.includes('https://generativelanguage.googleapis.com/*'));
  assert.ok(manifest.commands && manifest.commands['open-assistant'], '应定义 open-assistant 快捷键命令');
  assert.equal(manifest.commands['open-assistant'].suggested_key.default, 'Alt+G');

  const csMatches = manifest.content_scripts[0].matches;
  assert.ok(csMatches.includes('https://outlook.office.com/*'));
  assert.ok(csMatches.includes('https://outlook.office365.com/*'));
  assert.ok(csMatches.includes('https://outlook.live.com/*'));

  const referencedFiles = [
    manifest.background.service_worker,
    manifest.action.default_popup,
    ...Object.values(manifest.icons),
    ...Object.values(manifest.action.default_icon),
    ...manifest.content_scripts.flatMap((cs) => [...(cs.js || []), ...(cs.css || [])])
  ];

  for (const rel of referencedFiles) {
    const abs = path.join(ROOT, rel);
    assert.ok(fs.existsSync(abs), `缺少引用的扩展文件: ${rel}`);
    assert.ok(fs.statSync(abs).size > 0, `文件为空: ${rel}`);
  }
});

test('formatter.js 文本规范化：剥离意外 Markdown 并整理换行', () => {
  const raw = [
    '```text',
    '## 您好',
    '',
    '',
    '',
    '感谢您的来信，以下是**核心进展**：',
    '- 第一项：完成接口联调',
    '* 第二项：补充 `formatter.js` 测试',
    '',
    '此致',
    '敬礼',
    '```'
  ].join('\r\n');

  const normalized = Formatter.normalizeEmailText(raw);
  assert.ok(!normalized.includes('```'));
  assert.ok(!normalized.includes('##'));
  assert.ok(!normalized.includes('**'));
  assert.ok(!normalized.includes('`'));
  assert.ok(!/\n{3,}/.test(normalized), '连续空行应被折叠为最多两个换行符');
  assert.ok(normalized.includes('• 第一项：完成接口联调'));
  assert.ok(normalized.includes('• 第二项：补充 formatter.js 测试'));
});

test('formatter.js HTML 生成：转义特殊字符、保留缩进、统一字体行高且不硬编码颜色', () => {
  const input = '张老师您好：\n\n  请查收 <report@example.com> & 附件。\n\t缩进行';
  const html = Formatter.textToOutlookHtml(input, {
    fontFamily: '"Microsoft YaHei", "Segoe UI", sans-serif',
    fontSize: '11pt',
    lineHeight: '1.6'
  });

  assert.match(html, /^<div style="font-family: 'Microsoft YaHei', 'Segoe UI', sans-serif; font-size: 11pt; line-height: 1\.6; margin: 0; padding: 0;">张老师您好：<\/div>/);
  assert.ok(html.includes('><br></div>'), '空行应输出为带样式的 <div><br></div>');
  assert.ok(html.includes('&lt;report@example.com&gt; &amp; 附件。'));
  assert.ok(html.includes('&nbsp;&nbsp;请查收'));
  assert.ok(html.includes('&nbsp;&nbsp;&nbsp;&nbsp;缩进行'));
  assert.ok(!/\bcolor\s*:/i.test(html), '不应硬编码字体颜色，以兼容深色模式与收件人主题');
});

test('formatter.js 边界检测：准确识别 #Signature、#divRplyFwdMsg 与虚线签名分隔符', () => {
  const makeNode = ({ id = '', tagName = 'DIV', textContent = '', attrs = {}, children = [] } = {}) => ({
    nodeType: 1,
    id,
    tagName,
    textContent,
    childNodes: children,
    getAttribute(name) {
      return attrs[name] ?? null;
    },
    querySelector(sel) {
      if (sel.includes('#Signature') && children.some((c) => c.id === 'Signature')) {
        return children.find((c) => c.id === 'Signature');
      }
      return null;
    }
  });

  const draftLine = makeNode({ textContent: '已有草稿' });
  const sigNode = makeNode({ id: 'Signature', textContent: '张三\n某学院' });
  const replyDivider = makeNode({ id: 'divRplyFwdMsg', textContent: 'Original Message' });
  const editorWithSig = makeNode({ children: [draftLine, sigNode, replyDivider] });

  assert.equal(Formatter.findDraftCutoffNode(editorWithSig), sigNode);
  assert.equal(Formatter.extractDraftBeforeCutoff(editorWithSig), '已有草稿');

  const dashedSig = makeNode({ textContent: '-----------' });
  const editorWithDashedSig = makeNode({ children: [makeNode({ textContent: '正文内容' }), dashedSig] });
  assert.equal(Formatter.findDraftCutoffNode(editorWithDashedSig), dashedSig);

  const plainEditor = makeNode({ children: [makeNode({ textContent: '只有正文' })] });
  assert.equal(Formatter.findDraftCutoffNode(plainEditor), null);
  assert.equal(Formatter.extractDraftBeforeCutoff(plainEditor), '只有正文');
});

test('formatter.js 光标书签捕获/恢复与直插当前光标位置（insert-at-caret）', () => {
  class MockNode {
    constructor(nodeType, nodeValue = '') {
      this.nodeType = nodeType;
      this.nodeValue = nodeValue;
      this.parentNode = null;
      this.childNodes = [];
    }
    get textContent() {
      if (this.nodeType === 3) {
        return this.nodeValue;
      }
      return this.childNodes.map((c) => c.textContent).join('');
    }
    contains(target) {
      if (target === this) {
        return true;
      }
      return this.childNodes.some((c) => c.contains(target));
    }
    appendChild(child) {
      child.parentNode = this;
      this.childNodes.push(child);
      return child;
    }
    insertBefore(newNode, refNode) {
      if (!refNode) {
        return this.appendChild(newNode);
      }
      const idx = this.childNodes.indexOf(refNode);
      newNode.parentNode = this;
      if (idx === -1) {
        this.childNodes.push(newNode);
      } else {
        this.childNodes.splice(idx, 0, newNode);
      }
      return newNode;
    }
  }

  class MockElement extends MockNode {
    constructor(tagName, id = '') {
      super(1);
      this.tagName = tagName;
      this.id = id;
      this.events = [];
      this.focused = false;
    }
    getAttribute() {
      return null;
    }
    querySelector() {
      return null;
    }
    focus() {
      this.focused = true;
    }
    dispatchEvent(ev) {
      this.events.push(ev.type);
    }
  }

  const editor = new MockElement('DIV');
  const line1 = new MockElement('DIV');
  const text1 = new MockNode(3, '开头草稿：');
  line1.appendChild(text1);
  const line2 = new MockElement('DIV');
  const text2 = new MockNode(3, '结尾继续。');
  line2.appendChild(text2);
  const sig = new MockElement('DIV', 'Signature');
  sig.appendChild(new MockNode(3, '--\n署名'));
  editor.appendChild(line1);
  editor.appendChild(line2);
  editor.appendChild(sig);

  const selectionState = { ranges: [], rangeCount: 0 };
  const makeRange = () => ({
    startContainer: editor,
    startOffset: 0,
    endContainer: editor,
    endOffset: 0,
    collapsed: true,
    setStart(node, off) {
      this.startContainer = node;
      this.startOffset = off;
      this.collapsed = this.startContainer === this.endContainer && this.startOffset === this.endOffset;
    },
    setEnd(node, off) {
      this.endContainer = node;
      this.endOffset = off;
      this.collapsed = this.startContainer === this.endContainer && this.startOffset === this.endOffset;
    },
    collapse(toStart) {
      if (toStart) {
        this.endContainer = this.startContainer;
        this.endOffset = this.startOffset;
      } else {
        this.startContainer = this.endContainer;
        this.startOffset = this.endOffset;
      }
      this.collapsed = true;
    },
    selectNodeContents(node) {
      this.startContainer = node;
      this.startOffset = 0;
      this.endContainer = node;
      this.endOffset = node.childNodes.length;
      this.collapsed = this.endOffset === 0;
    },
    setEndBefore(node) {
      const idx = node.parentNode.childNodes.indexOf(node);
      this.endContainer = node.parentNode;
      this.endOffset = idx;
      this.collapsed = false;
    },
    setStartAfter() {},
    deleteContents() {},
    createContextualFragment(html) {
      const frag = new MockNode(11);
      const plain = html.replace(/<[^>]+>/g, '');
      const div = new MockElement('DIV');
      div.appendChild(new MockNode(3, plain));
      frag.appendChild(div);
      frag.lastChild = div;
      return frag;
    },
    insertNode(frag) {
      const insertedNodes = [...frag.childNodes];
      if (this.startContainer.nodeType === 3) {
        const orig = this.startContainer.nodeValue;
        const left = orig.slice(0, this.startOffset);
        const right = orig.slice(this.startOffset);
        this.startContainer.nodeValue = left;
        const parent = this.startContainer.parentNode;
        const ref = parent.childNodes[parent.childNodes.indexOf(this.startContainer) + 1] || null;
        for (const n of insertedNodes) {
          parent.insertBefore(n, ref);
        }
        if (right) {
          parent.insertBefore(new MockNode(3, right), ref);
        }
      } else {
        const ref = this.startContainer.childNodes[this.startOffset] || null;
        for (const n of insertedNodes) {
          this.startContainer.insertBefore(n, ref);
        }
      }
    }
  });

  const mockDoc = {
    createElement: (tag) => new MockElement(tag),
    createRange: makeRange,
    execCommand: null,
    defaultView: null
  };
  const mockWin = {
    getSelection: () => ({
      get rangeCount() {
        return selectionState.ranges.length;
      },
      getRangeAt: (i) => selectionState.ranges[i],
      removeAllRanges: () => {
        selectionState.ranges = [];
      },
      addRange: (r) => {
        selectionState.ranges = [r];
      }
    }),
    InputEvent: class InputEvent {
      constructor(type) {
        this.type = type;
      }
    },
    Event: class Event {
      constructor(type) {
        this.type = type;
      }
    }
  };
  mockDoc.defaultView = mockWin;
  editor.ownerDocument = mockDoc;

  const prevDocument = globalThis.document;
  globalThis.document = mockDoc;
  try {
    // 1. 光标位于 text1 第 2 个字符后（“开头|草稿：”）
    const caretRange = makeRange();
    caretRange.setStart(text1, 2);
    caretRange.setEnd(text1, 2);

    const bookmark = Formatter.captureCaretBookmark(editor, caretRange);
    assert.deepEqual(bookmark, { startOffset: 2, endOffset: 2 });

    const restored = Formatter.restoreCaretBookmark(editor, bookmark);
    assert.equal(restored.startContainer, text1);
    assert.equal(restored.startOffset, 2);

    // 2. 通过 insert-at-caret 直接注入到光标位置
    const res = Formatter.injectHtmlIntoEditor(editor, '<div>[插入正文]</div>', {
      mode: 'insert-at-caret',
      savedRange: caretRange
    });
    assert.equal(res.ok, true);
    assert.equal(editor.focused, true);
    assert.equal(line1.textContent, '开头[插入正文]草稿：');
    assert.equal(line2.textContent, '结尾继续。');
    assert.ok(sig.textContent.includes('署名'));
    assert.deepEqual(editor.events, ['input', 'change']);
  } finally {
    globalThis.document = prevDocument;
  }
});

test('llm-utils.js 请求构建：正确适配 Gemini、DeepSeek（含 reasoner）与 OpenAI 兼容接口', () => {
  // 1. Gemini 官方格式
  const geminiReq = LLMUtils.buildProviderRequest(
    {
      provider: 'gemini',
      apiKey: 'dummy-gemini-key',
      baseUrl: 'https://generativelanguage.googleapis.com/',
      model: 'gemini-3.8-flash'
    },
    { systemPrompt: 'sys', userPrompt: 'usr', expectJson: true, temperature: 0.2 }
  );
  assert.equal(
    geminiReq.url,
    'https://generativelanguage.googleapis.com/v1beta/models/gemini-3.8-flash:generateContent'
  );
  assert.equal(geminiReq.headers['x-goog-api-key'], 'dummy-gemini-key');
  assert.equal(geminiReq.body.systemInstruction.parts[0].text, 'sys');
  assert.equal(geminiReq.body.generationConfig.responseMimeType, 'application/json');

  // 2. DeepSeek Reasoner 应跳过 temperature 与 response_format
  const dsReasonerReq = LLMUtils.buildProviderRequest(
    {
      provider: 'deepseek',
      apiKey: 'dummy-ds-key',
      baseUrl: 'https://api.deepseek.com',
      model: 'deepseek-reasoner'
    },
    { systemPrompt: 'sys', userPrompt: 'usr', expectJson: true, temperature: 0.3 }
  );
  assert.equal(dsReasonerReq.url, 'https://api.deepseek.com/chat/completions');
  assert.equal(dsReasonerReq.headers.Authorization, 'Bearer dummy-ds-key');
  assert.equal(dsReasonerReq.body.temperature, undefined);
  assert.equal(dsReasonerReq.body.response_format, undefined);

  // 3. OpenAI 兼容本地端点允许免 Key 且不重复拼接 /chat/completions
  const localReq = LLMUtils.buildProviderRequest(
    {
      provider: 'openai',
      apiKey: '',
      baseUrl: 'http://localhost:11434/v1/chat/completions',
      model: 'qwen2.5:14b'
    },
    { systemPrompt: 'sys', userPrompt: 'usr', expectJson: false, temperature: 0.4 }
  );
  assert.equal(localReq.url, 'http://localhost:11434/v1/chat/completions');
  assert.equal(localReq.headers.Authorization, undefined);
  assert.equal(localReq.body.temperature, 0.4);
});

test('llm-utils.js 响应提取与邮件扫描 JSON 鲁棒解析', () => {
  // 过滤 Gemini thought 思考分片
  const geminiText = LLMUtils.extractTextFromProviderResponse('gemini', {
    candidates: [
      {
        content: {
          parts: [
            { text: 'internal thought...', thought: true },
            { text: '您好，请查收回复。' }
          ]
        }
      }
    ]
  });
  assert.equal(geminiText, '您好，请查收回复。');

  // 解析带 Markdown 代码块和前后说明文字的 JSON
  const rawScanOut = [
    '分析完成，结果如下：',
    '```json',
    '{"results":[{"id":"m1","important":true,"priority":"high","reason":"导师催交项目结题材料"},{"id":"m2","important":false,"priority":"low","reason":"每周产品营销简报"}]}',
    '```'
  ].join('\n');

  const parsed = LLMUtils.parseImportantScanResponse(rawScanOut, [
    { id: 'm1' },
    { id: 'm2' },
    { id: 'm3' }
  ]);
  assert.equal(parsed.length, 3);
  assert.equal(parsed[0].id, 'm1');
  assert.equal(parsed[0].important, true);
  assert.equal(parsed[0].category, 'urgent');
  assert.equal(parsed[0].priority, 'high');
  assert.equal(parsed[0].reason, '导师催交项目结题材料');
  assert.equal(parsed[0].badges[0].type, 'urgent');
  assert.equal(parsed[1].important, false);
  assert.equal(parsed[2].important, false);
});

test('llm-utils.js 局部草稿润色提示词明确禁止擅自补全称呼与落款', () => {
  const partial = LLMUtils.buildPolishPrompt(
    '这周三我刚好有课，能不能换个时间',
    { subject: '组会时间调整' },
    {},
    '改写得更加礼貌正式',
    true
  );
  assert.ok(partial.systemPrompt.includes('局部片段'));
  assert.ok(partial.systemPrompt.includes('不要擅自补充额外的开篇称呼或结尾落款'));
  assert.ok(partial.userPrompt.includes('改写得更加礼貌正式'));

  const merged = LLMUtils.mergeConfig({ shortcut: 'Ctrl+Shift+G' });
  assert.equal(merged.shortcut, 'Ctrl+Shift+G');
  assert.equal(LLMUtils.mergeConfig({}).shortcut, 'Alt+G');
});

test('thread-parser.js 多轮往来拆解：兼容顶部回复、底部 > 回复与阅读区正倒序卡片，精准锁定回复对象', () => {
  // 场景 1：典型的多次往返顶部回复链（最新在最上面，且中间夹杂“我自己”发出的回复）
  const topPostedChain = [
    '张老师，预算表第3项差旅费还需要补充明细说明，麻烦今天下班前发我。',
    '',
    '-----原始邮件-----',
    '发件人: 张三 <zhangsan@example.edu.cn>',
    '发送时间: 2026年11月25日 14:20',
    '收件人: Alice WANG 王芳 <alice.wang@example.edu.cn>',
    '主题: 回复：项目预算审核',
    '',
    '王老师好，初版预算表已上传系统，请您查收。',
    '',
    '-----原始邮件-----',
    '发件人: Alice WANG 王芳 <alice.wang@example.edu.cn>',
    '发送时间: 2026年11月24日 09:30',
    '收件人: 张三 <zhangsan@example.edu.cn>',
    '主题: 项目预算审核',
    '',
    '请各位周三前提交初版预算表。'
  ].join('\n');

  const topAnalysis = ThreadParser.analyzeEmailThread(
    {
      subject: '回复：项目预算审核',
      sender: 'Alice WANG 王芳 <alice.wang@example.edu.cn>',
      quotedChainText: topPostedChain,
      composeTo: ['Alice WANG 王芳 <alice.wang@example.edu.cn>']
    },
    { selfIdentity: '张三 <zhangsan@example.edu.cn>' }
  );

  assert.equal(topAnalysis.turnCount, 3);
  assert.ok(topAnalysis.chronologicalTurns[0].body.includes('周三前提交初版预算表'), '第1封应为最早邮件');
  assert.equal(topAnalysis.chronologicalTurns[1].isFromSelf, true, '第2封应识别为我自己发出的邮件');
  assert.ok(topAnalysis.targetTurn.body.includes('差旅费还需要补充明细说明'), '目标待回邮件应锁定最新来信');
  assert.equal(topAnalysis.replyToRecipient, 'Alice WANG 王芳 <alice.wang@example.edu.cn>');
  assert.equal(topAnalysis.detectedLanguage, 'zh');

  // 场景 2：国外学者常见的底部回复（最新回复写在 > 引用块的最下面！）
  const bottomPostedChain = [
    'On Nov 25, 2026, at 10:15 AM, Zhang San <zhangsan@example.edu.cn> wrote:',
    '> Dear Prof. Miller,',
    '> Could we schedule our call for Thursday at 9 AM UTC?',
    '> Best, Zhang San',
    '',
    'Dear Dr. Zhang,',
    'Thursday 9 AM UTC conflicts with my lecture. Would Friday at 10 AM UTC work instead?',
    'Best,',
    'Prof. Miller'
  ].join('\n');

  const bottomAnalysis = ThreadParser.analyzeEmailThread(
    {
      subject: 'Re: Collaboration Meeting',
      sender: 'Prof. Miller <miller@example.edu>',
      quotedChainText: bottomPostedChain
    },
    { selfIdentity: 'zhangsan@example.edu.cn' }
  );

  assert.equal(bottomAnalysis.turnCount, 2);
  assert.equal(bottomAnalysis.chronologicalTurns[0].isFromSelf, true, '被 > 引用的旧邮件应归属我自己');
  assert.ok(bottomAnalysis.targetTurn.body.includes('Friday at 10 AM UTC'), '最新待回内容应锁定最下方的底部回复');
  assert.equal(bottomAnalysis.replyToRecipient, 'Prof. Miller <miller@example.edu>');
  assert.equal(bottomAnalysis.detectedLanguage, 'en');

  // 场景 3：阅读区多卡片，无论“最新在顶”还是“最新在底”均输出一致的时间正序与目标邮件
  const cardsBottomNewest = [
    { sender: 'Prof. Wang <wang@edu.cn>', timeStr: '2026-11-24 10:00', body: '第一封：请提交开题报告。' },
    { sender: '我 <me@edu.cn>', timeStr: '2026-11-25 11:00', body: '第二封：王老师好，已提交初稿。' },
    { sender: 'Prof. Wang <wang@edu.cn>', timeStr: '2026-11-26 09:05', body: '第三封：第二章实验设计需补充对照组。' }
  ];
  const cardsTopNewest = [...cardsBottomNewest].reverse();

  const resBottom = ThreadParser.analyzeEmailThread({ cards: cardsBottomNewest }, { selfIdentity: 'me@edu.cn' });
  const resTop = ThreadParser.analyzeEmailThread({ cards: cardsTopNewest }, { selfIdentity: 'me@edu.cn' });

  assert.equal(resBottom.targetTurn.body, '第三封：第二章实验设计需补充对照组。');
  assert.equal(resTop.targetTurn.body, '第三封：第二章实验设计需补充对照组。');
  assert.equal(resTop.chronologicalTurns[0].body, '第一封：请提交开题报告。');
  assert.equal(resTop.replyToRecipient, 'Prof. Wang <wang@edu.cn>');
});

test('中英文模板、称呼空行补齐、独立字体行高与自带签名档去重测试', () => {
  // 1. 英文来信自动匹配英文模板 + 检测到自带签名档时不重复输出 [Your Name]
  const enPrompt = LLMUtils.buildReplyPrompt(
    {
      subject: 'Re: Keynote Invitation',
      composeTo: ['Prof. Emily Clark <eclark@stanford.edu>'],
      quotedChainText: 'Dear Colleague,\nCould you confirm your talk title by Friday?\nBest, Emily',
      hasEditorSignature: true
    },
    {},
    ''
  );
  assert.equal(enPrompt.targetLanguage, 'en');
  assert.ok(enPrompt.systemPrompt.includes('natural, idiomatic English'));
  assert.ok(enPrompt.systemPrompt.includes('DO NOT append "[Your Name]"'));
  assert.ok(enPrompt.userPrompt.includes('Prof. Emily Clark <eclark@stanford.edu>'));

  // 2. 中文来信自动匹配中文模板 + 无签名档时保留完整中文落款规范
  const zhPrompt = LLMUtils.buildReplyPrompt(
    {
      subject: '回复：元旦假期值班确认',
      composeTo: ['Alice WANG 王芳'],
      quotedChainText: '各位老师好，请确认元旦值班排班表是否有冲突。',
      hasEditorSignature: false
    },
    {},
    ''
  );
  assert.equal(zhPrompt.targetLanguage, 'zh');
  assert.ok(zhPrompt.systemPrompt.includes('简体中文'));
  assert.ok(zhPrompt.systemPrompt.includes('祝好！'));
  assert.ok(zhPrompt.userPrompt.includes('Alice WANG 王芳'));

  // 3. 称呼后漏写空行时自动补齐空行，且中英文分别采用各自排版参数
  assert.equal(
    Formatter.normalizeEmailText('刘老师您好：\n收到您的通知。'),
    '刘老师您好：\n\n收到您的通知。'
  );
  assert.equal(
    Formatter.normalizeEmailText('Dear Prof. Clark,\nThank you for your kind invitation.'),
    'Dear Prof. Clark,\n\nThank you for your kind invitation.'
  );

  const mergedCfg = LLMUtils.mergeConfig({});
  const zhTypo = Formatter.detectEditorTypography(null, mergedCfg, 'zh');
  const enTypo = Formatter.detectEditorTypography(null, mergedCfg, 'en');
  assert.ok(zhTypo.fontFamily.includes('Microsoft YaHei'));
  assert.equal(zhTypo.lineHeight, '1.6');
  assert.ok(enTypo.fontFamily.includes('Calibri'));
  assert.equal(enTypo.lineHeight, '1.5');
});

test('多色分类打标、特定人物 0ms 快筛、发票跳过与扫描加速模型路由测试', () => {
  const cfg = {
    vipContacts: '王芳, 李主任, prof.chen@example.edu',
    scanFastMode: 'auto',
    enabledScanCategories: { urgent: true, todo: true, vip: true, invoice: true }
  };

  // 1. 0ms 本地规则：发件人命中 VIP -> vipHit=true，且不跳过大模型以便叠加紧急/待办标签
  const vipSenderEval = LLMUtils.evaluateLocalEmailRules(
    { sender: 'Alice WANG 王芳', subject: '关于本周五结题材料', preview: '请务必于周五前提交' },
    cfg
  );
  assert.equal(vipSenderEval.vipHit, true);
  assert.equal(vipSenderEval.vipShortLabel, '王芳');
  assert.equal(vipSenderEval.skipLlm, false);

  // 2. 0ms 本地规则：正文提及 VIP + 提及发票词时也不跳过大模型
  const vipMentionEval = LLMUtils.evaluateLocalEmailRules(
    { sender: '财务助理', subject: '报销电子发票说明', preview: '李主任要求核对以下明细' },
    cfg
  );
  assert.equal(vipMentionEval.vipHit, true);
  assert.equal(vipMentionEval.invoiceHit, true);
  assert.equal(vipMentionEval.skipLlm, false);

  // 3. 0ms 本地规则：纯购物发票无需调用大模型，直接绿标且 skipLlm=true
  const pureInvoiceEval = LLMUtils.evaluateLocalEmailRules(
    { sender: '京东商城', subject: '您的增值税电子发票已开具', preview: '订单确认及发票下载链接' },
    cfg
  );
  assert.equal(pureInvoiceEval.vipHit, false);
  assert.equal(pureInvoiceEval.invoiceHit, true);
  assert.equal(pureInvoiceEval.skipLlm, true);
  assert.equal(pureInvoiceEval.localCategory, 'invoice');

  // 4. 0ms 本地规则：纯验证码直接秒过
  const otpEval = LLMUtils.evaluateLocalEmailRules(
    { sender: 'Account Security', subject: 'Your verification code is 492011', preview: 'One-time passcode' },
    cfg
  );
  assert.equal(otpEval.skipLlm, true);
  assert.equal(otpEval.localCategory, 'none');

  // 5. 解析紧凑索引 JSON 并支持【特定人物 + 紧急重要】双标签叠加及分类开关过滤
  const compactJson = JSON.stringify({
    r: [
      { i: 0, c: 'urgent', v: true, m: '李主任催交结题材料' },
      { i: 1, c: 'todo', v: false, m: '需填写周报表格' },
      { i: 2, c: 'invoice', v: false, m: '亚马逊电子发票' }
    ]
  });
  const items = [
    { id: 'a1', sender: '李主任', subject: '紧急：项目结题', preview: '今天提交' },
    { id: 'a2', sender: '行政部', subject: '本周工时填报', preview: '请周五前填写' },
    { id: 'a3', sender: 'Amazon', subject: 'Your Order Receipt', preview: 'Invoice attached' }
  ];
  const res = LLMUtils.parseImportantScanResponse(compactJson, items, cfg);
  assert.deepEqual(
    res[0].badges.map((b) => b.type),
    ['vip', 'urgent']
  );
  assert.equal(res[0].badges[0].label, '李主任');
  assert.equal(res[1].badges[0].type, 'todo');
  assert.equal(res[2].badges[0].type, 'invoice');

  // 禁用 invoice 分类开关后，购物发票不再渲染绿标
  const noInvoiceRes = LLMUtils.parseImportantScanResponse(compactJson, items, {
    ...cfg,
    enabledScanCategories: { urgent: true, todo: true, vip: true, invoice: false }
  });
  assert.equal(noInvoiceRes[2].important, false);
  assert.equal(noInvoiceRes[2].badges.length, 0);

  // 6. 列表扫描高速模型路由（重型/推理模型自动切轻量模型并保留回退）
  const dsFast = LLMUtils.resolveScanProviderConfig({
    provider: 'deepseek',
    scanFastMode: 'auto',
    providerConfigs: { deepseek: { apiKey: 'dummy-ds-1', model: 'deepseek-reasoner' } }
  });
  assert.equal(dsFast.model, 'deepseek-chat');
  assert.equal(dsFast.fallbackModel, 'deepseek-reasoner');

  const geminiFast = LLMUtils.resolveScanProviderConfig({
    provider: 'gemini',
    scanFastMode: 'auto',
    providerConfigs: {
      gemini: {
        apiKey: 'dummy-gemini-1',
        baseUrl: 'https://generativelanguage.googleapis.com',
        model: 'gemini-4-carbon'
      }
    }
  });
  assert.equal(geminiFast.model, 'gemini-3.5-flash-lite');
  assert.equal(geminiFast.fallbackModel, 'gemini-4-carbon');
});
