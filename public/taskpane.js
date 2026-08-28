/* global Office, PowerPoint, MarkdownRenderer, SlideDiff */

(() => {
  "use strict";

  const STORAGE_KEY = "kimiInPowerPoint.settings.v1";
  const DEFAULT_SETTINGS = {
    apiKey: "",
    baseUrl: "https://api.moonshot.cn/v1",
    model: "kimi-k2-0905-preview",
    temperature: 0.3
  };

  const state = {
    officeReady: false,
    settings: Object.assign({}, DEFAULT_SETTINGS),
    currentSlideInfo: {
      index: 1,
      total: 1,
      title: "",
      content: "",
      notes: "",
      shapes: []
    },
    conversation: [],
    abortController: null,
    generatedDeck: null,
    currentPolishResult: null,
    toastTimer: null
  };

  const $ = (id) => document.getElementById(id);
  const $$ = (selector, root = document) => Array.from(root.querySelectorAll(selector));

  // --- Settings Management ---
  function loadSettings() {
    try {
      const saved = JSON.parse(localStorage.getItem(STORAGE_KEY) || "{}");
      state.settings = Object.assign({}, DEFAULT_SETTINGS, saved);
    } catch (_e) {
      state.settings = Object.assign({}, DEFAULT_SETTINGS);
    }

    const tempVal = (state.settings.temperature !== undefined && state.settings.temperature !== null)
      ? state.settings.temperature
      : 0.3;

    $("settingApiKey").value = state.settings.apiKey || "";
    $("settingBaseUrl").value = state.settings.baseUrl || DEFAULT_SETTINGS.baseUrl;
    $("settingModel").value = state.settings.model || DEFAULT_SETTINGS.model;
    $("settingTemperature").value = Number(tempVal);
    $("tempDisplay").textContent = String(tempVal);
    updateModelBadge();
  }

  function saveSettings() {
    state.settings = {
      apiKey: $("settingApiKey").value.trim(),
      baseUrl: $("settingBaseUrl").value.trim() || DEFAULT_SETTINGS.baseUrl,
      model: $("settingModel").value || DEFAULT_SETTINGS.model,
      temperature: Number($("settingTemperature").value)
    };
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state.settings));
    updateModelBadge();
    closeSettings();
    showToast("配置已保存在本机浏览器");
  }

  function updateModelBadge() {
    let name = state.settings.model || "kimi-k2";
    if (name.indexOf("kimi-k2") !== -1) name = "kimi-k2";
    else if (name.indexOf("kimi-for-coding") !== -1) name = "kimi-coding";
    else if (name.indexOf("moonshot-v1-8k") !== -1) name = "v1-8k";
    else if (name.indexOf("moonshot-v1-32k") !== -1) name = "v1-32k";
    else if (name.indexOf("moonshot-v1-128k") !== -1) name = "v1-128k";
    $("currentModelBadge").textContent = name;
    $("currentModelBadge").title = "当前生效模型: " + state.settings.model;
  }

  function openSettings() {
    $("settingsModal").classList.add("open");
  }

  function closeSettings() {
    $("settingsModal").classList.remove("open");
  }

  function showToast(msg) {
    const el = $("toastContainer");
    el.textContent = msg;
    el.classList.add("show");
    if (state.toastTimer) clearTimeout(state.toastTimer);
    state.toastTimer = setTimeout(() => {
      el.classList.remove("show");
    }, 2400);
  }

  // --- Office.js & PowerPoint Context ---
  async function initOffice() {
    if (typeof Office !== "undefined" && Office.onReady) {
      try {
        const info = await Office.onReady();
        if (info && info.host === Office.HostType.PowerPoint) {
          state.officeReady = true;
          $("connectionStatus").textContent = "已连接 PowerPoint";
          $("connectionStatus").style.color = "#34d399";
          await refreshSlideInfo();
          return;
        }
      } catch (err) {
        console.warn("Office onReady warning:", err);
      }
    }
    state.officeReady = false;
    $("connectionStatus").textContent = "独立网页模式 (Office 预览)";
    $("connectionStatus").style.color = "#38bdf8";
    $("slideIndicator").textContent = "第 1 页 / 共 5 页 (预览)";
  }

  async function refreshSlideInfo() {
    if (!state.officeReady || typeof PowerPoint === "undefined") {
      state.currentSlideInfo = {
        index: 1,
        total: 5,
        title: "企业 AI 战略与业务创新规划",
        content: "1. 聚焦大模型与 Agent 工作流赋能\n2. 打造自主研发与专有场景深度融合\n3. 实现全业务链路降本增效与智能化升级",
        notes: "各位领导、同事大家好，今天由我来汇报企业 AI 战略规划。"
      };
      updateSlideInfoUI();
      return;
    }

    try {
      await PowerPoint.run(async (context) => {
        const presentation = context.presentation;
        const slides = presentation.slides;
        slides.load("items");
        
        const selectedSlides = presentation.getSelectedSlides();
        selectedSlides.load("items");
        
        await context.sync();

        const totalCount = slides.items.length;
        let activeIndex = 1;
        let activeSlide = null;

        if (selectedSlides.items && selectedSlides.items.length > 0) {
          activeSlide = selectedSlides.items[0];
          for (let i = 0; i < slides.items.length; i++) {
            if (slides.items[i].id === activeSlide.id) {
              activeIndex = i + 1;
              break;
            }
          }
        } else if (slides.items.length > 0) {
          activeSlide = slides.items[0];
          activeIndex = 1;
        }

        let slideTitle = "";
        let slideTexts = [];
        let slideNotes = "";

        if (activeSlide) {
          const shapes = activeSlide.shapes;
          shapes.load("items");
          await context.sync();

          for (let shape of shapes.items) {
            try {
              const textFrame = shape.textFrame;
              textFrame.load("hasText");
              await context.sync();
              if (textFrame.hasText) {
                const textRange = textFrame.textRange;
                textRange.load("text");
                await context.sync();
                const txt = (textRange.text || "").trim();
                if (txt) {
                  if (!slideTitle && txt.length < 35 && txt.indexOf("\n") === -1) {
                    slideTitle = txt;
                  } else {
                    slideTexts.push(txt);
                  }
                }
              }
            } catch (_shapeErr) {
              // Skip non-text shape
            }
          }
        }

        state.currentSlideInfo = {
          index: activeIndex,
          total: totalCount || 1,
          title: slideTitle || ("第 " + activeIndex + " 页幻灯片"),
          content: slideTexts.join("\n\n") || slideTitle || "(当前页面暂无文本内容)",
          notes: slideNotes
        };

        updateSlideInfoUI();
      });
    } catch (e) {
      console.warn("Failed to inspect PowerPoint slides:", e);
    }
  }

  function updateSlideInfoUI() {
    $("slideIndicator").textContent = "第 " + state.currentSlideInfo.index + " 页 / 共 " + state.currentSlideInfo.total + " 页";
    const previewBox = $("currentSlidePreviewBox");
    if (previewBox) {
      let previewText = "【标题】" + state.currentSlideInfo.title + "\n\n【正文内容】\n" + state.currentSlideInfo.content;
      if (state.currentSlideInfo.notes) {
        previewText += "\n\n【演讲备注】\n" + state.currentSlideInfo.notes;
      }
      previewBox.textContent = previewText;
    }
  }

  // --- PowerPoint Native Action Helpers ---
  async function insertFormattedSlide(slideData) {
    const title = slideData.title;
    const subtitle = slideData.subtitle;
    const bullets = slideData.bullets;
    const cards = slideData.cards;
    const notes = slideData.notes;

    if (!state.officeReady || typeof PowerPoint === "undefined") {
      showToast("已生成幻灯片预览: " + (title || "新幻灯片"));
      return;
    }

    try {
      await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        const newSlide = slides.add();
        await context.sync();

        // 1. Add Title Textbox
        const titleBox = newSlide.shapes.addTextBox(title || "演示文稿标题", {
          left: 40,
          top: 30,
          width: 640,
          height: 50
        });
        titleBox.textFrame.textRange.font.size = 24;
        titleBox.textFrame.textRange.font.bold = true;
        titleBox.textFrame.textRange.font.color = "#0f172a";
        titleBox.textFrame.textRange.font.name = "Microsoft YaHei";

        // 2. Add Subtitle / Category
        if (subtitle) {
          const subBox = newSlide.shapes.addTextBox(subtitle, {
            left: 40,
            top: 75,
            width: 640,
            height: 25
          });
          subBox.textFrame.textRange.font.size = 12;
          subBox.textFrame.textRange.font.color = "#64748b";
          subBox.textFrame.textRange.font.name = "Microsoft YaHei";
        }

        // 3. Layout specific components
        if (Array.isArray(cards) && cards.length > 0) {
          const cardCount = Math.min(cards.length, 4);
          const gap = 16;
          const totalWidth = 640;
          const cardWidth = (totalWidth - (cardCount - 1) * gap) / cardCount;
          const cardHeight = 240;
          const cardTop = 110;

          for (let i = 0; i < cardCount; i++) {
            const cardLeft = 40 + i * (cardWidth + gap);
            const cardData = cards[i];
            const cardTitle = typeof cardData === "string" ? cardData : (cardData.title || ("要点 0" + (i+1)));
            const cardDesc = typeof cardData === "string" ? "" : (cardData.desc || (cardData.points || []).join("\n• "));

            const cardBg = newSlide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
              left: cardLeft,
              top: cardTop,
              width: cardWidth,
              height: cardHeight
            });
            cardBg.fill.setSolidColor("#f8fafc");
            cardBg.lineFormat.color = "#cbd5e1";
            cardBg.lineFormat.weight = 1;

            const cardText = newSlide.shapes.addTextBox(cardTitle + "\n\n" + cardDesc, {
              left: cardLeft + 10,
              top: cardTop + 10,
              width: cardWidth - 20,
              height: cardHeight - 20
            });
            cardText.textFrame.textRange.font.size = 12;
            cardText.textFrame.textRange.font.color = "#334155";
            cardText.textFrame.textRange.font.name = "Microsoft YaHei";
            cardText.textFrame.wordWrap = true;
          }
        } else if (Array.isArray(bullets) && bullets.length > 0) {
          const mainBox = newSlide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
            left: 40,
            top: 110,
            width: 640,
            height: 250
          });
          mainBox.fill.setSolidColor("#f8fafc");
          mainBox.lineFormat.color = "#e2e8f0";

          const textContent = bullets.map(b => "•  " + b).join("\n\n");
          const bodyBox = newSlide.shapes.addTextBox(textContent, {
            left: 60,
            top: 130,
            width: 600,
            height: 210
          });
          bodyBox.textFrame.textRange.font.size = 14;
          bodyBox.textFrame.textRange.font.color = "#1e293b";
          bodyBox.textFrame.textRange.font.name = "Microsoft YaHei";
          bodyBox.textFrame.wordWrap = true;
        }

        if (notes && newSlide.notes && newSlide.notes.speakerNotes) {
          try {
            newSlide.notes.speakerNotes.textRange.text = notes;
          } catch (_notesErr) {}
        }

        await context.sync();
      });
      await refreshSlideInfo();
    } catch (e) {
      console.error("Failed to insert formatted slide:", e);
        assistantBubble.innerHTML = '<p style="color:#ef4444;">⚠️ 发生错误: ' + err.message + '</p>';
    }
  }

  async function applyToCurrentSlide(content) {
    if (!state.officeReady || typeof PowerPoint === "undefined") {
      showToast("内容已应用 (预览)");
      return;
    }

    try {
      await PowerPoint.run(async (context) => {
        const selectedSlides = context.presentation.getSelectedSlides();
        selectedSlides.load("items");
        await context.sync();

        if (!selectedSlides.items || selectedSlides.items.length === 0) {
          showToast("未检测到当前选中的幻灯片");
          return;
        }

        const slide = selectedSlides.items[0];
        const textBox = slide.shapes.addTextBox(content, {
          left: 40,
          top: 120,
          width: 640,
          height: 240
        });
        textBox.textFrame.textRange.font.size = 14;
        textBox.textFrame.textRange.font.color = "#0f172a";
        textBox.textFrame.textRange.font.name = "Microsoft YaHei";
        textBox.textFrame.wordWrap = true;

        await context.sync();
      });
      await refreshSlideInfo();
      showToast("已成功写入当前幻灯片");
    } catch (e) {
      console.error("Failed to update current slide:", e);
      showToast("操作失败: " + e.message);
    }
  }

  async function insertSmartComponent(type) {
    if (!state.officeReady || typeof PowerPoint === "undefined") {
      showToast("已插入 " + type + " 组件 (预览)");
      return;
    }

    try {
      await PowerPoint.run(async (context) => {
        const selectedSlides = context.presentation.getSelectedSlides();
        selectedSlides.load("items");
        await context.sync();

        const slide = (selectedSlides.items && selectedSlides.items.length > 0)
          ? selectedSlides.items[0]
          : context.presentation.slides.add();

        if (type === "cards_3") {
          const gap = 16;
          const cardWidth = (640 - 2 * gap) / 3;
          for (let i = 0; i < 3; i++) {
            const left = 40 + i * (cardWidth + gap);
            const bg = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
              left, top: 120, width: cardWidth, height: 230
            });
            bg.fill.setSolidColor("#f8fafc");
            bg.lineFormat.color = "#38bdf8";
            bg.lineFormat.weight = 1.5;

            const txt = slide.shapes.addTextBox("0" + (i+1) + " 核心亮点\n\n• 重点说明与落地举措\n• 关键指标与收益预估", {
              left: left + 10, top: 130, width: cardWidth - 20, height: 210
            });
            txt.textFrame.textRange.font.size = 12;
            txt.textFrame.textRange.font.color = "#1e293b";
            txt.textFrame.wordWrap = true;
          }
        } else if (type === "timeline_4") {
          const gap = 12;
          const stepWidth = (640 - 3 * gap) / 4;
          for (let i = 0; i < 4; i++) {
            const left = 40 + i * (stepWidth + gap);
            const badge = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.oval, {
              left: left + stepWidth/2 - 16, top: 120, width: 32, height: 32
            });
            badge.fill.setSolidColor("#ea580c");
            badge.textFrame.textRange.text = String(i+1);
            badge.textFrame.textRange.font.color = "#ffffff";
            badge.textFrame.textRange.font.bold = true;

            const box = slide.shapes.addTextBox("阶段 " + (i+1) + "\n\n• 核心目标达成\n• 里程碑交付", {
              left: left, top: 165, width: stepWidth, height: 180
            });
            box.textFrame.textRange.font.size = 11;
            box.textFrame.textRange.font.color = "#334155";
            box.textFrame.wordWrap = true;
          }
        } else if (type === "comparison") {
          const boxWidth = 310;
          const leftBg = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
            left: 40, top: 120, width: boxWidth, height: 240
          });
          leftBg.fill.setSolidColor("#f1f5f9");
          leftBg.lineFormat.color = "#cbd5e1";
          const leftTxt = slide.shapes.addTextBox("传统模式 / 现有痛点\n\n• 流程冗长耗时\n• 协作割裂低效\n• 维护成本居高不下", {
            left: 50, top: 130, width: boxWidth - 20, height: 220
          });
          leftTxt.textFrame.textRange.font.size = 13;
          leftTxt.textFrame.wordWrap = true;

          const rightBg = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
            left: 370, top: 120, width: boxWidth, height: 240
          });
          rightBg.fill.setSolidColor("#f0fdf4");
          rightBg.lineFormat.color = "#22c55e";
          const rightTxt = slide.shapes.addTextBox("AI 赋能 / 升级方案\n\n• 全自动端到端加速\n• 跨团队无缝协同\n• 降本 60% 与敏捷迭代", {
            left: 380, top: 130, width: boxWidth - 20, height: 220
          });
          rightTxt.textFrame.textRange.font.size = 13;
          rightTxt.textFrame.wordWrap = true;
        } else if (type === "big_stat") {
          const statBg = slide.shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
            left: 40, top: 120, width: 640, height: 230
          });
          statBg.fill.setSolidColor("#0f172a");
          
          const numTxt = slide.shapes.addTextBox("+380% 业务增长", {
            left: 60, top: 140, width: 600, height: 70
          });
          numTxt.textFrame.textRange.font.size = 36;
          numTxt.textFrame.textRange.font.bold = true;
          numTxt.textFrame.textRange.font.color = "#fb923c";

          const subTxt = slide.shapes.addTextBox("通过 AI 与自动化演示流深度整合，实现团队效能跨越式飞跃。", {
            left: 60, top: 220, width: 600, height: 100
          });
          subTxt.textFrame.textRange.font.size = 16;
          subTxt.textFrame.textRange.font.color = "#e2e8f0";
          subTxt.textFrame.wordWrap = true;
        } else if (type === "action_table") {
          const table = slide.shapes.addTable(4, 4, {
            left: 40, top: 130, width: 640, height: 200
          });
          table.setCellText(0, 0, "任务项");
          table.setCellText(0, 1, "负责人");
          table.setCellText(0, 2, "完成时间");
          table.setCellText(0, 3, "交付标准");
          
          table.setCellText(1, 0, "AI 模型端点对接");
          table.setCellText(1, 1, "架构组");
          table.setCellText(1, 2, "第 1 周");
          table.setCellText(1, 3, "API 联调通过");
          
          table.setCellText(2, 0, "组件排版引擎落地");
          table.setCellText(2, 1, "前端组");
          table.setCellText(2, 2, "第 2 周");
          table.setCellText(2, 3, "支持 5 种版式");

          table.setCellText(3, 0, "全员内测试点");
          table.setCellText(3, 1, "业务组");
          table.setCellText(3, 2, "第 3 周");
          table.setCellText(3, 3, "覆盖 100+ 场景");
        }

        await context.sync();
      });
      await refreshSlideInfo();
      showToast("已成功插入智能组件");
    } catch (e) {
      console.error("Failed to insert component:", e);
      showToast("插入失败: " + e.message);
    }
  }

  // --- Kimi API Communication & Streaming ---
  async function callKimiStream(options) {
    const messages = options.messages;
    const onChunk = options.onChunk;
    const onDone = options.onDone;
    const onError = options.onError;

    if (!state.settings.apiKey) {
      openSettings();
      throw new Error("请先在「设置」中填写你的 Kimi API Key");
    }

    state.abortController = new AbortController();
    $("stopStreamBtn").style.display = "inline-flex";
    $("sendMessageBtn").disabled = true;

    let fullContent = "";

    try {
      const response = await fetch("/api/chat", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          apiKey: state.settings.apiKey,
          baseUrl: state.settings.baseUrl,
          model: state.settings.model,
          temperature: state.settings.temperature,
          messages: messages,
          stream: true
        }),
        signal: state.abortController.signal
      });

      if (!response.ok) {
        const err = await response.json().catch(() => ({}));
        throw new Error(err.error || ("HTTP 错误: " + response.status));
      }

      const reader = response.body.getReader();
      const decoder = new TextDecoder("utf-8");
      let buffer = "";

      while (true) {
        const readResult = await reader.read();
        if (readResult.done) break;

        buffer += decoder.decode(readResult.value, { stream: true });
        const lines = buffer.split("\n");
        buffer = lines.pop() || "";

        for (const line of lines) {
          const trimmed = line.trim();
          if (!trimmed || trimmed.startsWith(":")) continue;
          if (trimmed === "data: [DONE]") continue;
          if (trimmed.startsWith("data: ")) {
            try {
              const data = JSON.parse(trimmed.substring(6));
              const delta = (data.choices && data.choices[0] && data.choices[0].delta && data.choices[0].delta.content) ? data.choices[0].delta.content : "";
              if (delta) {
                fullContent += delta;
                onChunk(fullContent);
              }
            } catch (_jsonErr) {}
          }
        }
      }

      onDone(fullContent);
    } catch (e) {
      if (e.name === "AbortError") {
        onDone(fullContent || "(已停止生成)");
      } else {
        onError(e);
      }
    } finally {
      state.abortController = null;
      $("stopStreamBtn").style.display = "none";
      $("sendMessageBtn").disabled = false;
    }
  }

  // --- Tab 1: Chat UI Actions ---
  function appendChatMessage(role, content) {
    const list = $("chatMessagesList");
    const item = document.createElement("div");
    item.className = "message-item " + role;

    const bubble = document.createElement("div");
        '  <div class="message-bubble">',
    bubble.innerHTML = role === "user"
      ? "<p>" + MarkdownRenderer.escape(content) + "</p>"
      : MarkdownRenderer.render(content);

    item.appendChild(bubble);

    if (role === "assistant") {
      const actions = document.createElement("div");
      actions.className = "message-actions";
      actions.innerHTML = [
        '<button class="action-pill-btn primary btn-apply-to-slide" title="将此内容插入当前幻灯片">⚡ 插入当前页</button>',
        '<button class="action-pill-btn btn-create-new-slide" title="以此内容新建幻灯片">➕ 新建幻灯片</button>',
        '<button class="action-pill-btn btn-copy-msg" title="复制文本">📋 复制</button>'
      ].join("");

      actions.querySelector(".btn-apply-to-slide").onclick = () => {
        applyToCurrentSlide(content);
      };
      actions.querySelector(".btn-create-new-slide").onclick = () => {
        insertFormattedSlide({
          title: state.currentSlideInfo.title || "AI 生成幻灯片",
          bullets: content.split("\n").map(l => l.replace(/^[-*•]\s*/, "").trim()).filter(Boolean),
          notes: ""
        });
      };
      actions.querySelector(".btn-copy-msg").onclick = () => {
        navigator.clipboard.writeText(content);
        showToast("已复制到剪贴板");
      };

      item.appendChild(actions);
    }

    list.appendChild(item);
    list.scrollTop = list.scrollHeight;
    return bubble;
  }

  async function handleSendMessage() {
    const input = $("chatInput");
    const userText = input.value.trim();
    if (!userText) return;

    input.value = "";
    appendChatMessage("user", userText);

    let contextNote = "";
    if ($("cbIncludeCurrentSlide").checked && state.currentSlideInfo.content) {
      contextNote += "\n【当前幻灯片信息 (第" + state.currentSlideInfo.index + "/" + state.currentSlideInfo.total + "页)】\n标题: " + state.currentSlideInfo.title + "\n内容:\n" + state.currentSlideInfo.content + "\n";
    }

    const messages = [
      {
        role: "system",
        content: "你是一个专业的 PowerPoint 演示文稿设计与内容规划专家（Kimi in PowerPoint）。你的目标是帮助用户提炼金句、设计 3-4 卡片排版、规划演进时间线、对比矩阵、撰写专业演讲逐字稿（Speaker Notes）以及一键生成整套 PPT。请始终输出结构精炼、排版优美、层次分明的高质量中文演示文稿内容。"
      },
      ...state.conversation,
      {
        role: "user",
        content: contextNote ? (userText + "\n\n[附带上下文]\n" + contextNote) : userText
      }
    ];

    const assistantBubble = appendChatMessage("assistant", "思考中...");

    await callKimiStream({
      messages: messages,
      onChunk: (full) => {
        assistantBubble.innerHTML = MarkdownRenderer.render(full);
        $("chatMessagesList").scrollTop = $("chatMessagesList").scrollHeight;
      },
      onDone: (full) => {
        assistantBubble.innerHTML = MarkdownRenderer.render(full);
        state.conversation.push({ role: "user", content: userText });
        state.conversation.push({ role: "assistant", content: full });
      },
      onError: (err) => {
        assistantBubble.innerHTML = '<p style="color:#ef4444;">⚠️ 发生错误: ' + err.message + '</p>';
      }
    });
  }

  // --- Tab 2: Generate Deck Actions ---
  async function handleGenerateDeck() {
    const topic = $("genTopicInput").value.trim();
    if (!topic) {
      showToast("请输入演示文稿主题");
      $("genTopicInput").focus();
      return;
    }

    const count = $("genSlideCount").value;
    const style = $("genStyle").value;

    const btn = $("startGenerateDeckBtn");
    btn.disabled = true;
    btn.innerHTML = "<span>⚡ Kimi 正在规划整套 PPT...</span>";

    const systemPrompt = "你是一个顶级演示文稿架构师。请根据用户主题，规划一份 " + count + " 页的专业 PPT 方案。" +
      "输出格式要求：请严格输出一个合法 JSON 数组（必须用 ```json 和 ``` 包裹），每个对象结构如下：\n" +
      "[\n  {\n    \"page\": 1,\n    \"title\": \"幻灯片主标题\",\n    \"subtitle\": \"副标题/分类标签\",\n    \"layout\": \"cards_3\",\n    \"cards\": [\n      { \"title\": \"卡片1标题\", \"desc\": \"卡片1详细要点说明\" },\n      { \"title\": \"卡片2标题\", \"desc\": \"卡片2详细要点说明\" },\n      { \"title\": \"卡片3标题\", \"desc\": \"卡片3详细要点说明\" }\n    ],\n    \"bullets\": [\"核心论点1\", \"核心论点2\", \"核心论点3\"],\n    \"notes\": \"本页幻灯片的演讲者发言逐字稿（Speaker Notes）\"\n  }\n]";

    try {
      const messages = [
        { role: "system", content: systemPrompt },
        { role: "user", content: "主题：" + topic + "\n页数：" + count + "页\n设计风格：" + style }
      ];

      let fullOutput = "";
      await callKimiStream({
        messages: messages,
        onChunk: (chunk) => { fullOutput = chunk; },
        onDone: (chunk) => {
          fullOutput = chunk;
          parseAndRenderDeckOutline(fullOutput);
        },
        onError: (err) => {
          showToast("生成方案失败: " + err.message);
        }
      });
    } finally {
      btn.disabled = false;
      btn.innerHTML = "<span>✨ 生成 PPT 大纲与内容方案</span>";
    }
  }

  function parseAndRenderDeckOutline(rawText) {
    let jsonStr = rawText;
    const match = rawText.match(/```(?:json)?\s*([\s\S]*?)\s*```/);
    if (match) {
      jsonStr = match[1];
    }

    try {
      const slides = JSON.parse(jsonStr);
      if (!Array.isArray(slides)) throw new Error("返回的并非有效数组");

      state.generatedDeck = slides;
      const container = $("outlineCardsList");
      container.innerHTML = "";

      slides.forEach((s, idx) => {
        const card = document.createElement("div");
        card.className = "outline-slide-card";
        
        let bulletsHtml = "";
        if (s.cards && s.cards.length > 0) {
          bulletsHtml = s.cards.map(c => "<li><strong>" + c.title + "</strong>: " + c.desc + "</li>").join("");
        } else if (s.bullets && s.bullets.length > 0) {
          bulletsHtml = s.bullets.map(b => "<li>" + b + "</li>").join("");
        }

        card.innerHTML = [
          '<div class="slide-card-header">',
          '  <span class="slide-num-badge">第 ' + (s.page || idx + 1) + ' 页 (' + (s.layout || "标准") + ')</span>',
          '  <button class="secondary-action-btn btn-insert-single-slide" style="padding:2px 8px; font-size:11px;">➕ 插入此页</button>',
          '</div>',
          '<div class="slide-card-title">' + (s.title || "无标题") + '</div>',
          s.subtitle ? ('<div class="slide-card-subtitle">' + s.subtitle + '</div>') : '',
          '<ul class="slide-bullets-list">' + bulletsHtml + '</ul>',
          s.notes ? ('<div class="slide-notes-box">🎙 <strong>讲稿备注</strong>：' + s.notes + '</div>') : ''
        ].join("");

        card.querySelector(".btn-insert-single-slide").onclick = () => {
          insertFormattedSlide(s);
        };

        container.appendChild(card);
      });

      $("generatedOutlineSection").style.display = "block";
      showToast("已成功规划 " + slides.length + " 页演示方案");
    } catch (e) {
      console.warn("JSON parsing failed, rendering as raw text:", e);
      showToast("大纲已生成，请在下方预览");
      $("outlineCardsList").innerHTML = '<div style="padding:10px; font-size:12px; white-space:pre-wrap;">' + rawText + '</div>';
      $("generatedOutlineSection").style.display = "block";
    }
  }

  async function handleBatchCreateSlides() {
    if (!state.generatedDeck || !Array.isArray(state.generatedDeck)) {
      showToast("请先生成大纲方案");
      return;
    }

    const btn = $("batchCreateSlidesBtn");
    btn.disabled = true;
    btn.innerHTML = "<span>🚀 正在批量创建 PPT...</span>";

    try {
      for (let i = 0; i < state.generatedDeck.length; i++) {
        const slide = state.generatedDeck[i];
        btn.innerHTML = "<span>🚀 正在创建第 " + (i+1) + "/" + state.generatedDeck.length + " 页...</span>";
        await insertFormattedSlide(slide);
      }
      showToast("🎉 成功创建全部 " + state.generatedDeck.length + " 页幻灯片！");
    } catch (e) {
      showToast("创建过程中出错: " + e.message);
    } finally {
      btn.disabled = false;
      btn.innerHTML = "<span>🚀 一键创建整套 PPT</span>";
    }
  }

  // --- Tab 3: Polish / Optimizer Actions ---
  async function handlePolishAction(actionType) {
    const originalText = state.currentSlideInfo.content;
    if (!originalText || originalText.indexOf("暂无文本") !== -1) {
      showToast("当前幻灯片暂无文本内容，请先在 PPT 中添加文字或刷新读取");
      return;
    }

    showToast("Kimi 正在重塑当前幻灯片...");

    let instruction = "";
    if (actionType === "cards_3") {
      instruction = "请将以下文本提炼为 3 个并列论点卡片，每个卡片包含：精炼标题（6字以内）和 2 条核心说明。";
    } else if (actionType === "timeline_4") {
      instruction = "请将以下文本重构为 4 个阶段演进或实施步骤的流程时间线。";
    } else if (actionType === "comparison") {
      instruction = "请将以下内容重构成左右对比结构（如 Before vs After 或 传统方式 vs AI 赋能）。";
    } else if (actionType === "big_stat") {
      instruction = "请从以下文本中提取 1 个最震撼的数字指标/突破，并提炼一段金句大字报。";
    } else if (actionType === "speaker_notes") {
      instruction = "请为本页幻灯片撰写一段口语化、生动自信的专业演讲逐字稿（Speaker Notes）。";
    } else if (actionType === "smart_table") {
      instruction = "请将以下文本内容整理为一个结构化的多维对比表格（Markdown Table 格式）。";
    }

    const messages = [
      {
        role: "system",
        content: "你是一个精通 PPT 视觉重塑的专家。请根据指令重构文本，输出精炼、排版考究的结果。"
      },
      {
        role: "user",
        content: "指令：" + instruction + "\n\n原始幻灯片内容：\n" + originalText
      }
    ];

    await callKimiStream({
      messages: messages,
      onChunk: (_c) => {},
      onDone: (newText) => {
        state.currentPolishResult = newText;
        const diffHtml = SlideDiff.renderDiffHtml(originalText, newText);
        $("polishDiffContainer").innerHTML = diffHtml;
        $("polishResultCard").style.display = "block";
        showToast("重塑完成，可在下方对比并应用");
      },
      onError: (err) => {
        showToast("重塑失败: " + err.message);
      }
    });
  }

  // --- Dynamic Model Loading ---
  async function refreshModels() {
    if (!state.settings.apiKey) {
      showToast("请先输入 API Key");
      return;
    }

    const btn = $("btnRefreshModels");
    btn.textContent = "🔄 刷新中...";
    btn.disabled = true;

    try {
      const res = await fetch("/api/models", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          apiKey: state.settings.apiKey,
          baseUrl: state.settings.baseUrl
        })
      });

      if (!res.ok) {
        const data = await res.json().catch(() => ({}));
        throw new Error(data.error || ("HTTP " + res.status));
      }

      const data = await res.json();
      const select = $("settingModel");
      select.innerHTML = "";

      (data.data || []).forEach(m => {
        const opt = document.createElement("option");
        opt.value = m.id;
        opt.textContent = m.id;
        if (m.id === state.settings.model) opt.selected = true;
        select.appendChild(opt);
      });

      showToast("成功获取 " + data.data.length + " 个在线模型");
    } catch (e) {
      showToast("获取模型失败: " + e.message);
    } finally {
      btn.textContent = "🔄 刷新在线模型";
      btn.disabled = false;
    }
  }

  // --- UI Event Binding ---
  function initEvents() {
    $$(".tab-btn").forEach(btn => {
      btn.onclick = () => {
        $$(".tab-btn").forEach(b => b.classList.remove("active"));
        $$(".tab-pane").forEach(p => p.classList.remove("active"));
        btn.classList.add("active");
        const tabKey = btn.dataset.tab;
        const targetPane = $("pane-" + tabKey);
        if (targetPane) targetPane.classList.add("active");
      };
    });

    $("openSettingsBtn").onclick = openSettings;
    $("closeSettingsBtn").onclick = closeSettings;
    $("saveSettingsBtn").onclick = saveSettings;
    $("btnRefreshModels").onclick = refreshModels;

    $("settingTemperature").oninput = (e) => {
      $("tempDisplay").textContent = e.target.value;
    };

    $("btnUseMoonshotEndpoint").onclick = () => {
      $("settingBaseUrl").value = "https://api.moonshot.cn/v1";
      $("settingModel").value = "kimi-k2-0905-preview";
    };

    $("btnUseKimiCodingEndpoint").onclick = () => {
      $("settingBaseUrl").value = "https://api.kimi.com/coding/v1";
      $("settingModel").value = "kimi-for-coding";
    };

    $("testConnectionBtn").onclick = async () => {
      saveSettings();
      await refreshModels();
    };

    // Chat events
    $("sendMessageBtn").onclick = handleSendMessage;
    $("chatInput").onkeydown = (e) => {
      if (e.key === "Enter" && !e.shiftKey) {
        e.preventDefault();
        handleSendMessage();
      }
    };
    $("clearChatBtn").onclick = () => {
      state.conversation = [];
      $("chatMessagesList").innerHTML = [
        '<div class="message-item assistant">',
        '  <div class="message-bubble">',
        '    <p>已清空对话记录。请告诉我接下来的 PPT 需求！</p>',
        '  </div>',
        '</div>'
      ].join("");
      showToast("已清空对话");
    };
    $("stopStreamBtn").onclick = () => {
      if (state.abortController) {
        state.abortController.abort();
      }
    };

    // Quick prompt chips
    $$(".prompt-chips-row .chip-btn").forEach(chip => {
      chip.onclick = () => {
        const prompt = chip.dataset.prompt;
        if (prompt) {
          $("chatInput").value = prompt;
          handleSendMessage();
        }
      };
    });

    // Quick topic buttons in Generate Tab
    $$(".quick-topic-btn").forEach(btn => {
      btn.onclick = () => {
        $("genTopicInput").value = btn.dataset.topic;
      };
    });

    $("startGenerateDeckBtn").onclick = handleGenerateDeck;
    $("batchCreateSlidesBtn").onclick = handleBatchCreateSlides;

    // Polish Tab events
    $("readCurrentSlideBtn").onclick = refreshSlideInfo;
    $$(".action-tile-btn").forEach(btn => {
      btn.onclick = () => {
        handlePolishAction(btn.dataset.action);
      };
    });

    $("applyPolishToCurrentBtn").onclick = () => {
      if (state.currentPolishResult) {
        applyToCurrentSlide(state.currentPolishResult);
      };
    };

    $("applyPolishNewSlideBtn").onclick = () => {
      if (state.currentPolishResult) {
        insertFormattedSlide({
          title: state.currentSlideInfo.title + " (重塑版)",
          bullets: state.currentPolishResult.split("\n").map(l => l.replace(/^[-*•]\s*/, "").trim()).filter(Boolean),
          notes: ""
        });
      }
    };

    // Smart components
    $$(".insert-comp-btn").forEach(btn => {
      btn.onclick = () => {
        insertSmartComponent(btn.dataset.comp);
      };
    });
  }

  // --- Initialization ---
  document.addEventListener("DOMContentLoaded", () => {
    loadSettings();
    initEvents();
    initOffice();
  });

})();
