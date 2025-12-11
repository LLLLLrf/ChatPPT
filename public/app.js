const generateForm = document.getElementById('generate-form');
const updateForm = document.getElementById('update-form');
const statusEl = document.getElementById('status');
const slideCountEl = document.getElementById('slide-count');
const slidesTrack = document.getElementById('slides-track');
const thumbsContainer = document.getElementById('slides-thumbs');
const indicatorEl = document.getElementById('slide-indicator');
const prevBtn = document.getElementById('prev-slide');
const nextBtn = document.getElementById('next-slide');
const copyBtn = document.getElementById('copy-current');
const exportHtmlBtn = document.getElementById('export-html-btn');
const exportPptxBtn = document.getElementById('export-pptx-btn');

let currentData = null;
let currentIndex = 0;
let stylesText = '';
let isLoading = false;

fetch('/styles.css')
  .then((res) => res.text())
  .then((text) => {
    stylesText = text;
  })
  .catch(() => {
    stylesText = '';
  });

generateForm.addEventListener('submit', async (event) => {
  event.preventDefault();
  const formData = new FormData(event.target);
  const description = formData.get('description')?.trim();
  const theme = formData.get('theme');

  if (!description) {
    setStatus('请填写描述信息', true);
    return;
  }

  toggleLoading(true);
  setStatus('正在生成 PPT，请稍候…');

  try {
    const response = await fetch('/api/generate', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ description, themeHint: theme }),
    });
    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || '生成失败');
    }
    handleNewSlides(data);
    setStatus('生成完成，可继续微调');
  } catch (err) {
    console.error(err);
    setStatus(err.message, true);
  } finally {
    toggleLoading(false);
  }
});

updateForm.addEventListener('submit', async (event) => {
  event.preventDefault();
  if (!currentData) {
    setStatus('请先生成 PPT', true);
    return;
  }
  const instructions = new FormData(event.target).get('instructions')?.trim();
  if (!instructions) {
    setStatus('请输入要修改的指令', true);
    return;
  }

  toggleLoading(true);
  setStatus('正在依据指令更新…');

  try {
    const response = await fetch('/api/update', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ instructions, slides: currentData }),
    });
    const data = await response.json();
    if (!response.ok) {
      throw new Error(data.error || '更新失败');
    }
    handleNewSlides(data);
    setStatus('修改完成');
    updateForm.reset();
  } catch (err) {
    console.error(err);
    setStatus(err.message, true);
  } finally {
    toggleLoading(false);
  }
});

prevBtn.addEventListener('click', () => {
  if (!currentData) return;
  goToSlide(Math.max(0, currentIndex - 1));
});

nextBtn.addEventListener('click', () => {
  if (!currentData) return;
  const lastIndex = currentData.slides.length - 1;
  goToSlide(Math.min(lastIndex, currentIndex + 1));
});

copyBtn.addEventListener('click', () => {
  const slide = currentData?.slides?.[currentIndex];
  if (!slide) return;
  navigator.clipboard
    .writeText(slideToText(slide))
    .then(() => setStatus(`已复制第 ${currentIndex + 1} 页`))
    .catch(() => setStatus('复制失败', true));
});

exportHtmlBtn.addEventListener('click', () => {
  if (!currentData) return;
  const blob = new Blob([buildExportHtml()], { type: 'text/html' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `ai-ppt-${Date.now()}.html`;
  a.click();
  URL.revokeObjectURL(url);
});

exportPptxBtn.addEventListener('click', () => {
  if (!currentData || !currentData.slides?.length) {
    setStatus('请先生成内容', true);
    return;
  }
  showExportModal();
});

// ============================================================
// 2. 新增：显示导出模式选择弹窗
// ============================================================
function showExportModal() {
  const existing = document.querySelector('.export-modal-overlay');
  if (existing) existing.remove();

  const overlay = document.createElement('div');
  overlay.className = 'export-modal-overlay';
  
  overlay.innerHTML = `
    <div class="export-modal">
      <h3>选择导出格式</h3>
      <div class="export-options">
        <button class="export-option-btn" id="btn-export-hybrid" style="border-color: #8b5cf6; background: #f5f3ff;">
          <strong style="color: #6d28d9;">✨ 混合完美模式 (最佳)</strong>
          <small>背景保留网页特效(图片)，文字生成可编辑对象。既好看又能改。</small>
        </button>
        <button class="export-option-btn" id="btn-export-img">
          <strong>📸 高保真图片模式</strong>
          <small>全页均为图片，效果完全一致，但不可编辑。</small>
        </button>
        <button class="export-option-btn" id="btn-export-edit">
          <strong>📝 纯原生编辑模式</strong>
          <small>纯 PPT 形状和文字，排版重构，适合需要大幅修改内容的场景。</small>
        </button>
      </div>
      <button class="modal-close-btn" id="btn-close-modal">取消</button>
    </div>
  `;
  document.body.appendChild(overlay);

  // 绑定事件
  overlay.querySelector('#btn-export-hybrid').onclick = () => {
    overlay.remove();
    exportPptxHybrid(); // 调用新的混合模式函数
  };
  overlay.querySelector('#btn-export-img').onclick = () => {
    overlay.remove();
    exportPptxAsImage();
  };
  overlay.querySelector('#btn-export-edit').onclick = () => {
    overlay.remove();
    exportPptxAsEditable();
  };
  overlay.querySelector('#btn-close-modal').onclick = () => overlay.remove();
  overlay.onclick = (e) => { if (e.target === overlay) overlay.remove(); };
}

// ============================================================
// 3. 新增：方案 A - 高保真图片模式 (html2canvas)
// ============================================================
async function exportPptxAsImage() {
  try {
    toggleLoading(true);
    setStatus('正在生成高清截图，请勿切换窗口...');

    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_16x9'; 
    pptx.title = 'AI Generated Presentation';

    // 获取所有幻灯片 DOM
    const slideElements = document.querySelectorAll('.slide-canvas');
    const total = slideElements.length;

    for (let i = 0; i < total; i++) {
      setStatus(`正在处理第 ${i + 1} / ${total} 页...`);
      const el = slideElements[i];

      // 临时锁定样式，防止截图时因 transform 偏移
      const originalTransform = el.style.transform;
      el.style.transform = 'none'; 
      
      // 核心截图逻辑
      const canvas = await html2canvas(el, {
        scale: 2,           // 2倍清晰度
        useCORS: true,      // 允许跨域
        backgroundColor: null, 
        logging: false
      });

      // 恢复样式
      el.style.transform = originalTransform;

      const imgData = canvas.toDataURL('image/png');
      const slide = pptx.addSlide();
      
      // 铺满整页
      slide.addImage({
        data: imgData,
        x: 0, y: 0, w: '100%', h: '100%'
      });
    }

    setStatus('正在打包文件...');
    const filename = `AI-Slides-Visual-${Date.now()}.pptx`;
    await pptx.writeFile({ fileName: filename });
    setStatus('✅ 导出成功！');

  } catch (err) {
    console.error(err);
    setStatus('导出失败: ' + err.message, true);
  } finally {
    toggleLoading(false);
  }
}

// ============================================================
// 4. 新增：方案 B - 可编辑文本模式 (原生 PPTX 形状)
// ============================================================
async function exportPptxAsEditable() {
  try {
    toggleLoading(true);
    setStatus('正在解析样式并生成 PPT...');

    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_16x9';
    pptx.title = currentData.topic || 'AI Presentation';

    // --- 辅助工具：颜色清洗 ---
    // PptxGenJS 需要不带 '#' 的 hex 6位颜色。
    // 如果 AI 生成了 rgba 或 3位 hex，这里做一个简单的降级处理
    const sanitizeColor = (colorStr, defaultColor = '000000') => {
      if (!colorStr) return defaultColor;
      // 提取 hex
      const hexMatch = colorStr.match(/#([0-9a-fA-F]{6}|[0-9a-fA-F]{3})/);
      if (hexMatch) {
        let hex = hexMatch[1];
        if (hex.length === 3) {
          hex = hex.split('').map(c => c + c).join('');
        }
        return hex;
      }
      // 如果是 rgba 或者是名字，PptxGenJS 处理不了，我们返回默认深色
      // (为了更完美，实际项目可以使用 tinycolor2 库来转 hex，这里简化处理)
      return defaultColor;
    };

    // 获取全局兜底的主题色
    const globalAccent = sanitizeColor(currentData.theme?.palette?.[0], '6366F1');

    currentData.slides.forEach((slideData, idx) => {
      const slide = pptx.addSlide();

      // --- 1. 样式解析 (核心：复刻网页逻辑) ---
      const styleCfg = slideData.style || {};
      
      // 提取当前页面的主题色 (如果没有单独设置，就用全局的)
      const accentHex = sanitizeColor(styleCfg.accentColor || slideData.accentColor, globalAccent);
      
      // 字体颜色
      const titleColor = sanitizeColor(styleCfg.titleColor, accentHex);
      const bodyColor = sanitizeColor(styleCfg.bodyColor, '1E293B'); // 深灰
      
      // --- 2. 模拟网页背景 (线性渐变) ---
      // 网页逻辑是: linear-gradient(135deg, hexToRgba(accent, 0.18), #ffffff)
      // PPTX 逻辑: 画一个铺满的矩形，使用线性渐变填充
      slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: 0, w: '100%', h: '100%',
        fill: {
          type: 'linear',
          angle: 45, // 对应 css 的 135deg
          colorStops: [
            { color: accentHex, alpha: 15, position: 0 }, // 模拟 0.18 透明度 (15-20%)
            { color: 'FFFFFF', position: 0.6 },           // 过渡到白色
            { color: 'FFFFFF', position: 1.0 }
          ]
        }
      });

      // --- 3. 布局逻辑 (Layout Logic) ---
      // 网页根据 layout class 改变 css grid。我们在 PPT 里用坐标计算模拟。
      const layoutType = (styleCfg.layout || slideData.layout || 'default').toLowerCase();
      const isTextOnly = layoutType.includes('text-only') || layoutType.includes('summary');
      
      // 坐标配置 (单位: 英寸/百分比)
      let textX = '8%', textW = '45%';
      let visualX = '58%', visualW = '34%';
      
      if (isTextOnly) {
        // 纯文本模式：文字居中变宽，隐藏图片区域
        textX = '15%'; 
        textW = '70%';
        visualX = null; // 标记不渲染
      }

      // --- 4. 渲染内容 ---

      // 标题 (颜色动态跟随)
      slide.addText(slideData.title || '无标题', {
        x: '8%', y: '8%', w: '84%', h: '12%',
        fontSize: 32,
        fontFace: 'Microsoft YaHei',
        color: titleColor, // 使用 AI 生成的颜色
        bold: true,
        valign: 'bottom'
      });

      // 副标题
      if (slideData.subtitle) {
        slide.addText(slideData.subtitle, {
          x: '8%', y: '20%', w: '84%', h: '6%',
          fontSize: 16,
          fontFace: 'Microsoft YaHei',
          color: sanitizeColor(styleCfg.subtitleColor, '64748B'),
          italic: true
        });
      }

      // 正文列表
      if (slideData.bullets && slideData.bullets.length) {
        const bullets = slideData.bullets.map(t => ({ 
          text: t, 
          options: { breakLine: true } 
        }));
        
        slide.addText(bullets, {
          x: textX, y: '30%', w: textW, h: '55%',
          fontSize: 18,
          fontFace: 'Microsoft YaHei',
          color: bodyColor,
          bullet: { type: 'bullet', color: accentHex }, // 子弹头也用主题色
          lineSpacing: 32,
          valign: 'top'
        });
      }

      // 视觉区域 (如果有且不是纯文本模式)
      if (visualX) {
        // 画一个装饰性的半透明框，颜色跟随主题
        slide.addShape(pptx.ShapeType.roundRect, {
          x: visualX, y: '32%', w: visualW, h: '45%',
          fill: { color: accentHex, alpha: 90 }, // 10% 不透明度
          line: { color: accentHex, width: 1, dashType: 'lgDash' },
          rectRadius: 0.1
        });

        // 提示文字
        slide.addText(slideData.visualIdea || '配图区域', {
          x: visualX, y: '32%', w: visualW, h: '45%',
          color: accentHex,
          fontSize: 14,
          align: 'center',
          valign: 'middle'
        });
      }

      // --- 5. 装饰元素 (页脚/页码) ---
      
      // 底部装饰条 (使用主题色)
      slide.addShape(pptx.ShapeType.rect, {
        x: 0, y: '96%', w: '100%', h: '4%',
        fill: { color: accentHex }
      });

      // 页码 (白色，因为在装饰条上)
      slide.addText(`${idx + 1}`, {
        x: '92%', y: '96%', w: '5%', h: '4%',
        fontSize: 11,
        color: 'FFFFFF',
        bold: true,
        align: 'center',
        valign: 'middle'
      });
      
      // 备注 (如果在装饰条上方)
      slide.addText(slideData.notes ? `备注：${slideData.notes}` : '', {
        x: '2%', y: '92%', w: '80%', h: '4%',
        fontSize: 9,
        color: '94A3B8'
      });

      if (slideData.notes) slide.addNotes(slideData.notes);
    });

    setStatus('正在打包文件...');
    const filename = `AI-PPT-${currentData.theme?.name || 'Export'}-${Date.now()}.pptx`;
    await pptx.writeFile({ fileName: filename });
    setStatus('✅ 导出成功！');

  } catch (err) {
    console.error(err);
    setStatus('导出失败: ' + err.message, true);
  } finally {
    toggleLoading(false);
  }
}

// ============================================================
// 5. 新增：混合模式 (背景截图 + 可编辑文字)
// ============================================================
async function exportPptxHybrid() {
  try {
    toggleLoading(true);
    setStatus('正在进行图层分离与合成...');

    const pptx = new PptxGenJS();
    pptx.layout = 'LAYOUT_16x9';
    pptx.title = currentData.topic || 'AI Hybrid Presentation';

    // 获取 DOM 节点用于提取背景
    const slideElements = document.querySelectorAll('.slide-canvas');
    
    // 颜色清洗工具
    const sanitizeColor = (colorStr, defaultColor = '000000') => {
      if (!colorStr) return defaultColor;
      const hexMatch = colorStr.match(/#([0-9a-fA-F]{6}|[0-9a-fA-F]{3})/);
      return hexMatch ? hexMatch[0] : defaultColor; // 保留 # 供 PptxGenJS 文本使用(部分API支持)或去除
    };
    // PptxGenJS 的 hex 不需要 #
    const safeHex = (c) => sanitizeColor(c).replace('#', '');

    for (let i = 0; i < slideElements.length; i++) {
      setStatus(`正在处理第 ${i + 1} / ${slideElements.length} 页 (分离图层)...`);
      
      const originalEl = slideElements[i];
      const slideData = currentData.slides[i];
      const styleCfg = slideData.style || {};

      // --- 步骤 A: 生成背景图 (使用 html2canvas) ---
      
      // 1. 克隆节点，避免修改屏幕上看到的内容
      const clone = originalEl.cloneNode(true);
      // 必须将 clone 放入文档流才能截图，但我们可以把它藏起来
      clone.style.position = 'fixed';
      clone.style.top = '-9999px';
      clone.style.left = '-9999px';
      clone.style.width = originalEl.offsetWidth + 'px';
      clone.style.height = originalEl.offsetHeight + 'px';
      document.body.appendChild(clone);

      // 2. 隐藏前景文字内容，只保留 CSS 背景、渐变、噪点层
      // 我们找到 .canvas-content 并将其内容透明化，或者直接把里面的文字设为 opacity 0
      const content = clone.querySelector('.canvas-content');
      if (content) {
        // 保持容器存在(撑开高度)，但隐藏内部所有子元素
        Array.from(content.children).forEach(child => {
           child.style.opacity = '0'; 
        });
      }

      // 3. 截图 (只截取背景)
      const canvas = await html2canvas(clone, {
        scale: 2,
        useCORS: true,
        logging: false,
        backgroundColor: null
      });

      // 4. 清理克隆节点
      document.body.removeChild(clone);

      // 5. 创建 PPT 页面并设置背景
      const slide = pptx.addSlide();
      const bgData = canvas.toDataURL('image/png');
      
      // 将截图作为背景图铺满
      slide.addImage({
        data: bgData,
        x: 0, y: 0, w: '100%', h: '100%'
      });

      // --- 步骤 B: 叠加可编辑文字 (使用 PptxGenJS) ---
      // 这里的布局逻辑与之前的“可编辑模式”类似，但不需要画背景矩形了

      const layoutType = (styleCfg.layout || slideData.layout || 'default').toLowerCase();
      const isTextOnly = layoutType.includes('text-only') || layoutType.includes('summary');
      
      // 提取文字颜色 (需要与背景有对比度，通常直接用 styleCfg 里的即可)
      // 注意：因为背景是截图，包含了复杂的渐变，我们尽量使用 styleCfg 里定义的颜色，
      // 因为网页里已经是配好色的。
      const titleColor = safeHex(styleCfg.titleColor || '#0f172a');
      const bodyColor = safeHex(styleCfg.bodyColor || '#334155');
      const accentColor = safeHex(styleCfg.accentColor || currentData.theme?.palette?.[0] || '6366F1');

      // 坐标定义 (根据网页布局微调)
      let textX = '8%', textW = '45%';
      let visualX = '58%', visualW = '34%';
      
      if (isTextOnly) {
        textX = '10%'; textW = '80%';
        visualX = null;
      }

      // 1. 标题
      slide.addText(slideData.title || '', {
        x: '8%', y: '8%', w: '84%', h: '12%',
        fontSize: 32,
        fontFace: 'Microsoft YaHei',
        color: titleColor,
        bold: true,
        valign: 'bottom'
      });

      // 2. 副标题
      if (slideData.subtitle) {
        slide.addText(slideData.subtitle, {
          x: '8%', y: '21%', w: '84%', h: '6%',
          fontSize: 16,
          fontFace: 'Microsoft YaHei',
          color: safeHex(styleCfg.subtitleColor) || bodyColor,
          italic: true
        });
      }

      // 3. 正文列表
      if (slideData.bullets && slideData.bullets.length) {
        const bullets = slideData.bullets.map(t => ({ 
          text: t, 
          options: { breakLine: true } 
        }));
        
        slide.addText(bullets, {
          x: textX, y: '30%', w: textW, h: '55%',
          fontSize: 18,
          fontFace: 'Microsoft YaHei',
          color: bodyColor,
          bullet: { type: 'bullet', color: accentColor },
          lineSpacing: 32,
          valign: 'top'
        });
      }

      // 4. 视觉建议区 (保留一个透明的可点击区域，方便用户替换图片)
      // 虽然背景图里可能已经截取了视觉区的底色框，但我们再加一个透明框
      // 方便用户选中这个区域粘贴自己的图片
      if (visualX) {
        slide.addText(slideData.visualIdea || '点击此处插入图片', {
          x: visualX, y: '32%', w: visualW, h: '45%',
          fontSize: 14,
          color: accentColor,
          align: 'center',
          valign: 'middle',
          shape: pptx.ShapeType.rect,
          fill: { color: 'FFFFFF', alpha: 99 }, // 几乎全透明，只是为了让鼠标能点中
          line: { color: accentColor, width: 1, dashType: 'dash' } // 虚线框提示
        });
      }

      // 5. 备注
      if (slideData.notes) {
        slide.addNotes(slideData.notes);
      }
      
      // 页码 (不需要画了，因为背景截图里已经包含了网页右下角的页码)
      // 如果你想保持页码可编辑，可以在 CSS 截图前隐藏页码，然后在这里用 addText 加上
    }

    setStatus('正在打包混合模式 PPT...');
    const filename = `AI-PPT-Hybrid-${Date.now()}.pptx`;
    await pptx.writeFile({ fileName: filename });
    setStatus('✅ 混合模式导出成功！');

  } catch (err) {
    console.error(err);
    setStatus('导出失败: ' + err.message, true);
  } finally {
    toggleLoading(false);
  }
}

function handleNewSlides(data) {
  currentData = data;
  currentIndex = 0;
  renderSlides();
}

function renderSlides() {
  const slides = currentData?.slides || [];
  slideCountEl.textContent = slides.length
    ? `共 ${slides.length} 页`
    : '暂无内容';

  slidesTrack.innerHTML = '';
  thumbsContainer.innerHTML = '';

  if (!slides.length) {
    indicatorEl.textContent = '0 / 0';
    slidesTrack.style.setProperty('--slide-offset', '0%');
    thumbsContainer.innerHTML =
      '<p class="thumb-empty">生成完成后在此快速跳页</p>';
    updateNavState();
    return;
  }

  slides.forEach((slide, idx) => {
    const canvasFragment = document
      .getElementById('slide-canvas-template')
      .content.cloneNode(true);
    const canvas = canvasFragment.querySelector('.slide-canvas');
    const contentEl = canvasFragment.querySelector('.canvas-content');
    const titleEl = canvasFragment.querySelector('.canvas-title');
    const subtitleEl = canvasFragment.querySelector('.canvas-subtitle');
    const bulletsEl = canvasFragment.querySelector('.canvas-bullets');
    const visualEl = canvasFragment.querySelector('.canvas-visual');
    const notesEl = canvasFragment.querySelector('.canvas-notes');

    const styleCfg = slide.style || {};
    const accent =
      styleCfg.accentColor || slide.accentColor || currentData?.theme?.palette?.[0] || '#6366f1';
    const background =
      styleCfg.background ||
      slide.background ||
      `linear-gradient(135deg, ${hexToRgba(accent, 0.18)}, #ffffff)`;
    const fontFamily =
      styleCfg.fontFamily ||
      slide.fontFamily ||
      currentData?.theme?.fontFamily ||
      "Inter, 'PingFang SC', 'Microsoft Yahei', sans-serif";
    contentEl.style.fontFamily = fontFamily;

    const layoutClass = sanitizeLayout(styleCfg.layout || slide.layout);
    if (layoutClass) {
      canvas.classList.add(`layout-${layoutClass}`);
    }

    canvas.style.background = background;
    titleEl.textContent = slide.title || `第 ${idx + 1} 页`;
    titleEl.style.color = styleCfg.titleColor || accent;
    if (styleCfg.titleSize) {
      titleEl.style.fontSize = withUnit(styleCfg.titleSize);
    }
    if (styleCfg.titleWeight) {
      titleEl.style.fontWeight = styleCfg.titleWeight;
    }

    subtitleEl.textContent = slide.subtitle || slide.layout || '';
    subtitleEl.style.color = styleCfg.subtitleColor || 'rgba(15, 23, 42, 0.7)';
    if (styleCfg.subtitleSize) {
      subtitleEl.style.fontSize = withUnit(styleCfg.subtitleSize);
    }

    bulletsEl.innerHTML = '';
    (slide.bullets || []).forEach((item) => {
      const li = document.createElement('li');
      li.textContent = item;
      bulletsEl.appendChild(li);
    });
    if (!bulletsEl.children.length) {
      const li = document.createElement('li');
      li.textContent = '添加一些要点以增强信息密度';
      li.style.opacity = 0.5;
      bulletsEl.appendChild(li);
    }
    bulletsEl.style.color = styleCfg.bodyColor || '#0b1120';
    if (styleCfg.bodySize) {
      bulletsEl.style.fontSize = withUnit(styleCfg.bodySize);
    }

    visualEl.textContent = slide.visualIdea || '视觉建议：自定义插图或图表';
    visualEl.style.borderColor =
      styleCfg.visualBorderColor || hexToRgba(accent, 0.4);
    visualEl.style.background =
      styleCfg.visualBackground || 'rgba(255, 255, 255, 0.65)';
    visualEl.style.color = styleCfg.visualColor || '#0f172a';
    if (styleCfg.visualSize) {
      visualEl.style.fontSize = withUnit(styleCfg.visualSize);
    }

    notesEl.textContent = slide.notes
      ? `演讲者备注：${slide.notes}`
      : '演讲者备注：暂无';
    notesEl.style.color = styleCfg.notesColor || 'rgba(15, 23, 42, 0.7)';
    if (styleCfg.notesSize) {
      notesEl.style.fontSize = withUnit(styleCfg.notesSize);
    }

    canvas.dataset.index = idx;
    slidesTrack.appendChild(canvasFragment);

    const thumbFragment = document
      .getElementById('slide-thumb-template')
      .content.cloneNode(true);
    const thumb = thumbFragment.querySelector('.slide-thumb');
    thumb.dataset.index = idx;
    thumb.querySelector('.thumb-index').textContent = `#${idx + 1}`;
    thumb.querySelector('.thumb-title').textContent =
      slide.title || '未命名幻灯片';
    thumb.addEventListener('click', () => goToSlide(idx));
    thumbsContainer.appendChild(thumbFragment);
  });

  goToSlide(0);
}

function goToSlide(index) {
  if (!currentData || !currentData.slides?.length) return;
  currentIndex = index;
  const offset = -100 * currentIndex;
  slidesTrack.style.setProperty('--slide-offset', `${offset}%`);
  indicatorEl.textContent = `${currentIndex + 1} / ${currentData.slides.length}`;
  updateThumbActive();
  updateNavState();
}

function updateThumbActive() {
  const thumbs = thumbsContainer.querySelectorAll('.slide-thumb');
  thumbs.forEach((thumb) => {
    const idx = Number(thumb.dataset.index);
    thumb.classList.toggle('active', idx === currentIndex);
  });
}

function sanitizeLayout(layout) {
  if (!layout || typeof layout !== 'string') return '';
  return layout.toLowerCase().trim().replace(/\s+/g, '-');
}

function slideToText(slide) {
  return [
    slide.title,
    slide.subtitle,
    ...(slide.bullets || []),
    slide.visualIdea ? `视觉建议：${slide.visualIdea}` : '',
    slide.notes ? `备注：${slide.notes}` : '',
  ]
    .filter(Boolean)
    .join('\n');
}

function setStatus(message, isError = false) {
  statusEl.textContent = message || '';
  statusEl.classList.toggle('error', Boolean(isError));
}

function toggleLoading(loading) {
  isLoading = loading;
  generateForm.querySelector('button').disabled = loading;
  if (loading) {
    updateForm.querySelector('button').disabled = true;
    exportHtmlBtn.disabled = true;
    exportPptxBtn.disabled = true;
    prevBtn.disabled = true;
    nextBtn.disabled = true;
    copyBtn.disabled = true;
  } else {
    updateNavState();
  }
}

function updateNavState() {
  const hasSlides = Boolean(currentData?.slides?.length);
  const lastIndex = hasSlides ? currentData.slides.length - 1 : 0;
  updateForm.querySelector('button').disabled = isLoading || !hasSlides;
  exportHtmlBtn.disabled = isLoading || !hasSlides;
  exportPptxBtn.disabled = isLoading || !hasSlides;
  prevBtn.disabled = isLoading || !hasSlides || currentIndex === 0;
  nextBtn.disabled = isLoading || !hasSlides || currentIndex === lastIndex;
  copyBtn.disabled = isLoading || !hasSlides;
}

function buildExportHtml() {
  if (!currentData) return '';
  const stage = document.querySelector('.slides-stage');
  const stageHtml = stage ? stage.innerHTML : '';
  const styles = stylesText || '';
  return `<!DOCTYPE html>
  <html lang="zh-CN">
  <head>
    <meta charset="UTF-8" />
    <title>AI PPT 导出</title>
    <meta name="viewport" content="width=device-width, initial-scale=1.0" />
    <style>${styles}</style>
  </head>
  <body style="background:#0f172a;padding:2rem;font-family:Inter,'PingFang SC',sans-serif;">
    <section class="slides-stage" style="max-width:960px;margin:0 auto;">
      ${stageHtml}
    </section>
  </body>
  </html>`;
}

function hexToRgba(hex, alpha = 1) {
  if (!hex) return `rgba(99, 102, 241, ${alpha})`;
  let normalized = hex.replace('#', '');
  if (normalized.length === 3) {
    normalized = normalized
      .split('')
      .map((c) => c + c)
      .join('');
  }
  if (normalized.length !== 6) {
    return `rgba(99, 102, 241, ${alpha})`;
  }
  const bigint = parseInt(normalized, 16);
  if (Number.isNaN(bigint)) {
    return `rgba(99, 102, 241, ${alpha})`;
  }
  const r = (bigint >> 16) & 255;
  const g = (bigint >> 8) & 255;
  const b = bigint & 255;
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

function withUnit(value) {
  if (value === null || value === undefined) return '';
  if (typeof value === 'number') return `${value}px`;
  const trimmed = String(value).trim();
  if (!trimmed) return '';
  if (/^\d+(\.\d+)?$/.test(trimmed)) {
    return `${trimmed}px`;
  }
  return trimmed;
}
