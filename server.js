const express = require('express');
const path = require('path');
const dotenv = require('dotenv');
const fs = require('fs');
const os = require('os');
const crypto = require('crypto');

dotenv.config();

const app = express();
const PORT = process.env.PORT || 3000;
const CHAT_API_URL = 'https://api.chatanywhere.tech/v1/chat/completions';
const API_KEY = process.env.CHATANYWHERE_API_KEY;

if (!API_KEY) {
  console.warn(
    '⚠️ 未检测到 CHATANYWHERE_API_KEY 环境变量，调用 LLM 接口将会失败。'
  );
}

app.use(express.json({ limit: '1mb' }));
app.use(express.static(path.join(__dirname, 'public')));

const systemPrompt = `
你是一名资深的演示文稿设计师，擅长将用户的需求转换为 PPT 幻灯片。
输出必须是 JSON，结构如下：
{
  "slides": [
    {
      "title": "简洁标题",
      "subtitle": "可选副标题",
      "bullets": ["要点1", "要点2"],
      "visualIdea": "图像或图标建议",
      "layout": "two-column|full|split-image|quote|text-only|image-left",
      "background": "#颜色或linear-gradient(...)",
      "accentColor": "#强调色",
      "notes": "演讲者备注，可选",
      "style": {
        "fontFamily": "Source Sans 3, PingFang SC 等",
        "titleColor": "#颜色或rgba(...)",
        "titleSize": "48px / 3rem / 3vw 等",
        "subtitleColor": "#颜色",
        "bodyColor": "#颜色",
        "bodySize": "18px / 1.1rem 等",
        "visualBackground": "#颜色或rgba(...)",
        "visualColor": "#颜色",
        "notesColor": "#颜色",
        "accentColor": "#颜色（覆盖外层 accentColor）",
        "background": "#颜色或gradient（覆盖背景）"
      }
    }
  ],
  "theme": {
    "tone": "商务/科技/教育等",
    "fontFamily": "推荐字体",
    "palette": ["#主色", "#辅色", "#背景色"]
  }
}
若用户提供现有 slides，请在此基础上做增量更新并保持 JSON 结构完整，并主动把“字体颜色 / 字号 / 排版”偏好写入 style 字段。
`;

function buildMessages({ description, instructions, existingSlides }) {
  const userSections = [];
  if (description) {
    userSections.push(`【需求描述】\n${description}`);
  }
  if (instructions) {
    userSections.push(`【修改指令】\n${instructions}`);
  }
  if (existingSlides) {
    userSections.push(
      `【当前slides JSON】\n${JSON.stringify(existingSlides, null, 2)}`
    );
  }

  return [
    { role: 'system', content: systemPrompt },
    {
      role: 'user',
      content: `${userSections.join('\n\n')}
请直接返回 JSON，不要添加代码块标记。`,
    },
  ];
}

async function callChatAnywhere(payload) {
  const response = await fetch(CHAT_API_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      Authorization: `Bearer ${API_KEY || ''}`,
    },
    body: JSON.stringify(payload),
  });

  if (!response.ok) {
    const text = await response.text();
    throw new Error(`LLM 接口错误: ${response.status} ${text}`);
  }

  const data = await response.json();
  const content = data?.choices?.[0]?.message?.content;
  if (!content) {
    throw new Error('LLM 未返回内容');
  }

  try {
    return JSON.parse(content);
  } catch (err) {
    throw new Error('解析 LLM 返回 JSON 失败: ' + err.message);
  }
}

app.post('/api/generate', async (req, res) => {
  const { description, themeHint } = req.body || {};
  if (!description) {
    return res.status(400).json({ error: '请提供描述信息 description' });
  }

  try {
    const payload = {
      model: 'gpt-3.5-turbo',
      temperature: 0.7,
      messages: buildMessages({
        description: `${description}\n主题偏好: ${themeHint || '无'}`,
      }),
    };
    const result = await callChatAnywhere(payload);
    res.json(result);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/update', async (req, res) => {
  const { instructions, slides } = req.body || {};
  if (!slides || !slides.slides) {
    return res.status(400).json({ error: '缺少当前 slides 数据' });
  }
  if (!instructions) {
    return res.status(400).json({ error: '请提供修改指令 instructions' });
  }

  try {
    const payload = {
      model: 'gpt-3.5-turbo',
      temperature: 0.6,
      messages: buildMessages({
        existingSlides: slides,
        instructions,
      }),
    };
    const result = await callChatAnywhere(payload);
    res.json(result);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

// 添加PPTX导出功能
app.post('/api/export/pptx', async (req, res) => {
  const { slides } = req.body || {};
  if (!slides || !slides.slides) {
    return res.status(400).json({ error: '缺少 slides 数据' });
  }

  try {
    // 动态导入pptxgenjs
    const PptxGenJS = await import('pptxgenjs');
    const pptx = new PptxGenJS.default();

    // 设置默认幻灯片大小为16:9
    pptx.layout = 'LAYOUT_16x9';

    // 遍历所有幻灯片并添加到PPTX中
    for (const slide of slides.slides) {
      const newSlide = pptx.addSlide();
      
      // 应用背景色或渐变
      if (slide.background) {
        // 检查是否是纯色
        if (slide.background.startsWith('#')) {
          // 处理十六进制颜色
          newSlide.background = { color: slide.background.replace('#', '') };
        } else if (slide.background.startsWith('rgb')) {
          // 处理RGB颜色
          const rgbMatch = slide.background.match(/rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
          if (rgbMatch) {
            const r = parseInt(rgbMatch[1]).toString(16).padStart(2, '0');
            const g = parseInt(rgbMatch[2]).toString(16).padStart(2, '0');
            const b = parseInt(rgbMatch[3]).toString(16).padStart(2, '0');
            newSlide.background = { color: r + g + b };
          }
        } else if (slide.background.includes('linear-gradient')) {
          // 对于渐变背景，提取主色
          const gradientMatch = slide.background.match(/linear-gradient\(.*?,\s*(#[0-9a-fA-F]+).*?,\s*(#[0-9a-fA-F]+)/);
          if (gradientMatch) {
            // 使用渐变的第一个颜色作为背景色
            const primaryColor = gradientMatch[1].replace('#', '');
            newSlide.background = { color: primaryColor };
          } else {
            // 尝试提取任意十六进制颜色作为背景
            const colorMatch = slide.background.match(/#[0-9a-fA-F]{6}/);
            if (colorMatch) {
              newSlide.background = { color: colorMatch[0].replace('#', '') };
            } else {
              // 默认使用浅色背景
              newSlide.background = { color: 'FFFFFF' };
            }
          }
        } else if (slide.background.startsWith('rgba')) {
          // 处理RGBA颜色
          const rgbaMatch = slide.background.match(/rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)/);
          if (rgbaMatch) {
            const r = parseInt(rgbaMatch[1]).toString(16).padStart(2, '0');
            const g = parseInt(rgbaMatch[2]).toString(16).padStart(2, '0');
            const b = parseInt(rgbaMatch[3]).toString(16).padStart(2, '0');
            newSlide.background = { color: r + g + b };
          }
        } else {
          // 其他情况尝试直接使用
          newSlide.background = { color: slide.background.replace('#', '') };
        }
      }
      
      // 获取样式配置
      const styleCfg = slide.style || {};
      
      // 添加标题
      if (slide.title) {
        // 解析标题字体大小
        let titleFontSize = 32; // 默认大小更接近HTML中的2rem (约32px)
        if (styleCfg.titleSize) {
          const sizeMatch = styleCfg.titleSize.match(/(\d+(?:\.\d+)?)(px|rem|em|vw)?/);
          if (sizeMatch) {
            titleFontSize = parseFloat(sizeMatch[1]);
            // 根据单位调整
            if (sizeMatch[2] === 'rem' || sizeMatch[2] === 'em') {
              titleFontSize *= 16;
            } else if (sizeMatch[2] === 'vw') {
              titleFontSize = titleFontSize * 10 * 0.75;
            } else if (sizeMatch[2] === 'px') {
              // 不再乘以0.75，保持原始像素值
            }
          }
        }
        
        // 解析标题颜色
        let titleColor = '0b1120'; // 更接近HTML中的#0b1120
        if (styleCfg.titleColor) {
          // 处理十六进制颜色
          if (styleCfg.titleColor.startsWith('#')) {
            titleColor = styleCfg.titleColor.replace('#', '');
          } 
          // 处理RGBA颜色
          else if (styleCfg.titleColor.startsWith('rgba')) {
            const rgbaMatch = styleCfg.titleColor.match(/rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)/);
            if (rgbaMatch) {
              const r = parseInt(rgbaMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbaMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbaMatch[3]).toString(16).padStart(2, '0');
              titleColor = r + g + b;
            }
          }
          // 处理RGB颜色
          else if (styleCfg.titleColor.startsWith('rgb')) {
            const rgbMatch = styleCfg.titleColor.match(/rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
            if (rgbMatch) {
              const r = parseInt(rgbMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbMatch[3]).toString(16).padStart(2, '0');
              titleColor = r + g + b;
            }
          }
        }
        
        newSlide.addText(slide.title, {
          x: 0.5, // 保持左边距
          y: 0.5, // 顶部间距
          w: 12.5, // 宽度覆盖大部分幻灯片
          h: 1.2, // 高度适中
          fontSize: Math.min(titleFontSize, 48), // 最大字号限制
          color: titleColor,
          bold: true,
          align: 'left',
          fontFace: styleCfg.fontFamily || 'Arial'
        });
      }
      
      // 添加副标题
      if (slide.subtitle) {
        // 解析副标题字体大小
        let subtitleFontSize = 16; // 更接近HTML中的默认大小
        if (styleCfg.subtitleSize) {
          const sizeMatch = styleCfg.subtitleSize.match(/(\d+(?:\.\d+)?)(px|rem|em|vw)?/);
          if (sizeMatch) {
            subtitleFontSize = parseFloat(sizeMatch[1]);
            // 根据单位调整
            if (sizeMatch[2] === 'rem' || sizeMatch[2] === 'em') {
              subtitleFontSize *= 16;
            } else if (sizeMatch[2] === 'vw') {
              subtitleFontSize = subtitleFontSize * 10 * 0.75;
            } else if (sizeMatch[2] === 'px') {
              // 不再乘以0.75，保持原始像素值
            }
          }
        }
        
        // 解析副标题颜色 (更接近HTML中的rgba(15, 23, 42, 0.7))
        let subtitleColor = '0f172a';
        if (styleCfg.subtitleColor) {
          // 处理十六进制颜色
          if (styleCfg.subtitleColor.startsWith('#')) {
            subtitleColor = styleCfg.subtitleColor.replace('#', '');
          } 
          // 处理RGBA颜色
          else if (styleCfg.subtitleColor.startsWith('rgba')) {
            const rgbaMatch = styleCfg.subtitleColor.match(/rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)/);
            if (rgbaMatch) {
              const r = parseInt(rgbaMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbaMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbaMatch[3]).toString(16).padStart(2, '0');
              subtitleColor = r + g + b;
            }
          }
          // 处理RGB颜色
          else if (styleCfg.subtitleColor.startsWith('rgb')) {
            const rgbMatch = styleCfg.subtitleColor.match(/rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
            if (rgbMatch) {
              const r = parseInt(rgbMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbMatch[3]).toString(16).padStart(2, '0');
              subtitleColor = r + g + b;
            }
          }
        }
        
        newSlide.addText(slide.subtitle, {
          x: 0.5, // 与标题对齐
          y: 1.5, // 在标题下方适当位置
          w: 12.5, // 与标题同宽
          h: 0.8, // 适当高度
          fontSize: Math.min(subtitleFontSize, 20), // 限制最大字体大小
          color: subtitleColor,
          align: 'left',
          fontFace: styleCfg.fontFamily || 'Arial'
        });
      }
      
      // 添加要点列表 (使用更好的布局)
      if (slide.bullets && slide.bullets.length > 0) {
        // 解析正文字体大小 (更接近HTML中的1.05rem)
        let bodyFontSize = 16;
        if (styleCfg.bodySize) {
          const sizeMatch = styleCfg.bodySize.match(/(\d+(?:\.\d+)?)(px|rem|em|vw)?/);
          if (sizeMatch) {
            bodyFontSize = parseFloat(sizeMatch[1]);
            // 根据单位调整
            if (sizeMatch[2] === 'rem' || sizeMatch[2] === 'em') {
              bodyFontSize *= 16;
            } else if (sizeMatch[2] === 'vw') {
              bodyFontSize = bodyFontSize * 10 * 0.75;
            } else if (sizeMatch[2] === 'px') {
              // 不再乘以0.75，保持原始像素值
            }
          }
        }
        
        // 解析正文颜色 (更接近HTML中的#0b1120)
        let bodyColor = '0b1120';
        if (styleCfg.bodyColor) {
          // 处理十六进制颜色
          if (styleCfg.bodyColor.startsWith('#')) {
            bodyColor = styleCfg.bodyColor.replace('#', '');
          } 
          // 处理RGBA颜色
          else if (styleCfg.bodyColor.startsWith('rgba')) {
            const rgbaMatch = styleCfg.bodyColor.match(/rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)/);
            if (rgbaMatch) {
              const r = parseInt(rgbaMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbaMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbaMatch[3]).toString(16).padStart(2, '0');
              bodyColor = r + g + b;
            }
          }
          // 处理RGB颜色
          else if (styleCfg.bodyColor.startsWith('rgb')) {
            const rgbMatch = styleCfg.bodyColor.match(/rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
            if (rgbMatch) {
              const r = parseInt(rgbMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbMatch[3]).toString(16).padStart(2, '0');
              bodyColor = r + g + b;
            }
          }
        }
        
        // 构建要点文本 (使用内置要点功能而不是手动添加符号)
        const bulletTexts = slide.bullets.map(bullet => ({
          text: bullet,
          options: {
            fontSize: Math.min(bodyFontSize, 20), // 限制最大字体大小
            color: bodyColor,
            fontFace: styleCfg.fontFamily || 'Arial',
            bullet: { code: '2022' } // Unicode bullet point
          }
        }));
        
        newSlide.addText(bulletTexts, {
          x: 0.8, // 左边距
          y: 2.2, // 在副标题下方适当位置
          w: 7.5, // 宽度占据左侧主要内容区域
          h: 3.5, // 高度适中
          margin: 0.2,
          lineHeight: 1.4 // 行高与CSS一致
        });
      }
      
      // 添加视觉建议区域 (更好的位置和样式)
      if (slide.visualIdea) {
        // 解析视觉元素颜色 (更接近HTML中的#0f172a)
        let visualColor = '0f172a';
        if (styleCfg.visualColor) {
          // 处理十六进制颜色
          if (styleCfg.visualColor.startsWith('#')) {
            visualColor = styleCfg.visualColor.replace('#', '');
          } 
          // 处理RGBA颜色
          else if (styleCfg.visualColor.startsWith('rgba')) {
            const rgbaMatch = styleCfg.visualColor.match(/rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)/);
            if (rgbaMatch) {
              const r = parseInt(rgbaMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbaMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbaMatch[3]).toString(16).padStart(2, '0');
              visualColor = r + g + b;
            }
          }
          // 处理RGB颜色
          else if (styleCfg.visualColor.startsWith('rgb')) {
            const rgbMatch = styleCfg.visualColor.match(/rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
            if (rgbMatch) {
              const r = parseInt(rgbMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbMatch[3]).toString(16).padStart(2, '0');
              visualColor = r + g + b;
            }
          }
        }
        
        // 解析视觉背景色 (更接近HTML中的rgba(255, 255, 255, 0.65))
        let visualBgColor = 'FFFFFF';
        if (styleCfg.visualBackground) {
          // 处理十六进制颜色
          if (styleCfg.visualBackground.startsWith('#')) {
            visualBgColor = styleCfg.visualBackground.replace('#', '');
          } 
          // 处理RGBA颜色
          else if (styleCfg.visualBackground.startsWith('rgba')) {
            const rgbaMatch = styleCfg.visualBackground.match(/rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)/);
            if (rgbaMatch) {
              const r = parseInt(rgbaMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbaMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbaMatch[3]).toString(16).padStart(2, '0');
              visualBgColor = r + g + b;
            }
          }
          // 处理RGB颜色
          else if (styleCfg.visualBackground.startsWith('rgb')) {
            const rgbMatch = styleCfg.visualBackground.match(/rgb\((\d+),\s*(\d+),\s*(\d+)\)/);
            if (rgbMatch) {
              const r = parseInt(rgbMatch[1]).toString(16).padStart(2, '0');
              const g = parseInt(rgbMatch[2]).toString(16).padStart(2, '0');
              const b = parseInt(rgbMatch[3]).toString(16).padStart(2, '0');
              visualBgColor = r + g + b;
            }
          }
        }
        
        newSlide.addText(`[视觉建议: ${slide.visualIdea}]`, {
          x: 8.5, // 右侧位置
          y: 2.2, // 与要点列表对齐
          w: 4.2, // 宽度适中
          h: 3.5, // 高度适中
          fontSize: 14, // 字体大小适中
          color: visualColor,
          fill: { color: visualBgColor }, // 背景色
          italic: true, // 斜体
          fontFace: styleCfg.fontFamily || 'Arial',
          align: 'center', // 居中对齐
          valign: 'middle', // 垂直居中
          borderRadius: 12 // 圆角更明显
        });
      }
      
      // 添加演讲者备注
      if (slide.notes) {
        newSlide.addNotes(slide.notes);
      }
    }

    // 生成临时文件路径
    const tempDir = os.tmpdir();
    const fileName = `presentation_${crypto.randomUUID()}.pptx`;
    const filePath = path.join(tempDir, fileName);
    
    // 保存PPTX文件
    await pptx.writeFile(filePath);
    
    // 读取文件并发送给客户端
    const fileBuffer = fs.readFileSync(filePath);
    
    // 删除临时文件
    fs.unlinkSync(filePath);
    
    // 设置响应头
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation');
    res.setHeader('Content-Disposition', `attachment; filename="${encodeURIComponent('presentation.pptx')}"`);
    
    // 发送文件
    res.send(fileBuffer);
  } catch (err) {
    console.error('导出PPTX时出错:', err);
    res.status(500).json({ error: '导出PPTX失败: ' + err.message });
  }
});

app.listen(PORT, () => {
  console.log(`AI PPT 服务已启动: http://localhost:${PORT}`);
});

