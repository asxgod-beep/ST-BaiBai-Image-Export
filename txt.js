/**
 * 纯文本（.txt）导出器。
 * TXT 不嵌入图片；图片位置保留一行占位说明，方便对照原文顺序。
 */

/** 去掉 TXT 不适用的 Markdown/HTML 外壳，保留引号、正文文字与分段。 */
export function plainText(raw) {
  let text = String(raw ?? '').replace(/\r\n?/g, '\n');
  // 先把颜色 span 的外壳拆掉，保留内层文字；再清掉其它残留标签和代码围栏。
  text = text
    .replace(/<span\s+data-bbi-color="[^"]+">([\s\S]*?)<\/span>/gi, '$1')
    .replace(/<\/?[^>]+>/g, '')
    .replace(/```[a-z0-9_-]*\s*\n?/gi, '');

  const lines = text.split('\n').map(line => {
    let current = line.trimEnd();
    current = current.replace(/^#{1,6}\s+/, '');
    current = current.replace(/^>\s?/, '');
    current = current.replace(/^\s*[-*•·]\s+/, '- ');
    current = current
      .replace(/\*\*([^*]+)\*\*/g, '$1')
      .replace(/__([^_]+)__/g, '$1')
      .replace(/~~([^~]+)~~/g, '$1')
      .replace(/`([^`]+)`/g, '$1')
      .replace(/\*([^*]+)\*/g, '$1')
      .replace(/_([^_]+)_/g, '$1');
    return current.trimEnd();
  });

  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

function floorHeader(block) {
  const parts = [];
  if (block.index) {
    const title = String(block.userTitle || '').replace(/^【/, '').replace(/】$/, '').trim();
    parts.push(title ? `第${block.index}章：【${title}】` : `第${block.index}章`);
  }
  if (block.name) parts.push(block.name);
  const header = parts.join(' ').trim();
  if (block.meta) return header ? `${header}\n${block.meta}` : block.meta;
  return header;
}

function tryParseJson(value) {
  try {
    return JSON.parse(value);
  } catch {
    return null;
  }
}

/** 从 start 处的 `{` 开始做字符串感知的括号配对，返回第一段完整 JSON 对象。 */
function readBalancedObject(text, start = 0) {
  const openIndex = text.indexOf('{', start);
  if (openIndex < 0) return null;

  let depth = 0;
  let inString = false;
  let escaped = false;
  for (let i = openIndex; i < text.length; i += 1) {
    const char = text[i];
    if (inString) {
      if (escaped) escaped = false;
      else if (char === '\\') escaped = true;
      else if (char === '"') inString = false;
      continue;
    }
    if (char === '"') inString = true;
    else if (char === '{') depth += 1;
    else if (char === '}') {
      depth -= 1;
      if (depth === 0) {
        const jsonText = text.slice(openIndex, i + 1);
        return { jsonText, start: openIndex, end: i + 1 };
      }
    }
  }
  return null;
}

function isComicData(data) {
  return Boolean(data && typeof data === 'object' && Array.isArray(data.pages));
}

/**
 * 找出正文中的漫画 JSON：优先 ```json 代码块，也兼容没有围栏的完整 JSON 对象。
 * 返回 JSON 原文范围与解析结果，供调用方把前后普通文字保留下来。
 */
export function findComicJsonRanges(raw) {
  const text = String(raw ?? '');
  const ranges = [];
  const fenceRe = /```(?:json|JSON)?\s*([\s\S]*?)```/g;
  let match;

  while ((match = fenceRe.exec(text)) !== null) {
    const data = tryParseJson(match[1].trim());
    if (isComicData(data)) {
      ranges.push({ start: match.index, end: match.index + match[0].length, data });
    }
  }

  let searchFrom = 0;
  while (searchFrom < text.length) {
    const found = readBalancedObject(text, searchFrom);
    if (!found) break;
    const insideFence = ranges.some(range => found.start >= range.start && found.end <= range.end);
    if (!insideFence) {
      const data = tryParseJson(found.jsonText);
      if (isComicData(data)) ranges.push({ start: found.start, end: found.end, data });
    }
    searchFrom = found.end;
  }

  return ranges.sort((a, b) => a.start - b.start);
}

const DIALOGUE_TYPE_LABELS = {
  speech: '对白',
  dialogue: '对白',
  talk: '对白',
  thought: '心理',
  inner: '心理',
  monologue: '独白',
  narration: '旁白',
  caption: '旁白',
  sfx: '音效',
};

function quoteDialogue(text) {
  if (/^["“「『].*["”」』]$/s.test(text)) return text;
  return `“${text}”`;
}

function dialogueLine(item) {
  if (!item || typeof item !== 'object') return '';
  const text = String(item.text ?? item.content ?? '').trim();
  if (!text) return '';
  const speaker = String(item.speaker ?? item.name ?? '').trim();
  const type = DIALOGUE_TYPE_LABELS[String(item.type ?? '').toLowerCase()] || '';
  const position = String(item.pos ?? item.position ?? '').trim();
  const quoted = quoteDialogue(text);
  const meta = [speaker, type, position].filter(Boolean).join('·');
  return meta ? `${meta}：${quoted}` : quoted;
}

function appendField(lines, label, value) {
  const text = String(value ?? '').trim();
  if (text) lines.push(`${label}：${text}`);
}

/** 把漫画 JSON 的一个 page 转成可读纯文本；默认不导出 tag/nl 绘图提示词。 */
export function comicPageToText(page, pageNumber, options = {}) {
  if (!page || typeof page !== 'object') return '';
  const lines = [];
  const sourceRange = String(page.source_range ?? '').trim();
  lines.push(sourceRange ? `第${pageNumber}页（${sourceRange}）` : `第${pageNumber}页`);

  appendField(lines, '本页目标', page.page_goal ?? page.goal);
  appendField(lines, '结尾钩子', page.page_end_hook ?? page.hook);
  appendField(lines, '合并说明', page.cut_or_merged ?? page.merge_note);

  const panels = Array.isArray(page.panels) ? page.panels : [];
  panels.forEach((panel, index) => {
    if (!panel || typeof panel !== 'object') return;
    lines.push('');
    const panelNumber = panel.panel ?? panel.panel_number ?? index + 1;
    const layout = [panel.layout, panel.size].filter(Boolean).join(' / ');
    lines.push(layout ? `【分镜 ${panelNumber}】${layout}` : `【分镜 ${panelNumber}】`);

    const dialogues = Array.isArray(panel.dialogue) ? panel.dialogue : [];
    for (const item of dialogues) {
      const line = dialogueLine(item);
      if (line) lines.push(line);
    }

    appendField(lines, '音效', panel.sfx);
    appendField(lines, '转场', panel.transition);

    if (options.includePrompts === true) {
      appendField(lines, '绘图标签', panel.tag);
      appendField(lines, '画面描述', panel.nl);
    }
  });

  return lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
}

/**
 * 把一段消息切成普通文字 / 漫画页两类片段。
 * 普通 JSON（变量补丁等）不会被当成漫画；只有含 pages 数组的结构会转换。
 */
export function splitComicText(raw, options = {}) {
  const text = String(raw ?? '');
  const ranges = findComicJsonRanges(text);
  if (!ranges.length) return [{ type: 'prose', text }];

  const parts = [];
  let cursor = 0;
  for (const range of ranges) {
    if (range.start > cursor) {
      const prose = text.slice(cursor, range.start).trim();
      if (prose) parts.push({ type: 'prose', text: prose });
    }
    const pages = Array.isArray(range.data.pages) ? range.data.pages : [];
    if (pages.length) parts.push({ type: 'pages', pages });
    cursor = range.end;
  }
  if (cursor < text.length) {
    const prose = text.slice(cursor).trim();
    if (prose) parts.push({ type: 'prose', text: prose });
  }
  return parts;
}

/** 合并模式：把漫画 JSON 转成连续文字，JSON 外的说明文字保留。 */
export function convertComicText(raw, options = {}) {
  return splitComicText(raw, options)
    .map(part => {
      if (part.type === 'prose') return part.text;
      return part.pages
        .map((page, index) => comicPageToText(page, index + 1, options))
        .filter(Boolean)
        .join('\n\n');
    })
    .filter(Boolean)
    .join('\n\n');
}

/**
 * 生成 UTF-8 BOM 的 TXT 字节。
 * blocks 与 DOCX/EPUB 共用同一套 { type: floor|text|image|note } 结构。
 */
export function buildTxt({ title, subtitle = '', blocks = [], createdAt = new Date() }) {
  const lines = [];
  const bookTitle = String(title || '柏宝绘 · 图文导出');
  lines.push(bookTitle);
  if (subtitle) lines.push(String(subtitle));
  lines.push('');

  for (const block of blocks) {
    if (block.type === 'floor') {
      const header = floorHeader(block);
      if (header) lines.push(`\n${header}`);
      continue;
    }
    if (block.type === 'text') {
      const body = plainText(block.text);
      if (body) lines.push(body);
      continue;
    }
    if (block.type === 'image') {
      const caption = block.caption ? `：${plainText(block.caption)}` : '';
      lines.push(`〔配图${caption}〕`);
      continue;
    }
    if (block.type === 'note' && block.text) {
      lines.push(plainText(block.text));
    }
  }

  const stamp = createdAt instanceof Date ? createdAt.toISOString().slice(0, 10) : '';
  if (stamp) lines.push(`\n导出时间：${stamp}`);
  const text = `${lines.join('\n').replace(/\n{3,}/g, '\n\n').trim()}\n`;
  return new TextEncoder().encode(`\uFEFF${text}`);
}
