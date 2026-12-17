/**
 * 纯文本（.txt）导出器。
 * TXT 不嵌入图片；图片位置保留一行占位说明，方便对照原文顺序。
 */

/** 去掉 TXT 不适用的 Markdown/HTML 外壳，保留引号、正文文字与分段。 */
export function plainText(raw) {
  let text = String(raw ?? '').replace(/\r\n?/g, '\n');

  // 代码块（例如漫画 JSON）按原文保留，不做 Markdown 符号清洗。
  const codeBlocks = [];
  text = text.replace(/```[^\n]*\n?[\s\S]*?```/g, block => {
    codeBlocks.push(block);
    return `\u0000BBICODE${codeBlocks.length - 1}TOKEN\u0000`;
  });

  // 先把颜色 span 的外壳拆掉，保留内层文字；再清掉其它残留标签。
  text = text
    .replace(/<span\s+data-bbi-color="[^"]+">([\s\S]*?)<\/span>/gi, '$1')
    .replace(/<\/?[^>]+>/g, '');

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

  text = lines.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  return text.replace(/\u0000BBICODE(\d+)TOKEN\u0000/g, (match, index) => codeBlocks[Number(index)] || match);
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

/**
 * 生成 UTF-8 BOM 的 TXT 字节。
 * blocks 与 DOCX/EPUB 共用同一套 { type: floor|text|image|note } 结构。
 */
export function buildTxt({ title, subtitle = '', blocks = [], createdAt = new Date() }) {
  const lines = [];
  const bookTitle = String(title || '').trim();
  const subtitleText = String(subtitle || '').trim();
  if (bookTitle) lines.push(bookTitle);
  if (subtitleText) lines.push(subtitleText);
  if (bookTitle || subtitleText) lines.push('');

  for (const block of blocks) {
    if (block.type === 'floor') {
      const header = floorHeader(block);
      if (header) lines.push(`\n${header}`);
      continue;
    }
    if (block.type === 'separator') {
      lines.push('');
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
