/**
 * Lightweight Markdown & Action Renderer for Kimi in PowerPoint
 */
window.MarkdownRenderer = {
  escape(value) {
    return String(value ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
  },

  render(markdown) {
    if (!markdown) return '';

    const source = String(markdown).replace(/\r\n/g, '\n');
    const blocks = [];
    const token = (html) => {
      const id = '\u0000KIMI_PPT_BLOCK_' + blocks.length + '\u0000';
      blocks.push(html);
      return id;
    };

    let html = this.escape(source);

    // Preserve code blocks before processing inline Markdown
    html = html.replace(/\`\`\`([a-zA-Z0-9_+\-]*)\n([\s\S]*?)\`\`\`/g, (_match, language, code) => {
      const rawCode = code.trim();
      const encoded = encodeURIComponent(rawCode);
      const isJsonOrOutline = (language && language.toLowerCase() === 'json') || rawCode.startsWith('{') || rawCode.startsWith('[');
      const applyBtn = isJsonOrOutline
        ? '<button class="code-action-btn ppt-apply-btn" data-apply-json="' + encoded + '" title="一键解析并生成 PPT 幻灯片">🚀 生成幻灯片</button>'
        : '<button class="code-action-btn ppt-insert-btn" data-insert-text="' + encoded + '" title="插入到当前幻灯片">➕ 插入幻灯片</button>';
      
      return token([
        '<div class="code-block-wrapper">',
        '  <div class="code-block-header">',
        '    <span class="code-lang">' + this.escape(language || 'text') + '</span>',
        '    <div class="code-actions">',
        '      ' + applyBtn,
        '      <button class="code-copy-btn" data-copy-code="' + encoded + '">复制</button>',
        '    </div>',
        '  </div>',
        '  <pre><code class="language-' + this.escape(language) + '">' + rawCode + '</code></pre>',
        '</div>'
      ].join('\n'));
    });

    // Tables
    html = html.replace(/(?:^|\n)((?:\|[^\n]*\|\n?){2,})/g, (_match, tableText) => {
      const rows = tableText.trim().split('\n').map((row) => row.trim()).filter(Boolean);
      if (rows.length < 2 || !/^\|[\s|:-]+\|$/.test(rows[1])) return '\n' + tableText;
      const toCells = (row) => row.split('|').slice(1, -1).map((cell) => cell.trim());
      const header = toCells(rows[0]);
      const body = rows.slice(2);
      const table = [
        '<div class="table-responsive"><table class="markdown-table"><thead><tr>',
        ...header.map((cell) => '<th>' + cell + '</th>'),
        '</tr></thead><tbody>',
        ...body.map((row) => '<tr>' + toCells(row).map((cell) => '<td>' + cell + '</td>').join('') + '</tr>'),
        '</tbody></table></div>'
      ].join('');
      return '\n' + token(table) + '\n';
    });

    // Inline decoration
    html = html
      .replace(/\`([^\`\n]+)\`/g, '<code class="inline-code">$1</code>')
      .replace(/\*\*([^\*\n]+)\*\*/g, '<strong>$1</strong>')
      .replace(/(^|\n)###\s+([^\n]+)/g, '$1<h3>$2</h3>')
      .replace(/(^|\n)##\s+([^\n]+)/g, '$1<h2>$2</h2>')
      .replace(/(^|\n)#\s+([^\n]+)/g, '$1<h1>$2</h1>')
      .replace(/(^|\n)&gt;\s*([^\n]+)/g, '$1<blockquote class="callout">$2</blockquote>');

    // Lists and paragraphs
    const output = [];
    let listItems = [];
    const flushList = () => {
      if (!listItems.length) return;
      output.push('<ul class="markdown-list">' + listItems.map((item) => '<li>' + item + '</li>').join('') + '</ul>');
      listItems = [];
    };

    for (const line of html.split('\n')) {
      const trimmed = line.trim();
      if (!trimmed) {
        flushList();
        continue;
      }
      const listMatch = trimmed.match(/^[-*]\s+(.+)/);
      if (listMatch) {
        listItems.push(listMatch[1]);
        continue;
      }
      flushList();
      if (/^\u0000KIMI_PPT_BLOCK_\d+\u0000$/.test(trimmed) || /^<\/?(?:h[1-3]|blockquote|div|table)/.test(trimmed)) {
        output.push(trimmed);
      } else {
        output.push('<p>' + trimmed + '</p>');
      }
    }
    flushList();

    return output.join('').replace(/\u0000KIMI_PPT_BLOCK_(\d+)\u0000/g, (_match, index) => blocks[Number(index)] || '');
  }
};

document.addEventListener('click', (event) => {
  const button = event.target.closest('[data-copy-code]');
  if (!button) return;
  const value = decodeURIComponent(button.dataset.copyCode || '');
  navigator.clipboard.writeText(value).then(() => {
    const original = button.textContent;
    button.textContent = '已复制';
    setTimeout(() => { button.textContent = original; }, 1600);
  });
});
