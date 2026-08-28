/**
 * Slide Text & Structure Diff Utility
 */
window.SlideDiff = {
  diffLines(oldText, newText) {
    const oldLines = String(oldText || '').split('\n');
    const newLines = String(newText || '').split('\n');
    const diff = [];
    
    let i = 0, j = 0;
    while (i < oldLines.length || j < newLines.length) {
      if (i < oldLines.length && j < newLines.length && oldLines[i] === newLines[j]) {
        diff.push({ type: 'same', text: oldLines[i] });
        i++; j++;
      } else if (j < newLines.length && (!oldLines[i] || newLines[j] !== oldLines[i])) {
        diff.push({ type: 'add', text: newLines[j] });
        j++;
      } else if (i < oldLines.length) {
        diff.push({ type: 'remove', text: oldLines[i] });
        i++;
      }
    }
    return diff;
  },

  renderDiffHtml(oldText, newText) {
    const diff = this.diffLines(oldText, newText);
    return diff.map(item => {
      const escaped = String(item.text || '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;');
      if (item.type === 'add') {
        return '<div class="diff-line diff-add"><span class="diff-sign">+</span> ' + (escaped || '&nbsp;') + '</div>';
      }
      if (item.type === 'remove') {
        return '<div class="diff-line diff-remove"><span class="diff-sign">-</span> ' + (escaped || '&nbsp;') + '</div>';
      }
      return '<div class="diff-line diff-same"><span class="diff-sign">&nbsp;</span> ' + (escaped || '&nbsp;') + '</div>';
    }).join('');
  }
};
