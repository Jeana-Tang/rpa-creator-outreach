function collectData() {
  const rows = document.querySelectorAll('table tbody tr');
  const headers = ['达人昵称','类目','内容标签','地区','服务标签','粉丝数','综合匹配度','结算总额','直播结算总额','视频结算总额','图文结算总额','橱窗结算总额','操作状态'];
  const data = [headers.join(',')];

  function escapeCsv(text) {
    if (!text) return '';
    if (/[",\n\r]/.test(text)) {
      return '"' + text.replace(/"/g, '""').replace(/\n/g, ' ') + '"';
    }
    return text;
  }

  for (let i = 1; i < rows.length; i++) {
    const cells = rows[i].querySelectorAll('td');
    if (cells.length < 10) continue;
    
    // 用TreeWalker提取cell1的所有文本节点
    const cell1 = cells[1];
    const texts = [];
    const walker = document.createTreeWalker(cell1, NodeFilter.SHOW_TEXT);
    let node;
    while (node = walker.nextNode()) {
      const t = node.textContent.trim();
      if (t) texts.push(t);
    }
    
    const nickname = texts[0] || '';
    const category = texts[1] || '';
    const contentTag = texts[2] || '';
    const area = texts[3] || '';
    const serviceTags = texts.slice(4).join('|');
    
    const get = (j) => {
      if (!cells[j]) return '';
      return cells[j].innerText.trim().split('\n')[0].trim();
    };
    
    data.push([
      escapeCsv(nickname),
      escapeCsv(category),
      escapeCsv(contentTag),
      escapeCsv(area),
      escapeCsv(serviceTags),
      escapeCsv(get(2)),
      escapeCsv(get(3)),
      escapeCsv(get(4)),
      escapeCsv(get(5)),
      escapeCsv(get(6)),
      escapeCsv(get(7)),
      escapeCsv(get(8)),
      escapeCsv(get(9))
    ].join(','));
  }

  return {
    count: data.length - 1,
    csv: '\uFEFF' + data.join('\n')
  };
}

chrome.runtime.onMessage.addListener((request, sender, sendResponse) => {
  if (request.action === 'collect') {
    const result = collectData();
    sendResponse(result);
  }
  return true;
});