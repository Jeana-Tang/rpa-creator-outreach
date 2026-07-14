document.getElementById('collectBtn').addEventListener('click', async () => {
  const status = document.getElementById('status');
  status.textContent = '采集中...';
  status.className = '';

  try {
    const [tab] = await chrome.tabs.query({active: true, currentWindow: true});
    const response = await chrome.tabs.sendMessage(tab.id, {action: 'collect'});
    
    if (response.count === 0) {
      status.textContent = '未找到数据，请确认在达人广场页';
      status.className = 'error';
      return;
    }

    const blob = new Blob([response.csv], {type: 'text/csv'});
    const reader = new FileReader();
    reader.onload = function() {
      chrome.downloads.download({
        url: reader.result,
        filename: '抖店达人广场_' + new Date().toLocaleDateString() + '.csv',
        saveAs: true
      });
    };
    reader.readAsDataURL(blob);

    status.textContent = `✅ 成功采集 ${response.count} 条达人数据`;
    status.className = 'success';

  } catch (err) {
    status.textContent = '错误：' + err.message;
    status.className = 'error';
  }
});