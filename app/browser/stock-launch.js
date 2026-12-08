(() => {
  const button = document.getElementById('launchStock');
  const status = document.getElementById('launchStatus');
  const month = document.getElementById('month');
  button.addEventListener('click', async () => {
    if (window.top !== window.self) {
      status.textContent = '请在独立浏览器标签页打开谷仓库存核对页。';
      return;
    }
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month.value)) {
      status.textContent = '请先选择核对月份。';
      month.focus();
      return;
    }
    const period = month.value;
    button.disabled = true;
    status.textContent = '正在连接本机月结助手…';
    try {
      const response = await fetch('http://127.0.0.1:38473/stock/run', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({month: period}),
        referrerPolicy: 'unsafe-url',
        credentials: 'omit',
        redirect: 'error',
        signal: AbortSignal.timeout(45000)
      });
      const result = await response.json();
      status.textContent = result.message || '请打开本机 Codex 查看任务状态。';
    } catch {
      status.textContent = '未收到本机回执。请查看 Codex 是否已收到本次核对；若尚未收到，请在配置了月结助手的电脑上打开本站并允许浏览器访问本地网络。也可以使用下方手动核对。';
    } finally {
      button.disabled = false;
    }
  });
})();
