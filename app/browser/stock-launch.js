(() => {
  const button = document.getElementById('launchStock');
  const status = document.getElementById('launchStatus');
  const month = document.getElementById('month');
  button.addEventListener('click', () => {
    if (window.top !== window.self) {
      status.textContent = '请在独立标签页打开库存核对页。';
      return;
    }
    if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(month.value)) {
      status.textContent = '请先选择核对月份。';
      month.focus();
      return;
    }
    const target = new URL('http://127.0.0.1:38473/stock/codex');
    target.searchParams.set('month', month.value);
    const link = document.createElement('a');
    link.href = target.href;
    link.target = '_blank';
    link.rel = 'noopener';
    link.referrerPolicy = 'unsafe-url';
    link.click();
    status.textContent = '请在新标签页查看投递回执，然后到 Codex 核对对话提供本期 FOB 清单。若无法连接，请在已安装月结助手的电脑上打开，或使用下方手动核对。';
  });
})();
