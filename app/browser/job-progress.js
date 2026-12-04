'use strict';

function createJobProgress(labels) {
  const panel = document.createElement('section');
  panel.className = 'job-progress';
  panel.hidden = true;
  panel.setAttribute('aria-label', '本次文件生成进度');
  panel.innerHTML = '<header><strong>本次文件生成进度</strong><small></small></header><ol></ol><p role="status"></p>';
  const list = panel.querySelector('ol'), detail = panel.querySelector('p'), elapsed = panel.querySelector('small');
  const steps = Object.entries(labels).map(([key, label]) => {
    const item = document.createElement('li');
    item.textContent = label;
    list.append(item);
    return {key, item};
  });
  let current = 0, timer, started;
  function time() { elapsed.textContent = '已用时 ' + Math.floor((Date.now() - started) / 1000) + ' 秒'; }
  function update(step, message, state = 'running') {
    const index = steps.findIndex(entry => entry.key === step);
    if (index < 0) return;
    current = index;
    panel.dataset.state = state;
    panel.dataset.step = step;
    steps.forEach(({item}, i) => {
      item.dataset.state = state === 'done' || i < index ? 'done' : i === index ? state : 'pending';
      if (i === index && state !== 'done') item.setAttribute('aria-current', 'step');
      else item.removeAttribute('aria-current');
    });
    detail.textContent = (state === 'done' ? '已完成' : (index + 1) + ' / ' + steps.length + ' · ' + (state === 'error' ? '失败' : labels[step])) + ' · ' + message;
    if (state !== 'running') { clearInterval(timer); time(); }
  }
  function hide() { clearInterval(timer); panel.hidden = true; panel.remove(); }
  return {
    start(anchor, message) {
      hide();
      anchor.after(panel);
      panel.hidden = false;
      started = Date.now();
      time();
      timer = setInterval(time, 1000);
      update(steps[0].key, message);
    },
    update, hide,
    moveAfter(anchor) { if (!panel.hidden) anchor.after(panel); },
    done(message) { update(steps.at(-1).key, message, 'done'); },
    fail(message) { if (!panel.hidden) update(steps[current].key, message, 'error'); }
  };
}
