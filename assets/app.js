(() => {
  const root = document.documentElement;
  const dict = {
    zh: { skip: '跳到正文', theme: '夜间阅读', start: '开始阅读', contents: '章节目录', chapters: '章', minutes: '分钟正文', media: '项媒体', difficulty: '难度', readingTime: '阅读时间', exerciseTime: '习题时间', characters: '字数', characterUnit: '字', copy: '复制', copied: '已复制', previous: '上一篇', next: '下一篇', markComplete: '标记本章已读', completed: '本章已读' },
    en: { skip: 'Skip to content', theme: 'Night reading', start: 'Start reading', contents: 'Contents', chapters: 'chapters', minutes: 'min reading', media: 'media items', difficulty: 'Level', readingTime: 'Reading', exerciseTime: 'Exercises', characters: 'Characters', characterUnit: 'characters', copy: 'Copy', copied: 'Copied', previous: 'Previous', next: 'Next', markComplete: 'Mark as read', completed: 'Completed' }
  };
  const applyLanguage = (lang) => {
    root.dataset.lang = lang; root.lang = lang === 'zh' ? 'zh-CN' : 'en'; localStorage.setItem('ebook-lang', lang);
    document.querySelectorAll('[data-lang-choice]').forEach(b => b.classList.toggle('selected', b.dataset.langChoice === lang));
    document.querySelectorAll('[data-i18n]').forEach(el => { const key = el.dataset.i18n; if (dict[lang][key]) el.textContent = dict[lang][key]; });
  };
  document.querySelectorAll('[data-lang-choice]').forEach(b => b.addEventListener('click', () => applyLanguage(b.dataset.langChoice)));
  const requestedLanguage = new URLSearchParams(location.search).get('lang');
  applyLanguage(['zh', 'en'].includes(requestedLanguage) ? requestedLanguage : (localStorage.getItem('ebook-lang') || 'zh'));

  const applyTheme = (theme) => { root.dataset.theme = theme; localStorage.setItem('ebook-theme', theme); };
  applyTheme(localStorage.getItem('ebook-theme') || 'paper');
  document.querySelector('.theme-button')?.addEventListener('click', () => applyTheme(root.dataset.theme === 'paper' ? 'ink' : 'paper'));

  const bar = document.querySelector('.reading-progress span');
  const updateProgress = () => { const max = document.documentElement.scrollHeight - innerHeight; if (bar) bar.style.width = `${max > 0 ? scrollY / max * 100 : 0}%`; };
  addEventListener('scroll', updateProgress, { passive: true }); updateProgress();

  const menu = document.querySelector('.menu-button'); const scrim = document.querySelector('.sidebar-scrim');
  const closeMenu = () => { document.body.classList.remove('menu-open'); menu?.setAttribute('aria-expanded', 'false'); if (scrim) scrim.hidden = true; };
  menu?.addEventListener('click', () => { const open = !document.body.classList.contains('menu-open'); document.body.classList.toggle('menu-open', open); menu.setAttribute('aria-expanded', String(open)); if (scrim) scrim.hidden = !open; });
  scrim?.addEventListener('click', closeMenu);

  document.querySelectorAll('.copy-code').forEach(button => button.addEventListener('click', async () => {
    const code = button.closest('.code-block')?.querySelector('code')?.textContent || '';
    await navigator.clipboard.writeText(code); const lang = root.dataset.lang; button.textContent = dict[lang].copied;
    setTimeout(() => { button.textContent = dict[root.dataset.lang].copy; }, 1200);
  }));

  const getDone = () => new Set(JSON.parse(localStorage.getItem('ebook-complete') || '[]'));
  const paintDone = () => { const done = getDone(); document.querySelectorAll('[data-page]').forEach(a => a.classList.toggle('complete', done.has(a.dataset.page))); const button = document.querySelector('[data-complete]'); if (button) { const yes = done.has(button.dataset.complete); button.classList.toggle('done', yes); button.querySelector('span').textContent = dict[root.dataset.lang][yes ? 'completed' : 'markComplete']; } };
  document.querySelector('[data-complete]')?.addEventListener('click', e => { const button = e.currentTarget; const done = getDone(); done.has(button.dataset.complete) ? done.delete(button.dataset.complete) : done.add(button.dataset.complete); localStorage.setItem('ebook-complete', JSON.stringify([...done])); paintDone(); });
  paintDone();

  const search = document.querySelector('#chapter-search');
  search?.addEventListener('input', () => { const q = search.value.trim().toLowerCase(); document.querySelectorAll('.chapter-card').forEach(card => { card.hidden = q && !card.dataset.search.toLowerCase().includes(q); }); });

  addEventListener('keydown', e => { if (!e.altKey) return; if (e.key === 'ArrowLeft') document.querySelector('.pager-link.prev')?.click(); if (e.key === 'ArrowRight') document.querySelector('.pager-link.next')?.click(); });
})();
