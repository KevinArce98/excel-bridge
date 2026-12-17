const root = document.documentElement;
const themeButtons = document.querySelectorAll('[data-theme-toggle]');
const systemDark = window.matchMedia('(prefers-color-scheme: dark)');

const storedTheme = () => {
  try {
    const value = localStorage.getItem('excel-bridge:theme');
    return value === 'light' || value === 'dark' ? value : null;
  } catch {
    return null;
  }
};

const labelThemeButtons = () => {
  themeButtons.forEach(button => {
    const next =
      root.dataset.theme === 'dark' ? button.dataset.labelLight : button.dataset.labelDark;
    button.setAttribute('aria-label', next);
    button.title = next;
  });
};

themeButtons.forEach(button =>
  button.addEventListener('click', () => {
    const theme = root.dataset.theme === 'dark' ? 'light' : 'dark';
    root.dataset.theme = theme;
    try {
      localStorage.setItem('excel-bridge:theme', theme);
    } catch {}
    labelThemeButtons();
  })
);

systemDark.addEventListener('change', event => {
  if (storedTheme()) return;
  root.dataset.theme = event.matches ? 'dark' : 'light';
  labelThemeButtons();
});

labelThemeButtons();

const find = document.querySelector('[data-find]');
if (find) {
  const input = find.querySelector('input');
  const panel = find.querySelector('.find-results');
  const list = panel.querySelector('ol');
  let pagefind = null;
  let loading = null;
  let selected = -1;

  const escape = text =>
    String(text)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');

  const load = async () => {
    if (pagefind) return pagefind;
    if (!loading) {
      const url = '/pagefind/pagefind.js';
      loading = import(/* @vite-ignore */ url)
        .then(async module => {
          await module.options?.({ excerptLength: 22 });
          pagefind = module;
          return module;
        })
        .catch(() => null);
    }
    return loading;
  };

  const status = text => {
    list.innerHTML = `<li class="hit-status" role="presentation">${escape(text)}</li>`;
    selected = -1;
  };

  const open = () => {
    panel.hidden = false;
    input.setAttribute('aria-expanded', 'true');
  };

  const close = () => {
    panel.hidden = true;
    input.setAttribute('aria-expanded', 'false');
    find.classList.remove('open');
    selected = -1;
  };

  const links = () => [...list.querySelectorAll('a')];

  const highlight = index => {
    const items = links();
    items.forEach((link, linkIndex) =>
      link.setAttribute('aria-selected', String(linkIndex === index))
    );
    selected = index;
    if (items[index]) {
      items[index].scrollIntoView({ block: 'nearest' });
      input.setAttribute('aria-activedescendant', items[index].id);
    } else input.removeAttribute('aria-activedescendant');
  };

  const search = async term => {
    const query = term.trim();
    if (query.length < 2) {
      status(find.dataset.hint);
      return;
    }
    const engine = await load();
    if (!engine) {
      status(find.dataset.offline);
      return;
    }
    const response = await engine.debouncedSearch(query, {}, 160);
    if (!response || input.value.trim() !== query) return;
    const results = await Promise.all(response.results.slice(0, 8).map(result => result.data()));
    if (!results.length) {
      status(`${find.dataset.empty}: “${query}”`);
      return;
    }
    list.innerHTML = results
      .map(
        (result, index) =>
          `<li role="presentation"><a id="hit-${index}" role="option" aria-selected="false" href="${escape(result.url)}"><span class="hit-title">${escape(result.meta?.title ?? result.url)}</span><span class="hit-text">${result.excerpt}</span></a></li>`
      )
      .join('');
    highlight(-1);
  };

  input.addEventListener('focus', () => {
    load();
    open();
    if (!list.children.length) status(find.dataset.hint);
  });
  input.addEventListener('input', () => {
    open();
    search(input.value);
  });
  input.addEventListener('keydown', event => {
    const items = links();
    if (event.key === 'ArrowDown' && items.length) {
      event.preventDefault();
      highlight((selected + 1) % items.length);
    } else if (event.key === 'ArrowUp' && items.length) {
      event.preventDefault();
      highlight((selected - 1 + items.length) % items.length);
    } else if (event.key === 'Enter' && items[selected]) {
      event.preventDefault();
      window.location.assign(items[selected].href);
    } else if (event.key === 'Escape') {
      input.value = '';
      close();
      input.blur();
    }
  });
  find.querySelector('.find-field').addEventListener('click', () => {
    find.classList.add('open');
    input.focus();
  });
  document.addEventListener('click', event => {
    if (!find.contains(event.target)) close();
  });
  document.addEventListener('keydown', event => {
    const typing = event.target.closest?.('input, textarea, [contenteditable="true"]');
    if (event.key === '/' && !typing) {
      event.preventDefault();
      find.classList.add('open');
      input.focus();
    }
  });
}
