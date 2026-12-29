// Loaded before the page is drawn so the chosen theme never flashes. Light until one is chosen.
(() => {
  const KEY = 'budget-ledger-theme', NAMES = ['light', 'original', 'dark'];
  const saved = () => { const t = localStorage.getItem(KEY); return NAMES.includes(t) ? t : null; };
  const apply = () => {
    const t = saved() || 'light';
    document.documentElement.dataset.theme = t;
    document.querySelector('meta[name=theme-color]')?.setAttribute('content', { light: '#dceef5', original: '#10201a', dark: '#15181d' }[t]);
  };
  window.budgetTheme = { get: () => document.documentElement.dataset.theme, set: t => { localStorage.setItem(KEY, t); apply(); } };
  addEventListener('storage', e => { if (e.key === KEY) apply(); });
  apply();
})();
