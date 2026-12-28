// Loaded before the page is drawn so the chosen theme never flashes. Until one is chosen, follow the device.
(() => {
  const KEY = 'budget-ledger-theme', NAMES = ['light', 'original', 'dark'], device = matchMedia('(prefers-color-scheme: dark)');
  const saved = () => { const t = localStorage.getItem(KEY); return NAMES.includes(t) ? t : null; };
  const apply = () => {
    const t = saved() || (device.matches ? 'original' : 'light');
    document.documentElement.dataset.theme = t;
    document.querySelector('meta[name=theme-color]')?.setAttribute('content', { light: '#ffffff', original: '#13231d', dark: '#121316' }[t]);
  };
  window.budgetTheme = { get: () => document.documentElement.dataset.theme, set: t => { localStorage.setItem(KEY, t); apply(); } };
  device.addEventListener('change', apply);
  addEventListener('storage', e => { if (e.key === KEY) apply(); });
  apply();
})();
