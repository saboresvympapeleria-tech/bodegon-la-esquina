import { storeRepository } from './storage.js';
import { parseCatalogFile, downloadCatalogTemplate } from './excel.js';
import {
  formatUsd,
  formatBs,
  formatRate,
  sanitizePhone,
  buildWhatsAppOrderUrl,
  buildWhatsAppDirectUrl
} from './whatsapp.js';

const state = {
  route: 'store', // 'store' | 'admin'
  config: null,
  products: [],
  cart: [], // [{ code, qty }]
  searchQuery: '',
  activeFilter: 'Todos',
  cardQuantities: {}, // { [code]: number }
  adminSearchQuery: '',
  adminUnlocked: false,
  pendingImport: null, // resultado temporal de SheetJS antes de aplicar
  importMode: 'replace', // 'replace' | 'merge'
  showNewProductForm: false
};

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function normalizeText(str) {
  return String(str || '')
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

const CATEGORY_STYLES = {
  'Chocolatería y Cacao': {
    bg1: '#F6EFEA', bg2: '#EBDDD3', fg: '#5D3522',
    icon: '<path d="M124 114h72v78a14 14 0 01-14 14h-44a14 14 0 01-14-14v-78z" fill="currentColor" opacity="0.14" stroke="currentColor" stroke-width="5"/><path d="M124 144h72M148 114v92M172 114v92" stroke="currentColor" stroke-width="4" opacity="0.7"/><path d="M116 114l16-18h56l16 18" fill="none" stroke="currentColor" stroke-width="5" stroke-linejoin="round"/>'
  },
  'Ingredientes y Esencias': {
    bg1: '#FEF7EA', bg2: '#F8E6C6', fg: '#9A5B13',
    icon: '<path d="M138 106h44v18l24 54a22 22 0 01-20 30h-52a22 22 0 01-20-30l24-54v-18z" fill="currentColor" opacity="0.14" stroke="currentColor" stroke-width="5" stroke-linejoin="round"/><path d="M132 106h56" stroke="currentColor" stroke-width="5" stroke-linecap="round"/><path d="M126 174h68" stroke="currentColor" stroke-width="4" opacity="0.6" stroke-linecap="round"/>'
  },
  'Moldes y Utensilios': {
    bg1: '#EEF4F8', bg2: '#DAE6EF', fg: '#2C536D',
    icon: '<rect x="108" y="138" width="104" height="58" rx="14" fill="currentColor" opacity="0.14" stroke="currentColor" stroke-width="5"/><path d="M108 158h104M128 118c0-10 64-10 64 0" fill="none" stroke="currentColor" stroke-width="5" stroke-linecap="round"/><circle cx="160" cy="112" r="6" fill="currentColor"/>'
  },
  'Decoración y Repostería': {
    bg1: '#FDF0F4', bg2: '#F5D9E3', fg: '#9D3B5E',
    icon: '<path d="M160 104l11 33 34 2-26 22 9 33-28-19-28 19 9-33-26-22 34-2 11-33z" fill="currentColor" opacity="0.16" stroke="currentColor" stroke-width="5" stroke-linejoin="round"/><circle cx="116" cy="116" r="5" fill="currentColor" opacity="0.65"/><circle cx="206" cy="186" r="6" fill="currentColor" opacity="0.65"/>'
  },
  'Empaques y Desechables': {
    bg1: '#ECF5F2', bg2: '#D4E8E0', fg: '#0E6245',
    icon: '<path d="M114 134l46-24 46 24v52l-46 24-46-24v-52z" fill="currentColor" opacity="0.14" stroke="currentColor" stroke-width="5" stroke-linejoin="round"/><path d="M114 134l46 24 46-24M160 158v52" fill="none" stroke="currentColor" stroke-width="5" stroke-linejoin="round"/>'
  },
  'Toppers, Velas y Papelería': {
    bg1: '#F4F0FA', bg2: '#E4DAF3', fg: '#5B3E96',
    icon: '<path d="M160 104c8 10 8 20 0 26-8-6-8-16 0-26z" fill="#F59E0B" stroke="#D97706" stroke-width="2"/><rect x="148" y="132" width="24" height="68" rx="6" fill="currentColor" opacity="0.16" stroke="currentColor" stroke-width="5"/><path d="M148 154l24-8M148 176l24-8" stroke="currentColor" stroke-width="4" opacity="0.65"/>'
  }
};

function getFallbackImageDataUri(category = 'Producto') {
  const st = CATEGORY_STYLES[category] || {
    bg1: '#F2F0EA', bg2: '#E6E3DA', fg: '#0E6245',
    icon: '<rect x="116" y="112" width="88" height="88" rx="22" fill="currentColor" opacity="0.14" stroke="currentColor" stroke-width="5"/>'
  };
  const label = escapeHtml((category || 'Producto').slice(0, 26));
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 56 320 240" width="320" height="240">
    <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0%" stop-color="${st.bg1}"/><stop offset="100%" stop-color="${st.bg2}"/></linearGradient></defs>
    <rect y="56" width="320" height="240" fill="url(#g)"/>
    <g color="${st.fg}">${st.icon}</g>
    <text x="160" y="256" text-anchor="middle" font-family="system-ui, -apple-system, sans-serif" font-size="14" font-weight="700" fill="${st.fg}" opacity="0.9">${label}</text>
  </svg>`;
  return `data:image/svg+xml;charset=UTF-8,${encodeURIComponent(svg)}`;
}

function showToast(message, type = 'success') {
  const container = document.getElementById('toast-container');
  if (!container) return;

  const styles = {
    success: 'bg-[#141917] text-white border-[#2E3833]',
    error: 'bg-[#B42318] text-white border-[#912018]',
    info: 'bg-white text-[#141917] border-[#CECCC3]'
  };

  const el = document.createElement('div');
  el.className = `toast-enter pointer-events-auto border shadow-lg rounded-xl px-4 py-2.5 text-sm font-semibold flex items-center gap-2 ${styles[type] || styles.success}`;
  el.innerHTML = `<span>${escapeHtml(message)}</span>`;
  container.appendChild(el);

  setTimeout(() => {
    el.style.transition = 'opacity 0.2s ease, transform 0.2s ease';
    el.style.opacity = '0';
    el.style.transform = 'translateY(8px)';
    setTimeout(() => el.remove(), 220);
  }, 2900);
}

/* =========================
   INICIALIZACIÓN Y ROUTER
   ========================= */

async function init() {
  const [config, products, cart] = await Promise.all([
    storeRepository.loadConfig(),
    storeRepository.loadProducts(),
    storeRepository.loadCart()
  ]);

  state.config = config;
  state.products = products;
  state.cart = cart.filter((item) => products.some((p) => p.code === item.code));
  state.adminUnlocked = storeRepository.isAdminUnlocked();

  bindGlobalEvents();
  handleRouteChange();
  renderChrome();
  renderStorefront();
}

function resolveRouteFromLocation() {
  const hash = window.location.hash || '';
  if (hash.startsWith('#/admin') || hash === '#admin' || window.location.pathname.endsWith('/admin')) {
    return 'admin';
  }
  return 'store';
}

function handleRouteChange() {
  state.route = resolveRouteFromLocation();

  const storeView = document.getElementById('view-storefront');
  const adminView = document.getElementById('view-admin');
  const footer = document.getElementById('store-footer');
  const floatingWa = document.getElementById('floating-wa-btn');
  const mobileSearch = document.getElementById('mobile-search-wrap');
  const desktopSearch = document.getElementById('search-input-desktop')?.parentElement;
  const adminLink = document.getElementById('nav-admin-link');

  if (state.route === 'admin') {
    storeView.classList.add('hidden');
    footer.classList.add('hidden');
    floatingWa.classList.add('hidden');
    mobileSearch?.classList.add('hidden');
    desktopSearch?.classList.add('sm:hidden');
    adminView.classList.remove('hidden');
    if (adminLink) {
      adminLink.classList.add('bg-[#141917]', 'text-white', 'border-[#141917]');
      adminLink.classList.remove('text-[#58615D]', 'border-[#E4E2DA]');
      adminLink.setAttribute('href', '#/');
      adminLink.innerHTML = `
        <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
          <path stroke-linecap="round" stroke-linejoin="round" d="M15 19l-7-7 7-7"/>
        </svg>
        <span class="hidden md:inline">Tienda</span>
      `;
    }
    renderAdminView();
    window.scrollTo({ top: 0, behavior: 'instant' });
  } else {
    adminView.classList.add('hidden');
    storeView.classList.remove('hidden');
    footer.classList.remove('hidden');
    floatingWa.classList.remove('hidden');
    mobileSearch?.classList.remove('hidden');
    desktopSearch?.classList.remove('sm:hidden');
    if (adminLink) {
      adminLink.classList.remove('bg-[#141917]', 'text-white', 'border-[#141917]');
      adminLink.classList.add('text-[#58615D]', 'border-[#E4E2DA]');
      adminLink.setAttribute('href', '#/admin');
      adminLink.innerHTML = `
        <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" aria-hidden="true">
          <path stroke-linecap="round" stroke-linejoin="round" d="M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z"/>
        </svg>
        <span class="hidden md:inline">Admin</span>
      `;
    }
    renderStorefront();
  }
}

/* =========================
   CHROME GLOBAL (HEADER / BARRA / FOOTER)
   ========================= */

function renderChrome() {
  const { config } = state;
  document.title = `${config.storeName} — Catálogo y Pedidos por WhatsApp`;

  setText('topbar-message', config.topBarMessage);
  setText('topbar-rate', `${formatRate(config.exchangeRate)} / $`);
  setText('header-store-name', config.storeName);
  setText('store-tagline', config.storeTagline);
  setText('footer-store-name', config.storeName);
  setText('footer-copy-name', config.storeName);
  setText('footer-address', config.address);
  setText('footer-year', String(new Date().getFullYear()));
  setText('cart-drawer-rate', `Tasa vigente: ${formatRate(config.exchangeRate)} / $`);

  const mapsLink = document.getElementById('footer-maps-link');
  if (mapsLink && config.mapsUrl) mapsLink.href = config.mapsUrl;

  const floatingWa = document.getElementById('floating-wa-btn');
  if (floatingWa) floatingWa.href = buildWhatsAppDirectUrl(config);

  const scheduleEl = document.getElementById('footer-schedule');
  if (scheduleEl && Array.isArray(config.scheduleList)) {
    scheduleEl.innerHTML = config.scheduleList
      .map(
        (row) => `
          <li class="flex flex-col gap-0.5 pb-2 border-b border-[#EFECE4] last:border-0 last:pb-0">
            <span class="font-semibold text-[#141917]">${escapeHtml(row.days)}</span>
            <span class="text-[#58615D] tabular-nums whitespace-nowrap">${escapeHtml(row.hours)}</span>
          </li>
        `
      )
      .join('');
  }

  const faqsEl = document.getElementById('footer-faqs');
  if (faqsEl && Array.isArray(config.faqs)) {
    faqsEl.innerHTML = config.faqs
      .slice(0, 3)
      .map(
        (faq, idx) => `
          <details class="faq-item group" ${idx === 0 ? '' : ''}>
            <summary class="flex items-center justify-between gap-3 px-4 py-3 text-sm font-bold text-[#141917] hover:bg-[#F3F1EB] transition-colors">
              <span>${escapeHtml(faq.q)}</span>
              <svg class="faq-chevron w-4 h-4 shrink-0 text-[#58615D]" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
                <path stroke-linecap="round" stroke-linejoin="round" d="M19 9l-7 7-7-7"/>
              </svg>
            </summary>
            <div class="px-4 pb-3.5 text-sm text-[#58615D] leading-relaxed">
              ${escapeHtml(faq.a)}
            </div>
          </details>
        `
      )
      .join('');
  }

  updateCartBadge();
}

function setText(id, value) {
  const el = document.getElementById(id);
  if (el) el.textContent = value;
}

/* =========================
   VISTA PÚBLICA (TIENDA)
   ========================= */

function getUniqueCategories() {
  const set = new Set();
  state.products.forEach((p) => {
    const cat = String(p.category || '').trim();
    if (cat) set.add(cat);
  });
  return Array.from(set);
}

function getFilteredProducts() {
  const q = normalizeText(state.searchQuery.trim());

  return state.products.filter((product) => {
    const filter = state.activeFilter;
    let matchesCategory = true;

    if (filter === 'Lo más vendido') {
      matchesCategory = Boolean(product.bestseller);
    } else if (filter === 'Promociones') {
      matchesCategory = Boolean(product.promo);
    } else if (filter !== 'Todos') {
      matchesCategory = product.category === filter;
    }

    if (!matchesCategory) return false;
    if (!q) return true;

    const haystack = normalizeText(`${product.name} ${product.code} ${product.category} ${product.presentation || ''}`);
    return haystack.includes(q);
  });
}

function renderCategoryFilters() {
  const container = document.getElementById('category-filters');
  if (!container) return;

  const categories = getUniqueCategories();
  if (
    state.activeFilter !== 'Todos' &&
    state.activeFilter !== 'Lo más vendido' &&
    state.activeFilter !== 'Promociones' &&
    !categories.includes(state.activeFilter)
  ) {
    state.activeFilter = 'Todos';
  }

  const fixedTabs = [
    { label: 'Todos', key: 'Todos' },
    { label: 'Lo más vendido', key: 'Lo más vendido' },
    { label: 'Promociones', key: 'Promociones' }
  ];

  const allTabs = [
    ...fixedTabs,
    ...categories.map((cat) => ({ label: cat, key: cat }))
  ];

  container.innerHTML = allTabs
    .map((tab) => {
      const active = state.activeFilter === tab.key;
      const cls = active
        ? 'bg-[#141917] text-white border-[#141917] shadow-sm'
        : 'bg-white text-[#3F4844] border-[#E4E2DA] hover:border-[#CECCC3] hover:text-[#141917]';

      return `
        <button
          type="button"
          data-filter="${escapeHtml(tab.key)}"
          aria-pressed="${active ? 'true' : 'false'}"
          class="filter-pill shrink-0 whitespace-nowrap h-9 px-3.5 rounded-full border text-xs sm:text-[13px] font-bold transition-colors ${cls}"
        >
          ${escapeHtml(tab.label)}
        </button>
      `;
    })
    .join('');

  container.querySelectorAll('.filter-pill').forEach((btn) => {
    btn.addEventListener('click', () => {
      state.activeFilter = btn.dataset.filter;
      renderCategoryFilters();
      renderProductsGrid();
    });
  });
}

function renderProductsGrid() {
  const grid = document.getElementById('products-grid');
  const emptyState = document.getElementById('empty-catalog-state');
  const counter = document.getElementById('results-counter');
  if (!grid || !emptyState) return;

  const filtered = getFilteredProducts();
  if (counter) {
    counter.textContent = `${filtered.length} ${filtered.length === 1 ? 'producto' : 'productos'}`;
  }

  if (!filtered.length) {
    grid.innerHTML = '';
    grid.classList.add('hidden');
    emptyState.classList.remove('hidden');
    return;
  }

  emptyState.classList.add('hidden');
  grid.classList.remove('hidden');

  const rate = state.config.exchangeRate;

  grid.innerHTML = filtered
    .map((product) => {
      const isOut = product.status === 'Agotado';
      const qty = state.cardQuantities[product.code] || 1;
      const imgSrc = product.image && product.image.trim()
        ? product.image.trim()
        : getFallbackImageDataUri(product.category);
      const fallbackSrc = getFallbackImageDataUri(product.category);

      const statusBadge = isOut
        ? `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-bold bg-[#FDECEC] text-[#B42318]">
             <span class="w-1.5 h-1.5 rounded-full bg-[#B42318]"></span>Agotado
           </span>`
        : `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-[11px] font-bold bg-[#E6F4EE] text-[#0D653D]">
             <span class="w-1.5 h-1.5 rounded-full bg-[#16A34A]"></span>Disponible
           </span>`;

      const tagOverlay = product.promo
        ? `<span class="absolute top-2 left-2 px-2 py-0.5 rounded-md bg-[#FEF3C7] text-[#92400E] text-[10px] font-extrabold uppercase tracking-wide border border-[#FCD34D]/60">Promo</span>`
        : product.bestseller
          ? `<span class="absolute top-2 left-2 px-2 py-0.5 rounded-md bg-[#141917]/85 text-white text-[10px] font-bold uppercase tracking-wide">Top</span>`
          : '';

      return `
        <article
          class="product-card rounded-2xl overflow-hidden flex flex-col"
          data-code="${escapeHtml(product.code)}"
          data-status="${isOut ? 'Agotado' : 'Disponible'}"
        >
          <div class="product-img-wrap relative overflow-hidden">
            <img
              src="${escapeHtml(imgSrc)}"
              alt="${escapeHtml(product.name)}"
              loading="lazy"
              data-fallback="${escapeHtml(fallbackSrc)}"
              class="w-full h-full object-cover"
            />
            ${tagOverlay}
            <span class="absolute bottom-2 right-2 px-1.5 py-0.5 rounded bg-white/90 text-[10px] font-bold text-[#58615D] tabular-nums border border-[#E4E2DA]">
              ${escapeHtml(product.code)}
            </span>
          </div>

          <div class="p-2.5 sm:p-3.5 flex flex-col flex-1 gap-2">
            <div class="flex items-start justify-between gap-1.5">
              ${statusBadge}
              <span class="text-[10px] sm:text-[11px] font-medium text-[#6B736F] truncate max-w-[52%] text-right">${escapeHtml(product.category)}</span>
            </div>

            <div class="flex-1 min-h-[2.6rem]">
              <h2 class="font-bold text-[13px] sm:text-sm leading-snug text-[#141917] line-clamp-2">
                ${escapeHtml(product.name)}
              </h2>
              <p class="text-[11px] sm:text-xs text-[#58615D] mt-0.5 truncate">
                ${escapeHtml(product.presentation || 'Unidad')}
              </p>
            </div>

            <div class="pt-1.5 border-t border-[#F0EFEA]">
              <div class="text-base sm:text-lg font-extrabold tabular-nums text-[#141917] leading-tight">
                ${formatUsd(product.priceUsd)}
              </div>
              <div class="text-[11px] sm:text-xs font-semibold tabular-nums text-[#0E6245] mt-0.5">
                ${formatBs(product.priceUsd, rate)}
              </div>
            </div>

            <!-- Controles de cantidad y agregar -->
            <div class="flex items-center gap-1.5 pt-1">
              <div class="inline-flex items-center rounded-xl border border-[#D8D6CD] bg-[#FAF9F6] h-9 sm:h-10 shrink-0 ${isOut ? 'opacity-50' : ''}">
                <button
                  type="button"
                  data-action="dec-qty"
                  data-code="${escapeHtml(product.code)}"
                  ${isOut ? 'disabled' : ''}
                  class="w-7 sm:w-8 h-full flex items-center justify-center text-[#141917] font-bold hover:bg-[#ECEAE3] rounded-l-xl disabled:cursor-not-allowed"
                  aria-label="Disminuir cantidad"
                >−</button>
                <input
                  type="number"
                  min="1"
                  max="99"
                  value="${qty}"
                  data-action="input-qty"
                  data-code="${escapeHtml(product.code)}"
                  ${isOut ? 'disabled' : ''}
                  class="no-spinner w-7 sm:w-8 h-full text-center text-xs sm:text-sm font-bold tabular-nums bg-transparent text-[#141917] focus:outline-none disabled:cursor-not-allowed"
                  aria-label="Cantidad"
                />
                <button
                  type="button"
                  data-action="inc-qty"
                  data-code="${escapeHtml(product.code)}"
                  ${isOut ? 'disabled' : ''}
                  class="w-7 sm:w-8 h-full flex items-center justify-center text-[#141917] font-bold hover:bg-[#ECEAE3] rounded-r-xl disabled:cursor-not-allowed"
                  aria-label="Aumentar cantidad"
                >+</button>
              </div>

              <button
                type="button"
                data-action="add-cart"
                data-code="${escapeHtml(product.code)}"
                ${isOut ? 'disabled' : ''}
                class="flex-1 h-9 sm:h-10 px-2 rounded-xl text-xs sm:text-[13px] font-bold transition-colors ${
                  isOut
                    ? 'bg-[#ECEAE3] text-[#8A918E] cursor-not-allowed'
                    : 'bg-[#0E6245] hover:bg-[#0A4C35] active:scale-[0.98] text-white'
                }"
              >
                ${isOut ? 'Agotado' : 'Agregar'}
              </button>
            </div>
          </div>
        </article>
      `;
    })
    .join('');

  // Fallback para imágenes externas rotas
  grid.querySelectorAll('img[data-fallback]').forEach((img) => {
    img.addEventListener('error', () => {
      if (img.src !== img.dataset.fallback) {
        img.src = img.dataset.fallback;
      }
    }, { once: true });
  });

  // Eventos de tarjeta
  grid.querySelectorAll('[data-action]').forEach((el) => {
    const code = el.dataset.code;
    const action = el.dataset.action;

    if (action === 'dec-qty') {
      el.addEventListener('click', () => {
        const next = Math.max(1, (state.cardQuantities[code] || 1) - 1);
        state.cardQuantities[code] = next;
        const input = grid.querySelector(`input[data-code="${CSS.escape(code)}"]`);
        if (input) input.value = String(next);
      });
    } else if (action === 'inc-qty') {
      el.addEventListener('click', () => {
        const next = Math.min(99, (state.cardQuantities[code] || 1) + 1);
        state.cardQuantities[code] = next;
        const input = grid.querySelector(`input[data-code="${CSS.escape(code)}"]`);
        if (input) input.value = String(next);
      });
    } else if (action === 'input-qty') {
      el.addEventListener('change', () => {
        const parsed = parseInt(el.value, 10);
        const safe = Number.isFinite(parsed) ? Math.min(99, Math.max(1, parsed)) : 1;
        state.cardQuantities[code] = safe;
        el.value = String(safe);
      });
    } else if (action === 'add-cart') {
      el.addEventListener('click', () => {
        const qty = state.cardQuantities[code] || 1;
        addToCart(code, qty, el);
      });
    }
  });
}

function renderStorefront() {
  renderCategoryFilters();
  renderProductsGrid();
}

/* =========================
   CARRITO Y CHECKOUT
   ========================= */

function getCartDetailedItems() {
  return state.cart
    .map((entry) => {
      const product = state.products.find((p) => p.code === entry.code);
      if (!product) return null;
      return { ...product, qty: entry.qty };
    })
    .filter(Boolean);
}

function updateCartBadge(bump = false) {
  const badge = document.getElementById('cart-count-badge');
  if (!badge) return;
  const totalCount = state.cart.reduce((sum, item) => sum + item.qty, 0);
  badge.textContent = String(totalCount);
  if (bump) {
    badge.classList.remove('badge-bump');
    void badge.offsetWidth;
    badge.classList.add('badge-bump');
  }
}

async function addToCart(code, qty = 1, buttonEl = null) {
  const product = state.products.find((p) => p.code === code);
  if (!product || product.status === 'Agotado') return;

  const existing = state.cart.find((item) => item.code === code);
  if (existing) {
    existing.qty = Math.min(99, existing.qty + qty);
  } else {
    state.cart.push({ code, qty });
  }

  state.cardQuantities[code] = 1;
  await storeRepository.saveCart(state.cart);
  updateCartBadge(true);

  if (buttonEl) {
    const prev = buttonEl.textContent;
    buttonEl.textContent = '✓ Listo';
    buttonEl.classList.add('bg-[#141917]');
    setTimeout(() => {
      buttonEl.textContent = prev;
      buttonEl.classList.remove('bg-[#141917]');
    }, 850);
  }

  showToast(`Agregado: ${qty}× ${product.name}`);
  const gridInput = document.querySelector(`#products-grid input[data-code="${CSS.escape(code)}"]`);
  if (gridInput) gridInput.value = '1';
}

async function updateCartQty(code, nextQty) {
  if (nextQty <= 0) {
    state.cart = state.cart.filter((item) => item.code !== code);
  } else {
    const target = state.cart.find((item) => item.code === code);
    if (target) target.qty = Math.min(99, nextQty);
  }
  await storeRepository.saveCart(state.cart);
  updateCartBadge();
  renderCartDrawer();
}

async function clearCart() {
  state.cart = [];
  await storeRepository.saveCart(state.cart);
  updateCartBadge();
  renderCartDrawer();
  showToast('Carrito vaciado', 'info');
}

function openCartDrawer() {
  renderCartDrawer();
  document.getElementById('cart-overlay')?.classList.remove('hidden');
  document.body.style.overflow = 'hidden';
}

function closeCartDrawer() {
  document.getElementById('cart-overlay')?.classList.add('hidden');
  document.body.style.overflow = '';
}

function renderCartDrawer() {
  const container = document.getElementById('cart-items-container');
  const totalsBox = document.getElementById('cart-totals-box');
  const form = document.getElementById('checkout-form');
  const footer = document.getElementById('cart-drawer-footer');
  if (!container) return;

  setText('cart-drawer-rate', `Tasa vigente: ${formatRate(state.config.exchangeRate)} / $`);

  const items = getCartDetailedItems();
  if (!items.length) {
    container.innerHTML = `
      <div class="py-10 px-4 text-center">
        <div class="w-12 h-12 rounded-2xl bg-[#F0EFEA] text-[#58615D] flex items-center justify-center mx-auto mb-3">
          <svg class="w-6 h-6" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
            <path stroke-linecap="round" stroke-linejoin="round" d="M3 3h2l.4 2M7 13h10l4-8H5.4M7 13L5.4 5M7 13l-2 9m12-9l2 9"/>
          </svg>
        </div>
        <p class="font-bold text-[#141917]">Tu carrito está vacío</p>
        <p class="text-sm text-[#58615D] mt-1">Agrega productos del catálogo para calcular tu total y pedir por WhatsApp.</p>
      </div>
    `;
    totalsBox?.classList.add('hidden');
    form?.classList.add('hidden');
    footer?.classList.add('hidden');
    return;
  }

  const rate = state.config.exchangeRate;
  let totalUsd = 0;

  container.innerHTML = items
    .map((item) => {
      const subtotalUsd = item.priceUsd * item.qty;
      totalUsd += subtotalUsd;
      const isOutNow = item.status === 'Agotado';
      const imgSrc = item.image && item.image.trim()
        ? item.image.trim()
        : getFallbackImageDataUri(item.category);

      return `
        <div class="flex gap-3 p-2.5 rounded-2xl border ${isOutNow ? 'border-[#F3B7B2] bg-[#FEF3F2]' : 'border-[#E4E2DA] bg-white'}">
          <img
            src="${escapeHtml(imgSrc)}"
            alt="${escapeHtml(item.name)}"
            class="w-16 h-16 rounded-xl object-cover bg-[#F7F6F2] shrink-0 border border-[#ECEAE3]"
            onerror="this.src='${escapeHtml(getFallbackImageDataUri(item.category))}'"
          />
          <div class="flex-1 min-w-0">
            <div class="flex items-start justify-between gap-2">
              <div class="min-w-0">
                <p class="text-sm font-bold text-[#141917] leading-tight truncate">${escapeHtml(item.name)}</p>
                <p class="text-[11px] text-[#58615D] mt-0.5">${escapeHtml(item.code)} · ${formatUsd(item.priceUsd)} c/u</p>
                ${isOutNow ? `<p class="text-[11px] font-bold text-[#B42318] mt-0.5">Ahora figura agotado — elimínalo para continuar</p>` : ''}
              </div>
              <button
                type="button"
                data-cart-remove="${escapeHtml(item.code)}"
                class="p-1 text-[#8A918E] hover:text-[#B42318] transition-colors shrink-0"
                aria-label="Eliminar ${escapeHtml(item.name)}"
              >
                <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
                  <path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6M1 7h22M9 7V4a1 1 0 011-1h4a1 1 0 011 1v3"/>
                </svg>
              </button>
            </div>

            <div class="flex items-center justify-between mt-2">
              <div class="inline-flex items-center rounded-lg border border-[#D8D6CD] bg-[#FAF9F6] h-8">
                <button type="button" data-cart-dec="${escapeHtml(item.code)}" class="w-7 h-full font-bold text-sm hover:bg-[#ECEAE3] rounded-l-lg">−</button>
                <span class="w-7 text-center text-xs font-extrabold tabular-nums">${item.qty}</span>
                <button type="button" data-cart-inc="${escapeHtml(item.code)}" class="w-7 h-full font-bold text-sm hover:bg-[#ECEAE3] rounded-r-lg">+</button>
              </div>
              <div class="text-right">
                <div class="text-sm font-extrabold tabular-nums text-[#141917]">${formatUsd(subtotalUsd)}</div>
                <div class="text-[11px] font-semibold tabular-nums text-[#0E6245]">${formatBs(subtotalUsd, rate)}</div>
              </div>
            </div>
          </div>
        </div>
      `;
    })
    .join('');

  setText('cart-subtotal-usd', `${formatUsd(totalUsd)} (${formatBs(totalUsd, rate)})`);
  setText('cart-total-usd', formatUsd(totalUsd));
  setText('cart-total-bs', formatBs(totalUsd, rate));
  setText('footer-cta-usd', `${formatUsd(totalUsd)} / ${formatBs(totalUsd, rate)}`);

  totalsBox?.classList.remove('hidden');
  form?.classList.remove('hidden');
  footer?.classList.remove('hidden');

  container.querySelectorAll('[data-cart-dec]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const code = btn.dataset.cartDec;
      const item = state.cart.find((i) => i.code === code);
      if (item) updateCartQty(code, item.qty - 1);
    });
  });
  container.querySelectorAll('[data-cart-inc]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const code = btn.dataset.cartInc;
      const item = state.cart.find((i) => i.code === code);
      if (item) updateCartQty(code, item.qty + 1);
    });
  });
  container.querySelectorAll('[data-cart-remove]').forEach((btn) => {
    btn.addEventListener('click', () => updateCartQty(btn.dataset.cartRemove, 0));
  });
}

function setFieldError(inputEl, message) {
  if (!inputEl) return;
  const wrapper = inputEl.closest('div')?.parentElement?.querySelector('.field-error')
    ? inputEl.closest('div').parentElement
    : inputEl.closest('div');
  const errEl = inputEl.parentElement.querySelector('.field-error') || wrapper?.querySelector('.field-error');
  if (message) {
    inputEl.classList.add('border-[#B42318]');
    if (errEl) {
      errEl.textContent = message;
      errEl.classList.remove('hidden');
    }
  } else {
    inputEl.classList.remove('border-[#B42318]');
    if (errEl) {
      errEl.textContent = '';
      errEl.classList.add('hidden');
    }
  }
}

function handleSendOrder() {
  const items = getCartDetailedItems();
  if (!items.length) {
    showToast('Tu carrito está vacío', 'error');
    return;
  }

  const outItem = items.find((i) => i.status === 'Agotado');
  if (outItem) {
    showToast(`Elimina "${outItem.name}" porque está agotado.`, 'error');
    return;
  }

  const nameEl = document.getElementById('cust-name');
  const idTypeEl = document.getElementById('cust-id-type');
  const idNumEl = document.getElementById('cust-id-number');
  const phoneEl = document.getElementById('cust-phone');
  const addressEl = document.getElementById('cust-address');
  const paymentEl = document.getElementById('cust-payment');
  const notesEl = document.getElementById('cust-notes');
  const deliveryMethod =
    document.querySelector('input[name="deliveryMethod"]:checked')?.value || 'Retiro en tienda';

  // Limpiar errores previos
  [nameEl, idNumEl, phoneEl, addressEl, paymentEl].forEach((el) => setFieldError(el, ''));

  let firstInvalid = null;

  if (!nameEl.value.trim() || nameEl.value.trim().length < 3) {
    setFieldError(nameEl, 'Ingresa tu nombre y apellido o razón social.');
    firstInvalid ||= nameEl;
  }

  const cleanId = idNumEl.value.replace(/[^0-9-]/g, '');
  if (!cleanId || cleanId.replace(/\D/g, '').length < 5) {
    setFieldError(idNumEl, 'Ingresa una cédula o RIF válido.');
    firstInvalid ||= idNumEl;
  }

  const cleanPhone = sanitizePhone(phoneEl.value);
  if (cleanPhone.length < 7) {
    setFieldError(phoneEl, 'Ingresa un número de teléfono válido.');
    firstInvalid ||= phoneEl;
  }

  if (deliveryMethod === 'Delivery' && (!addressEl.value.trim() || addressEl.value.trim().length < 8)) {
    setFieldError(addressEl, 'Indica la dirección y referencia para el delivery.');
    firstInvalid ||= addressEl;
  }

  if (!paymentEl.value) {
    setFieldError(paymentEl, 'Selecciona un método de pago.');
    firstInvalid ||= paymentEl;
  }

  if (firstInvalid) {
    firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'center' });
    firstInvalid.focus();
    showToast('Completa los campos obligatorios marcados', 'error');
    return;
  }

  const url = buildWhatsAppOrderUrl({
    config: state.config,
    items,
    customer: {
      fullName: nameEl.value,
      idType: idTypeEl.value,
      idNumber: cleanId,
      phone: phoneEl.value,
      deliveryMethod,
      address: addressEl.value,
      paymentMethod: paymentEl.value,
      notes: notesEl.value
    }
  });

  const opened = window.open(url, '_blank', 'noopener,noreferrer');
  if (!opened) {
    // Fallback si el navegador bloquea ventanas emergentes
    window.location.href = url;
  }
  showToast('Abriendo WhatsApp con tu pedido…');
}

/* =========================
   PANEL ADMINISTRATIVO (/admin)
   ========================= */

function renderAdminView() {
  const container = document.getElementById('view-admin');
  if (!container) return;

  if (!state.adminUnlocked) {
    renderAdminPinGate(container);
    return;
  }

  const { config, products } = state;
  const availableCount = products.filter((p) => p.status !== 'Agotado').length;
  const outCount = products.length - availableCount;
  const categoriesCount = getUniqueCategories().length;

  container.innerHTML = `
    <div class="space-y-5">
      <!-- Encabezado Admin -->
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
        <div>
          <span class="inline-flex items-center gap-1.5 text-xs font-bold text-[#0E6245] uppercase tracking-wider">
            <span class="w-2 h-2 rounded-full bg-[#16A34A]"></span> Panel administrativo
          </span>
          <h1 class="text-2xl font-extrabold tracking-tight text-[#141917] mt-0.5">Gestión del catálogo</h1>
          <p class="text-sm text-[#58615D]">Persistencia local (<code class="text-xs bg-[#ECEAE3] px-1.5 py-0.5 rounded font-mono">localStorage</code>) lista para migrar a Supabase o Firebase.</p>
        </div>
        <div class="flex flex-wrap items-center gap-2">
          <a href="#/" class="inline-flex items-center gap-1.5 h-10 px-3.5 rounded-xl border border-[#CECCC3] bg-white hover:bg-[#F6F5F1] text-sm font-semibold text-[#141917]">
            ← Ver tienda
          </a>
          <button id="admin-reset-demo-btn" type="button" class="inline-flex items-center h-10 px-3.5 rounded-xl border border-[#E4E2DA] bg-white hover:bg-[#FEF3F2] hover:border-[#F3B7B2] hover:text-[#B42318] text-xs font-bold text-[#58615D] transition-colors">
            Restaurar demo
          </button>
          <button id="admin-lock-btn" type="button" class="inline-flex items-center gap-1.5 h-10 px-3.5 rounded-xl bg-[#141917] hover:bg-[#242B28] text-white text-xs font-bold">
            Bloquear
          </button>
        </div>
      </div>

      <!-- Resumen rápido -->
      <div class="grid grid-cols-2 md:grid-cols-4 gap-3">
        <div class="bg-white border border-[#E4E2DA] rounded-2xl p-4">
          <p class="text-xs font-semibold text-[#58615D]">Tasa vigente</p>
          <p class="text-xl font-extrabold tabular-nums text-[#0E6245] mt-1">${formatRate(config.exchangeRate)}</p>
        </div>
        <div class="bg-white border border-[#E4E2DA] rounded-2xl p-4">
          <p class="text-xs font-semibold text-[#58615D]">Total productos</p>
          <p class="text-xl font-extrabold tabular-nums text-[#141917] mt-1">${products.length}</p>
        </div>
        <div class="bg-white border border-[#E4E2DA] rounded-2xl p-4">
          <p class="text-xs font-semibold text-[#58615D]">Disponibles</p>
          <p class="text-xl font-extrabold tabular-nums text-[#0D653D] mt-1">${availableCount}</p>
        </div>
        <div class="bg-white border border-[#E4E2DA] rounded-2xl p-4">
          <p class="text-xs font-semibold text-[#58615D]">Agotados / Categorías</p>
          <p class="text-xl font-extrabold tabular-nums text-[#141917] mt-1"><span class="text-[#B42318]">${outCount}</span> <span class="text-[#8A918E] font-medium">/</span> ${categoriesCount}</p>
        </div>
      </div>

      <!-- Fila: Tasa del Día + Configuración rápida -->
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">
        <!-- Tasa del Día -->
        <section class="lg:col-span-5 bg-white border border-[#E4E2DA] rounded-2xl p-5 flex flex-col justify-between gap-4">
          <div>
            <h2 class="text-base font-extrabold text-[#141917]">Tasa del día (Bs. por $1)</h2>
            <p class="text-xs text-[#58615D] mt-1">Al guardar, todos los precios del catálogo y del carrito se recalculan de inmediato.</p>
          </div>

          <form id="admin-rate-form" class="space-y-3">
            <div class="flex items-center gap-2">
              <span class="text-sm font-bold text-[#58615D]">Bs.</span>
              <input
                id="admin-rate-input"
                type="number"
                step="0.01"
                min="0.01"
                required
                value="${escapeHtml(config.exchangeRate)}"
                class="flex-1 h-12 px-3.5 text-2xl font-extrabold tabular-nums rounded-xl border border-[#CECCC3] bg-[#FAF9F6] focus:bg-white focus:border-[#0E6245] focus:outline-none"
              />
            </div>
            <p id="admin-rate-preview" class="text-xs font-semibold text-[#58615D] tabular-nums">
              Ejemplo: $10.00 = ${formatBs(10, config.exchangeRate)}
            </p>
            <button type="submit" class="w-full h-11 rounded-xl bg-[#0E6245] hover:bg-[#0A4C35] text-white text-sm font-bold transition-colors">
              Guardar tasa y recalcular
            </button>
          </form>

          <p class="text-[11px] text-[#6B736F]">
            Última actualización: ${new Date(config.rateUpdatedAt || Date.now()).toLocaleString('es-VE', { dateStyle: 'short', timeStyle: 'short' })}
          </p>
        </section>

        <!-- Configuración rápida -->
        <section class="lg:col-span-7 bg-white border border-[#E4E2DA] rounded-2xl p-5 space-y-4">
          <div>
            <h2 class="text-base font-extrabold text-[#141917]">Configuración rápida</h2>
            <p class="text-xs text-[#58615D] mt-1">Edita el WhatsApp receptor, la barra superior informativa y el PIN de acceso.</p>
          </div>

          <form id="admin-config-form" class="grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div class="sm:col-span-2">
              <label for="cfg-topbar" class="block text-xs font-semibold text-[#141917] mb-1">Mensaje de la barra superior (horario / aviso)</label>
              <input id="cfg-topbar" type="text" value="${escapeHtml(config.topBarMessage)}" class="w-full h-10 px-3 text-sm rounded-xl border border-[#CECCC3] focus:border-[#0E6245] focus:outline-none" />
            </div>

            <div>
              <label for="cfg-whatsapp" class="block text-xs font-semibold text-[#141917] mb-1">WhatsApp receptor (con código país)</label>
              <input id="cfg-whatsapp" type="tel" value="${escapeHtml(config.whatsappNumber)}" placeholder="584121234567" class="w-full h-10 px-3 text-sm tabular-nums rounded-xl border border-[#CECCC3] focus:border-[#0E6245] focus:outline-none" />
            </div>

            <div>
              <label for="cfg-store-name" class="block text-xs font-semibold text-[#141917] mb-1">Nombre del negocio</label>
              <input id="cfg-store-name" type="text" value="${escapeHtml(config.storeName)}" class="w-full h-10 px-3 text-sm rounded-xl border border-[#CECCC3] focus:border-[#0E6245] focus:outline-none" />
            </div>

            <div>
              <label for="cfg-address" class="block text-xs font-semibold text-[#141917] mb-1">Dirección física</label>
              <input id="cfg-address" type="text" value="${escapeHtml(config.address)}" class="w-full h-10 px-3 text-sm rounded-xl border border-[#CECCC3] focus:border-[#0E6245] focus:outline-none" />
            </div>

            <div>
              <label for="cfg-pin" class="block text-xs font-semibold text-[#141917] mb-1">PIN del panel (mín. 4 dígitos)</label>
              <input id="cfg-pin" type="password" inputmode="numeric" minlength="4" value="${escapeHtml(config.adminPin)}" class="w-full h-10 px-3 text-sm tabular-nums rounded-xl border border-[#CECCC3] focus:border-[#0E6245] focus:outline-none" />
            </div>

            <div class="sm:col-span-2 flex justify-end pt-1">
              <button type="submit" class="h-10 px-5 rounded-xl bg-[#141917] hover:bg-[#242B28] text-white text-sm font-bold transition-colors">
                Guardar configuración
              </button>
            </div>
          </form>
        </section>
      </div>

      <!-- Carga masiva por Excel (.xlsx) -->
      <section class="bg-white border border-[#E4E2DA] rounded-2xl p-5 space-y-4">
        <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h2 class="text-base font-extrabold text-[#141917]">Carga masiva por Excel (.xlsx)</h2>
            <p class="text-xs text-[#58615D] mt-0.5">
              Columnas soportadas: <code class="font-mono text-[11px] bg-[#F0EFEA] px-1 rounded">Codigo</code>,
              <code class="font-mono text-[11px] bg-[#F0EFEA] px-1 rounded">Nombre</code>,
              <code class="font-mono text-[11px] bg-[#F0EFEA] px-1 rounded">Categoria</code>,
              <code class="font-mono text-[11px] bg-[#F0EFEA] px-1 rounded">PrecioUSD</code>,
              <code class="font-mono text-[11px] bg-[#F0EFEA] px-1 rounded">Estado</code>,
              <code class="font-mono text-[11px] bg-[#F0EFEA] px-1 rounded">Imagen</code> (opcional).
            </p>
          </div>
          <button
            id="download-template-btn"
            type="button"
            class="shrink-0 inline-flex items-center justify-center gap-2 h-10 px-4 rounded-xl border border-[#0E6245] text-[#0E6245] bg-[#E6F4EE] hover:bg-[#D5ECE1] text-xs font-extrabold transition-colors"
          >
            <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
              <path stroke-linecap="round" stroke-linejoin="round" d="M4 16v2a2 2 0 002 2h12a2 2 0 002-2v-2M7 10l5 5 5-5M12 15V3"/>
            </svg>
            Descargar plantilla .xlsx
          </button>
        </div>

        <label
          id="excel-dropzone"
          for="excel-file-input"
          class="block border-2 border-dashed border-[#CECCC3] hover:border-[#0E6245] bg-[#FAF9F6] rounded-2xl p-6 text-center cursor-pointer transition-colors"
        >
          <input id="excel-file-input" type="file" accept=".xlsx,.xls,.csv" class="hidden" />
          <div class="w-11 h-11 rounded-2xl bg-white border border-[#E4E2DA] flex items-center justify-center mx-auto mb-2.5 text-[#0E6245]">
            <svg class="w-6 h-6" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
              <path stroke-linecap="round" stroke-linejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-8l-4-4m0 0L8 8m4-4v12"/>
            </svg>
          </div>
          <p class="text-sm font-bold text-[#141917]">Haz clic o arrastra tu archivo Excel aquí</p>
          <p class="text-xs text-[#58615D] mt-1">Se lee directamente en tu navegador con SheetJS (sin subir datos a servidores).</p>
        </label>

        ${renderPendingImportPanel()}
      </section>

      <!-- Gestión rápida de inventario -->
      <section class="bg-white border border-[#E4E2DA] rounded-2xl overflow-hidden">
        <div class="p-4 sm:p-5 border-b border-[#E4E2DA] flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <h2 class="text-base font-extrabold text-[#141917]">Gestión rápida de inventario</h2>
            <p class="text-xs text-[#58615D] mt-0.5">Activa o desactiva disponibilidad con un clic o actualiza precios USD al instante.</p>
          </div>
          <div class="flex items-center gap-2">
            <input
              id="admin-inventory-search"
              type="search"
              value="${escapeHtml(state.adminSearchQuery)}"
              placeholder="Buscar código, nombre o categoría…"
              class="h-10 px-3 text-sm bg-[#F6F5F1] border border-[#E4E2DA] rounded-xl focus:bg-white focus:border-[#0E6245] focus:outline-none w-full sm:w-64"
            />
            <button
              id="toggle-new-product-btn"
              type="button"
              class="shrink-0 h-10 px-3.5 rounded-xl bg-[#0E6245] hover:bg-[#0A4C35] text-white text-xs font-bold transition-colors"
            >
              ${state.showNewProductForm ? 'Cancelar' : '+ Producto'}
            </button>
          </div>
        </div>

        ${state.showNewProductForm ? renderNewProductForm() : ''}

        <div id="admin-inventory-list" class="divide-y divide-[#EFECE4]">
          <!-- Render dinámico -->
        </div>
      </section>
    </div>
  `;

  bindAdminEvents(container);
  renderAdminInventoryRows();
}

function renderAdminPinGate(container) {
  container.innerHTML = `
    <div class="max-w-sm mx-auto my-8 sm:my-14 bg-white border border-[#E4E2DA] rounded-3xl p-6 sm:p-7 shadow-sm text-center space-y-5">
      <div class="w-12 h-12 rounded-2xl bg-[#E6F4EE] text-[#0E6245] flex items-center justify-center mx-auto">
        <svg class="w-6 h-6" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
          <path stroke-linecap="round" stroke-linejoin="round" d="M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z"/>
        </svg>
      </div>
      <div>
        <h1 class="text-xl font-extrabold text-[#141917]">Acceso Administrativo</h1>
        <p class="text-sm text-[#58615D] mt-1">Ingresa tu PIN para actualizar la tasa, cargar Excel o editar el inventario.</p>
      </div>

      <form id="admin-pin-form" class="space-y-3">
        <input
          id="admin-pin-input"
          type="password"
          inputmode="numeric"
          autocomplete="off"
          placeholder="PIN"
          required
          class="w-full h-12 px-4 text-center text-2xl font-extrabold tracking-[0.35em] rounded-xl border border-[#CECCC3] bg-[#FAF9F6] focus:bg-white focus:border-[#0E6245] focus:outline-none"
        />
        <p id="admin-pin-error" class="hidden text-xs font-bold text-[#B42318]">PIN incorrecto. Intenta nuevamente.</p>
        <button type="submit" class="w-full h-11 rounded-xl bg-[#141917] hover:bg-[#242B28] text-white font-bold text-sm transition-colors">
          Entrar al panel
        </button>
      </form>

      <div class="pt-3 border-t border-[#EFECE4] space-y-2">
        <p class="text-xs text-[#6B736F]">PIN inicial de demostración: <strong class="font-mono text-[#141917]">1234</strong> (puedes cambiarlo dentro).</p>
        <a href="#/" class="inline-block text-xs font-bold text-[#0E6245] hover:underline">← Volver al catálogo público</a>
      </div>
    </div>
  `;

  const form = container.querySelector('#admin-pin-form');
  const input = container.querySelector('#admin-pin-input');
  const errEl = container.querySelector('#admin-pin-error');
  setTimeout(() => input?.focus(), 60);

  form?.addEventListener('submit', (e) => {
    e.preventDefault();
    if (input.value.trim() === String(state.config.adminPin)) {
      state.adminUnlocked = true;
      storeRepository.setAdminUnlocked(true);
      renderAdminView();
      showToast('Panel desbloqueado');
    } else {
      errEl.classList.remove('hidden');
      input.select();
    }
  });
}

function renderPendingImportPanel() {
  const imp = state.pendingImport;
  if (!imp) return '';

  const categories = Array.from(new Set(imp.products.map((p) => p.category)));

  return `
    <div class="rounded-2xl border border-[#0E6245]/30 bg-[#E6F4EE]/60 p-4 space-y-3">
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
        <div>
          <p class="text-sm font-extrabold text-[#141917]">
            Archivo listo: ${imp.products.length} productos detectados
          </p>
          <p class="text-xs text-[#3F4844]">
            Hoja "${escapeHtml(imp.sheetName)}" · Categorías: ${escapeHtml(categories.join(', '))}
          </p>
        </div>
        <button id="cancel-import-btn" type="button" class="text-xs font-bold text-[#58615D] hover:text-[#141917] self-start sm:self-center">
          Cancelar
        </button>
      </div>

      ${
        imp.warnings.length
          ? `<div class="rounded-xl bg-[#FEF3C7] border border-[#FCD34D] p-2.5 text-xs text-[#92400E] space-y-0.5 max-h-24 overflow-y-auto">
               ${imp.warnings.map((w) => `<div>• ${escapeHtml(w)}</div>`).join('')}
             </div>`
          : ''
      }

      <div class="flex flex-wrap items-center gap-4 text-xs font-semibold text-[#141917]">
        <label class="inline-flex items-center gap-1.5 cursor-pointer">
          <input type="radio" name="importMode" value="replace" ${state.importMode === 'replace' ? 'checked' : ''} class="accent-[#0E6245]" />
          Reemplazar catálogo actual
        </label>
        <label class="inline-flex items-center gap-1.5 cursor-pointer">
          <input type="radio" name="importMode" value="merge" ${state.importMode === 'merge' ? 'checked' : ''} class="accent-[#0E6245]" />
          Actualizar / agregar por código
        </label>
      </div>

      <div class="overflow-x-auto rounded-xl border border-[#CECCC3] bg-white">
        <table class="w-full text-left text-xs">
          <thead class="bg-[#FAF9F6] text-[#58615D] border-b border-[#E4E2DA]">
            <tr>
              <th class="px-3 py-2 font-bold">Código</th>
              <th class="px-3 py-2 font-bold">Nombre</th>
              <th class="px-3 py-2 font-bold">Categoría</th>
              <th class="px-3 py-2 font-bold text-right">Precio USD</th>
              <th class="px-3 py-2 font-bold">Estado</th>
            </tr>
          </thead>
          <tbody class="divide-y divide-[#EFECE4]">
            ${imp.products
              .slice(0, 5)
              .map(
                (p) => `
                  <tr>
                    <td class="px-3 py-1.5 font-mono text-[11px] text-[#58615D]">${escapeHtml(p.code)}</td>
                    <td class="px-3 py-1.5 font-semibold text-[#141917]">${escapeHtml(p.name)}</td>
                    <td class="px-3 py-1.5 text-[#58615D]">${escapeHtml(p.category)}</td>
                    <td class="px-3 py-1.5 text-right tabular-nums font-bold">${formatUsd(p.priceUsd)}</td>
                    <td class="px-3 py-1.5">${escapeHtml(p.status)}</td>
                  </tr>
                `
              )
              .join('')}
          </tbody>
        </table>
      </div>
      ${imp.products.length > 5 ? `<p class="text-[11px] text-[#58615D]">Mostrando primeros 5 de ${imp.products.length} productos.</p>` : ''}

      <button id="apply-import-btn" type="button" class="h-10 px-5 rounded-xl bg-[#0E6245] hover:bg-[#0A4C35] text-white text-sm font-bold transition-colors">
        Aplicar importación al catálogo
      </button>
    </div>
  `;
}

function renderNewProductForm() {
  return `
    <form id="new-product-form" class="p-4 sm:p-5 bg-[#FAF9F6] border-b border-[#E4E2DA] grid grid-cols-1 sm:grid-cols-6 gap-3">
      <div class="sm:col-span-1">
        <label class="block text-[11px] font-bold text-[#58615D] mb-1">Código *</label>
        <input name="code" type="text" required placeholder="DES-010" class="w-full h-9 px-2.5 text-xs rounded-lg border border-[#CECCC3] bg-white" />
      </div>
      <div class="sm:col-span-2">
        <label class="block text-[11px] font-bold text-[#58615D] mb-1">Nombre *</label>
        <input name="name" type="text" required placeholder="Pasta Espagueti 500g" class="w-full h-9 px-2.5 text-xs rounded-lg border border-[#CECCC3] bg-white" />
      </div>
      <div class="sm:col-span-1">
        <label class="block text-[11px] font-bold text-[#58615D] mb-1">Categoría *</label>
        <input name="category" type="text" required placeholder="Despensa" class="w-full h-9 px-2.5 text-xs rounded-lg border border-[#CECCC3] bg-white" />
      </div>
      <div class="sm:col-span-1">
        <label class="block text-[11px] font-bold text-[#58615D] mb-1">Precio USD *</label>
        <input name="priceUsd" type="number" step="0.01" min="0.01" required placeholder="1.80" class="w-full h-9 px-2.5 text-xs tabular-nums rounded-lg border border-[#CECCC3] bg-white" />
      </div>
      <div class="sm:col-span-1 flex items-end">
        <button type="submit" class="w-full h-9 rounded-lg bg-[#141917] hover:bg-[#242B28] text-white text-xs font-bold">
          Guardar
        </button>
      </div>
    </form>
  `;
}

function renderAdminInventoryRows() {
  const listEl = document.getElementById('admin-inventory-list');
  if (!listEl) return;

  const q = normalizeText(state.adminSearchQuery.trim());
  const rows = state.products.filter((p) => {
    if (!q) return true;
    return normalizeText(`${p.code} ${p.name} ${p.category}`).includes(q);
  });

  if (!rows.length) {
    listEl.innerHTML = `<div class="p-8 text-center text-sm text-[#58615D]">No hay productos que coincidan con tu búsqueda.</div>`;
    return;
  }

  const rate = state.config.exchangeRate;

  listEl.innerHTML = rows
    .map((p) => {
      const available = p.status !== 'Agotado';
      return `
        <div class="p-3.5 sm:px-5 flex flex-col sm:flex-row sm:items-center justify-between gap-3 hover:bg-[#FAF9F6] transition-colors" data-inv-row="${escapeHtml(p.code)}">
          <div class="flex items-start gap-3 min-w-0 flex-1">
            <img
              src="${escapeHtml(p.image || getFallbackImageDataUri(p.category))}"
              alt="${escapeHtml(p.name)}"
              class="w-11 h-11 rounded-xl object-cover bg-[#F7F6F2] border border-[#E4E2DA] shrink-0"
              onerror="this.src='${escapeHtml(getFallbackImageDataUri(p.category))}'"
            />
            <div class="min-w-0 flex-1">
              <div class="flex items-center gap-2 flex-wrap">
                <span class="font-mono text-[11px] font-bold text-[#58615D] bg-[#F0EFEA] px-1.5 py-0.5 rounded">${escapeHtml(p.code)}</span>
                <span class="font-bold text-sm text-[#141917] truncate">${escapeHtml(p.name)}</span>
              </div>
              <div class="flex items-center gap-2 mt-1 flex-wrap text-[11px] text-[#58615D]">
                <span>${escapeHtml(p.category)}</span>
                <span>·</span>
                <button
                  type="button"
                  data-inv-flag="bestseller"
                  data-code="${escapeHtml(p.code)}"
                  class="px-1.5 py-0.5 rounded font-bold border ${p.bestseller ? 'bg-[#141917] text-white border-[#141917]' : 'bg-white text-[#6B736F] border-[#E4E2DA]'}"
                >Más vendido</button>
                <button
                  type="button"
                  data-inv-flag="promo"
                  data-code="${escapeHtml(p.code)}"
                  class="px-1.5 py-0.5 rounded font-bold border ${p.promo ? 'bg-[#FEF3C7] text-[#92400E] border-[#FCD34D]' : 'bg-white text-[#6B736F] border-[#E4E2DA]'}"
                >Promo</button>
              </div>
            </div>
          </div>

          <div class="flex items-center justify-between sm:justify-end gap-3 shrink-0">
            <!-- Editor rápido de precio USD -->
            <div class="flex flex-col items-end">
              <div class="flex items-center gap-1">
                <span class="text-xs font-bold text-[#58615D]">$</span>
                <input
                  type="number"
                  step="0.01"
                  min="0.01"
                  value="${p.priceUsd.toFixed(2)}"
                  data-inv-price="${escapeHtml(p.code)}"
                  class="w-20 h-9 px-2 text-right text-sm font-extrabold tabular-nums rounded-lg border border-[#CECCC3] bg-white focus:border-[#0E6245] focus:outline-none"
                  aria-label="Precio USD de ${escapeHtml(p.name)}"
                />
              </div>
              <span class="text-[11px] font-semibold tabular-nums text-[#0E6245] mt-0.5" data-inv-bs="${escapeHtml(p.code)}">
                ${formatBs(p.priceUsd, rate)}
              </span>
            </div>

            <!-- Interruptor de disponibilidad -->
            <button
              type="button"
              role="switch"
              aria-checked="${available ? 'true' : 'false'}"
              data-inv-toggle="${escapeHtml(p.code)}"
              class="switch-btn inline-flex items-center gap-2 text-xs font-bold ${available ? 'text-[#0D653D]' : 'text-[#B42318]'}"
              title="Cambiar disponibilidad"
            >
              <span class="switch-track"></span>
              <span class="w-16 text-left">${available ? 'Disponible' : 'Agotado'}</span>
            </button>

            <!-- Eliminar -->
            <button
              type="button"
              data-inv-delete="${escapeHtml(p.code)}"
              class="p-2 rounded-lg text-[#8A918E] hover:text-[#B42318] hover:bg-[#FEF3F2] transition-colors"
              aria-label="Eliminar ${escapeHtml(p.name)}"
              title="Eliminar producto"
            >
              <svg class="w-4 h-4" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2">
                <path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6M1 7h22M9 7V4a1 1 0 011-1h4a1 1 0 011 1v3"/>
              </svg>
            </button>
          </div>
        </div>
      `;
    })
    .join('');

  listEl.querySelectorAll('[data-inv-toggle]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const code = btn.dataset.invToggle;
      const product = state.products.find((item) => item.code === code);
      if (!product) return;
      product.status = product.status === 'Agotado' ? 'Disponible' : 'Agotado';
      await storeRepository.saveProducts(state.products);
      renderAdminView();
      showToast(`${product.name}: ${product.status}`);
    });
  });

  listEl.querySelectorAll('[data-inv-price]').forEach((input) => {
    input.addEventListener('change', async () => {
      const code = input.dataset.invPrice;
      const product = state.products.find((item) => item.code === code);
      const val = parseFloat(input.value);
      if (!product || !Number.isFinite(val) || val <= 0) {
        input.value = product ? product.priceUsd.toFixed(2) : '';
        showToast('Precio USD inválido', 'error');
        return;
      }
      product.priceUsd = Math.round(val * 100) / 100;
      input.value = product.priceUsd.toFixed(2);
      await storeRepository.saveProducts(state.products);
      const bsSpan = listEl.querySelector(`[data-inv-bs="${CSS.escape(code)}"]`);
      if (bsSpan) bsSpan.textContent = formatBs(product.priceUsd, state.config.exchangeRate);
      showToast(`Precio actualizado: ${formatUsd(product.priceUsd)}`);
    });
  });

  listEl.querySelectorAll('[data-inv-flag]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const code = btn.dataset.code;
      const flag = btn.dataset.invFlag;
      const product = state.products.find((item) => item.code === code);
      if (!product) return;
      product[flag] = !product[flag];
      await storeRepository.saveProducts(state.products);
      renderAdminInventoryRows();
    });
  });

  listEl.querySelectorAll('[data-inv-delete]').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const code = btn.dataset.invDelete;
      const product = state.products.find((item) => item.code === code);
      if (!product) return;
      if (!window.confirm(`¿Eliminar "${product.name}" (${code}) del catálogo?`)) return;
      state.products = state.products.filter((item) => item.code !== code);
      state.cart = state.cart.filter((item) => item.code !== code);
      await Promise.all([
        storeRepository.saveProducts(state.products),
        storeRepository.saveCart(state.cart)
      ]);
      updateCartBadge();
      renderAdminView();
      showToast('Producto eliminado', 'info');
    });
  });
}

function bindAdminEvents(container) {
  // Bloquear sesión admin
  container.querySelector('#admin-lock-btn')?.addEventListener('click', () => {
    state.adminUnlocked = false;
    storeRepository.setAdminUnlocked(false);
    renderAdminView();
    showToast('Panel bloqueado', 'info');
  });

  // Restaurar demo
  container.querySelector('#admin-reset-demo-btn')?.addEventListener('click', async () => {
    if (!window.confirm('¿Restaurar los 157 productos de Sabores VyM362.CA y la configuración inicial?')) return;
    const { config, products } = await storeRepository.resetDemoData();
    state.config = config;
    state.products = products;
    state.pendingImport = null;
    state.cart = [];
    await storeRepository.saveCart([]);
    renderChrome();
    renderAdminView();
    showToast('Datos de demostración restaurados');
  });

  // Tasa del día
  const rateInput = container.querySelector('#admin-rate-input');
  const ratePreview = container.querySelector('#admin-rate-preview');
  rateInput?.addEventListener('input', () => {
    const val = parseFloat(rateInput.value);
    if (ratePreview && Number.isFinite(val) && val > 0) {
      ratePreview.textContent = `Ejemplo: $10.00 = ${formatBs(10, val)}`;
    }
  });

  container.querySelector('#admin-rate-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const val = parseFloat(rateInput.value);
    if (!Number.isFinite(val) || val <= 0) {
      showToast('Ingresa una tasa válida mayor a 0', 'error');
      return;
    }
    state.config.exchangeRate = Math.round(val * 100) / 100;
    state.config.rateUpdatedAt = new Date().toISOString();
    await storeRepository.saveConfig(state.config);
    renderChrome();
    renderAdminView();
    showToast(`Tasa actualizada a ${formatRate(state.config.exchangeRate)}`);
  });

  // Configuración rápida
  container.querySelector('#admin-config-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const topBarMessage = container.querySelector('#cfg-topbar').value.trim();
    const whatsappRaw = container.querySelector('#cfg-whatsapp').value.trim();
    const storeName = container.querySelector('#cfg-store-name').value.trim();
    const address = container.querySelector('#cfg-address').value.trim();
    const pin = container.querySelector('#cfg-pin').value.trim();

    if (sanitizePhone(whatsappRaw).length < 8) {
      showToast('El número de WhatsApp debe incluir código de país (ej. 58412...)', 'error');
      return;
    }
    if (pin.length < 4) {
      showToast('El PIN debe tener al menos 4 caracteres', 'error');
      return;
    }

    state.config = {
      ...state.config,
      topBarMessage: topBarMessage || state.config.topBarMessage,
      whatsappNumber: sanitizePhone(whatsappRaw),
      storeName: storeName || state.config.storeName,
      address: address || state.config.address,
      adminPin: pin
    };
    await storeRepository.saveConfig(state.config);
    renderChrome();
    showToast('Configuración guardada');
  });

  // Descargar plantilla .xlsx
  container.querySelector('#download-template-btn')?.addEventListener('click', () => {
    try {
      downloadCatalogTemplate(state.products);
      showToast('Plantilla plantilla-catalogo.xlsx descargada');
    } catch (err) {
      showToast(err.message, 'error');
    }
  });

  // Importación de archivo Excel
  const fileInput = container.querySelector('#excel-file-input');
  const dropzone = container.querySelector('#excel-dropzone');

  async function processExcelFile(file) {
    if (!file) return;
    try {
      const parsed = await parseCatalogFile(file);
      state.pendingImport = parsed;
      renderAdminView();
      showToast(`${parsed.products.length} productos leídos de ${file.name}`);
    } catch (err) {
      showToast(err.message || 'Error al leer el archivo Excel', 'error');
    }
  }

  fileInput?.addEventListener('change', (e) => {
    processExcelFile(e.target.files?.[0]);
  });

  if (dropzone) {
    ['dragenter', 'dragover'].forEach((evt) => {
      dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dropzone.classList.add('border-[#0E6245]', 'bg-[#E6F4EE]/50');
      });
    });
    ['dragleave', 'drop'].forEach((evt) => {
      dropzone.addEventListener(evt, (e) => {
        e.preventDefault();
        dropzone.classList.remove('border-[#0E6245]', 'bg-[#E6F4EE]/50');
      });
    });
    dropzone.addEventListener('drop', (e) => {
      const file = e.dataTransfer?.files?.[0];
      if (file) processExcelFile(file);
    });
  }

  // Controles de vista previa de importación
  container.querySelectorAll('input[name="importMode"]').forEach((radio) => {
    radio.addEventListener('change', () => {
      state.importMode = radio.value;
    });
  });

  container.querySelector('#cancel-import-btn')?.addEventListener('click', () => {
    state.pendingImport = null;
    renderAdminView();
  });

  container.querySelector('#apply-import-btn')?.addEventListener('click', async () => {
    if (!state.pendingImport) return;
    if (state.importMode === 'replace') {
      state.products = [...state.pendingImport.products];
    } else {
      const map = new Map(state.products.map((p) => [p.code.toLowerCase(), p]));
      state.pendingImport.products.forEach((incoming) => {
        const key = incoming.code.toLowerCase();
        const prev = map.get(key);
        map.set(key, {
          ...prev,
          ...incoming,
          image: incoming.image || prev?.image || ''
        });
      });
      state.products = Array.from(map.values());
    }

    state.cart = state.cart.filter((item) => state.products.some((p) => p.code === item.code));
    await Promise.all([
      storeRepository.saveProducts(state.products),
      storeRepository.saveCart(state.cart)
    ]);

    const importedCount = state.pendingImport.products.length;
    state.pendingImport = null;
    updateCartBadge();
    renderAdminView();
    showToast(`Catálogo actualizado (${importedCount} productos importados)`);
  });

  // Buscador de inventario
  container.querySelector('#admin-inventory-search')?.addEventListener('input', (e) => {
    state.adminSearchQuery = e.target.value;
    renderAdminInventoryRows();
  });

  // Nuevo producto manual
  container.querySelector('#toggle-new-product-btn')?.addEventListener('click', () => {
    state.showNewProductForm = !state.showNewProductForm;
    renderAdminView();
  });

  container.querySelector('#new-product-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const fd = new FormData(e.target);
    const code = String(fd.get('code') || '').trim().toUpperCase();
    const name = String(fd.get('name') || '').trim();
    const category = String(fd.get('category') || '').trim();
    const priceUsd = parseFloat(String(fd.get('priceUsd') || ''));

    if (!code || !name || !category || !Number.isFinite(priceUsd) || priceUsd <= 0) {
      showToast('Completa todos los campos del producto', 'error');
      return;
    }
    if (state.products.some((p) => p.code.toLowerCase() === code.toLowerCase())) {
      showToast(`Ya existe un producto con el código ${code}`, 'error');
      return;
    }

    state.products.unshift({
      code,
      name,
      presentation: 'Unidad',
      category,
      priceUsd: Math.round(priceUsd * 100) / 100,
      status: 'Disponible',
      image: '',
      bestseller: false,
      promo: false
    });
    state.showNewProductForm = false;
    await storeRepository.saveProducts(state.products);
    renderAdminView();
    showToast(`Producto ${name} agregado`);
  });
}

/* =========================
   EVENTOS GLOBALES
   ========================= */

function syncSearch(value) {
  state.searchQuery = value;
  const desktop = document.getElementById('search-input-desktop');
  const mobile = document.getElementById('search-input-mobile');
  const clearDesktop = document.getElementById('search-clear-desktop');
  const clearMobile = document.getElementById('search-clear-mobile');

  if (desktop && desktop.value !== value) desktop.value = value;
  if (mobile && mobile.value !== value) mobile.value = value;

  clearDesktop?.classList.toggle('hidden', !value);
  clearMobile?.classList.toggle('hidden', !value);

  renderProductsGrid();
}

function bindGlobalEvents() {
  window.addEventListener('hashchange', handleRouteChange);

  // Buscadores desktop y móvil sincronizados
  document.getElementById('search-input-desktop')?.addEventListener('input', (e) => syncSearch(e.target.value));
  document.getElementById('search-input-mobile')?.addEventListener('input', (e) => syncSearch(e.target.value));
  document.getElementById('search-clear-desktop')?.addEventListener('click', () => syncSearch(''));
  document.getElementById('search-clear-mobile')?.addEventListener('click', () => syncSearch(''));

  document.getElementById('reset-filters-btn')?.addEventListener('click', () => {
    state.activeFilter = 'Todos';
    syncSearch('');
    renderCategoryFilters();
  });

  // Carrito drawer
  document.getElementById('open-cart-btn')?.addEventListener('click', openCartDrawer);
  document.getElementById('close-cart-btn')?.addEventListener('click', closeCartDrawer);
  document.getElementById('cart-backdrop')?.addEventListener('click', closeCartDrawer);
  document.getElementById('clear-cart-btn')?.addEventListener('click', clearCart);
  document.getElementById('send-whatsapp-btn')?.addEventListener('click', handleSendOrder);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !document.getElementById('cart-overlay')?.classList.contains('hidden')) {
      closeCartDrawer();
    }
  });

  // Dirección condicional cuando selecciona Delivery
  document.querySelectorAll('input[name="deliveryMethod"]').forEach((radio) => {
    radio.addEventListener('change', () => {
      const wrap = document.getElementById('delivery-address-wrap');
      const isDelivery = radio.value === 'Delivery' && radio.checked;
      wrap?.classList.toggle('hidden', !isDelivery);
      if (isDelivery) {
        setTimeout(() => document.getElementById('cust-address')?.focus(), 80);
      }
    });
  });

  // Limpiar mensaje de error al escribir en checkout
  ['cust-name', 'cust-id-number', 'cust-phone', 'cust-address', 'cust-payment'].forEach((id) => {
    const el = document.getElementById(id);
    if (!el) return;
    el.addEventListener('input', () => setFieldError(el, ''));
    el.addEventListener('change', () => setFieldError(el, ''));
  });
}

init();
