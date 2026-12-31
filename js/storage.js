/**
 * Capa de persistencia desacoplada (Repository Pattern).
 * Por defecto usa localStorage, con interfaz async preparada para migrar
 * a Supabase o Firebase reemplazando únicamente el adaptador activo.
 */

import { INITIAL_CONFIG, INITIAL_PRODUCTS } from './data.js';

const STORAGE_KEYS = {
  config: 'sym_store_config_v2',
  products: 'sym_store_products_v2',
  cart: 'sym_store_cart_v2',
  adminSession: 'sym_admin_session_v2'
};

function safeReadJson(key, fallback) {
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return structuredClone(fallback);
    const parsed = JSON.parse(raw);
    return parsed ?? structuredClone(fallback);
  } catch {
    return structuredClone(fallback);
  }
}

function safeWriteJson(key, value) {
  try {
    window.localStorage.setItem(key, JSON.stringify(value));
    return true;
  } catch (err) {
    console.warn('No se pudo guardar en localStorage:', err);
    return false;
  }
}

/**
 * Adaptador local por defecto (localStorage).
 */
export class LocalStorageAdapter {
  async loadConfig() {
    const saved = safeReadJson(STORAGE_KEYS.config, null);
    if (!saved) {
      safeWriteJson(STORAGE_KEYS.config, INITIAL_CONFIG);
      return structuredClone(INITIAL_CONFIG);
    }
    return { ...INITIAL_CONFIG, ...saved };
  }

  async saveConfig(config) {
    const next = { ...INITIAL_CONFIG, ...config };
    safeWriteJson(STORAGE_KEYS.config, next);
    return next;
  }

  async loadProducts() {
    const saved = safeReadJson(STORAGE_KEYS.products, null);
    if (!Array.isArray(saved) || saved.length === 0) {
      safeWriteJson(STORAGE_KEYS.products, INITIAL_PRODUCTS);
      return structuredClone(INITIAL_PRODUCTS);
    }
    return saved;
  }

  async saveProducts(products) {
    safeWriteJson(STORAGE_KEYS.products, products);
    return products;
  }

  async loadCart() {
    const saved = safeReadJson(STORAGE_KEYS.cart, []);
    return Array.isArray(saved) ? saved : [];
  }

  async saveCart(cart) {
    safeWriteJson(STORAGE_KEYS.cart, cart);
    return cart;
  }

  async resetDemoData() {
    const freshConfig = { ...INITIAL_CONFIG, rateUpdatedAt: new Date().toISOString() };
    const freshProducts = structuredClone(INITIAL_PRODUCTS);
    safeWriteJson(STORAGE_KEYS.config, freshConfig);
    safeWriteJson(STORAGE_KEYS.products, freshProducts);
    return { config: freshConfig, products: freshProducts };
  }
}

/**
 * Plantilla de adaptador para conectar Supabase en el futuro.
 * Uso: crear un cliente con createClient(URL, ANON_KEY) y activar en storeRepository.
 */
export class SupabaseAdapterBlueprint {
  constructor(supabaseClient) {
    this.db = supabaseClient;
  }
  async loadConfig() {
    const { data, error } = await this.db.from('store_config').select('*').eq('id', 1).single();
    if (error) throw error;
    return data;
  }
  async saveConfig(config) {
    const { data, error } = await this.db.from('store_config').upsert({ id: 1, ...config }).select().single();
    if (error) throw error;
    return data;
  }
  async loadProducts() {
    const { data, error } = await this.db.from('products').select('*').order('category');
    if (error) throw error;
    return data;
  }
  async saveProducts(products) {
    const { error } = await this.db.from('products').upsert(products, { onConflict: 'code' });
    if (error) throw error;
    return products;
  }
  async loadCart() {
    return safeReadJson(STORAGE_KEYS.cart, []);
  }
  async saveCart(cart) {
    safeWriteJson(STORAGE_KEYS.cart, cart);
    return cart;
  }
  async resetDemoData() {
    throw new Error('resetDemoData no habilitado en producción.');
  }
}

export class StoreRepository {
  constructor(adapter = new LocalStorageAdapter()) {
    this.adapter = adapter;
  }

  setAdapter(adapter) {
    this.adapter = adapter;
  }

  loadConfig() { return this.adapter.loadConfig(); }
  saveConfig(config) { return this.adapter.saveConfig(config); }
  loadProducts() { return this.adapter.loadProducts(); }
  saveProducts(products) { return this.adapter.saveProducts(products); }
  loadCart() { return this.adapter.loadCart(); }
  saveCart(cart) { return this.adapter.saveCart(cart); }
  resetDemoData() { return this.adapter.resetDemoData(); }

  isAdminUnlocked() {
    try {
      return window.sessionStorage.getItem(STORAGE_KEYS.adminSession) === '1';
    } catch {
      return false;
    }
  }

  setAdminUnlocked(unlocked) {
    try {
      if (unlocked) window.sessionStorage.setItem(STORAGE_KEYS.adminSession, '1');
      else window.sessionStorage.removeItem(STORAGE_KEYS.adminSession);
    } catch {
      // sessionStorage bloqueado en modo privado estricto
    }
  }
}

export const storeRepository = new StoreRepository();
