/**
 * Datos iniciales de demostración para el catálogo multimoneda.
 * 8 productos en 3 categorías distintas + configuración editable desde /admin.
 */

export const INITIAL_CONFIG = {
  storeName: 'Bodegón La Esquina',
  storeTagline: 'Víveres frescos, atención directa y entrega el mismo día',
  topBarMessage: 'Hoy abierto: 8:00 a. m. – 8:00 p. m.',
  exchangeRate: 54.85,
  rateUpdatedAt: new Date().toISOString(),
  whatsappNumber: '584121234567',
  adminPin: '1234',
  address: 'Av. Principal de Los Dos Caminos, Local 14, Caracas',
  mapsUrl: 'https://maps.google.com/?q=Los+Dos+Caminos+Caracas',
  scheduleList: [
    { days: 'Lunes a Sábado', hours: '8:00 a. m. – 8:00 p. m.' },
    { days: 'Domingos y Feriados', hours: '9:00 a. m. – 4:00 p. m.' }
  ],
  faqs: [
    {
      q: '¿Cómo se calcula el precio en bolívares?',
      a: 'Todos los precios en Bs. se calculan automáticamente multiplicando el precio en USD por la tasa vigente indicada en la barra superior.'
    },
    {
      q: '¿Cuánto tarda el delivery y cuál es la cobertura?',
      a: 'Realizamos entregas el mismo día en zonas cercanas en un plazo estimado de 30 a 60 minutos. El costo de envío se confirma al validar tu dirección por WhatsApp.'
    },
    {
      q: '¿Cómo pago con Cashea, Pago Móvil o Punto de Venta?',
      a: 'Selecciona tu método preferido al finalizar el pedido. Al abrirse WhatsApp te enviaremos los datos exactos de pago o confirmaremos tu cuota Cashea antes de despachar.'
    }
  ]
};

export const INITIAL_PRODUCTS = [
  {
    code: 'DES-001',
    name: 'Harina de Maíz Blanco Precocida',
    presentation: 'Paquete 1 kg',
    category: 'Despensa',
    priceUsd: 1.35,
    status: 'Disponible',
    image: './assets/harina-maiz.jpg',
    bestseller: true,
    promo: false
  },
  {
    code: 'DES-002',
    name: 'Arroz Premium Grano Largo',
    presentation: 'Bolsa 1 kg',
    category: 'Despensa',
    priceUsd: 1.60,
    status: 'Disponible',
    image: './assets/arroz-premium.jpg',
    bestseller: true,
    promo: true
  },
  {
    code: 'DES-003',
    name: 'Aceite de Girasol Refinado',
    presentation: 'Botella 1 L',
    category: 'Despensa',
    priceUsd: 3.45,
    status: 'Disponible',
    image: './assets/aceite-girasol.jpg',
    bestseller: false,
    promo: true
  },
  {
    code: 'LAC-001',
    name: 'Queso Llanero Duro Artesanal',
    presentation: 'Bloque 500 g',
    category: 'Lácteos y Charcutería',
    priceUsd: 4.20,
    status: 'Disponible',
    image: './assets/queso-llanero.jpg',
    bestseller: true,
    promo: false
  },
  {
    code: 'LAC-002',
    name: 'Leche Entera en Polvo',
    presentation: 'Bolsa 400 g',
    category: 'Lácteos y Charcutería',
    priceUsd: 4.80,
    status: 'Disponible',
    image: './assets/leche-polvo.jpg',
    bestseller: false,
    promo: false
  },
  {
    code: 'LAC-003',
    name: 'Jamón de Pierna Rebanado',
    presentation: 'Bandeja 250 g',
    category: 'Lácteos y Charcutería',
    priceUsd: 3.90,
    status: 'Agotado',
    image: './assets/jamon-pierna.svg',
    bestseller: false,
    promo: false
  },
  {
    code: 'BEB-001',
    name: 'Café Molido Tostado Oscuro',
    presentation: 'Empaque al vacío 250 g',
    category: 'Bebidas y Café',
    priceUsd: 2.95,
    status: 'Disponible',
    image: './assets/cafe-molido.jpg',
    bestseller: true,
    promo: true
  },
  {
    code: 'BEB-002',
    name: 'Jugo de Naranja 100% Natural',
    presentation: 'Botella de vidrio 1 L',
    category: 'Bebidas y Café',
    priceUsd: 2.40,
    status: 'Disponible',
    image: './assets/jugo-naranja.svg',
    bestseller: false,
    promo: false
  }
];
