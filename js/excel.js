/**
 * Integración con SheetJS (xlsx) vía CDN para importar y exportar catálogos Excel.
 * Columnas obligatorias/soportadas:
 * Codigo, Nombre, Categoria, PrecioUSD, Estado (Disponible/Agotado), Imagen (opcional)
 * Columnas extra opcionales: Presentacion, Destacado (Si/No), Promocion (Si/No)
 */

function normalizeHeader(header) {
  return String(header || '')
    .trim()
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]/g, '');
}

function parsePrice(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : NaN;
  const cleaned = String(value || '')
    .trim()
    .replace(/[^0-9,.-]/g, '')
    .replace(/\.(?=\d{3}(?:[.,]|$))/g, '')
    .replace(',', '.');
  const num = parseFloat(cleaned);
  return Number.isFinite(num) ? num : NaN;
}

function parseStatus(value) {
  const norm = normalizeHeader(value);
  if (['agotado', 'no', 'inactivo', 'sinexistencia', '0', 'false', 'off'].includes(norm)) {
    return 'Agotado';
  }
  return 'Disponible';
}

function parseBooleanFlag(value) {
  const norm = normalizeHeader(value);
  return ['si', 'yes', 'true', '1', 'x', 'destacado', 'promo', 'promocion'].includes(norm);
}

function pickField(normalizedRow, aliases) {
  for (const key of aliases) {
    if (normalizedRow[key] !== undefined && normalizedRow[key] !== '') {
      return normalizedRow[key];
    }
  }
  return '';
}

export function ensureSheetJsLoaded() {
  if (typeof window.XLSX === 'undefined') {
    throw new Error(
      'No se pudo cargar la librería SheetJS (xlsx). Verifica tu conexión a internet e intenta de nuevo.'
    );
  }
  return window.XLSX;
}

/**
 * Lee un archivo .xlsx, .xls o .csv desde el navegador y lo convierte en productos válidos.
 */
export async function parseCatalogFile(file) {
  const XLSX = ensureSheetJsLoaded();
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });

  const preferredSheet =
    workbook.SheetNames.find((n) => normalizeHeader(n) === 'productos') ||
    workbook.SheetNames.find((n) => normalizeHeader(n) === 'catalogo') ||
    workbook.SheetNames[0];
  if (!preferredSheet) {
    throw new Error('El archivo no contiene hojas de cálculo.');
  }

  const sheet = workbook.Sheets[preferredSheet];
  const rawRows = XLSX.utils.sheet_to_json(sheet, { defval: '' });

  if (!rawRows.length) {
    throw new Error('La hoja de productos está vacía. Usa la plantilla de ejemplo.');
  }

  const products = [];
  const warnings = [];
  const seenCodes = new Set();

  rawRows.forEach((rawRow, idx) => {
    const rowNum = idx + 2; // +1 encabezado, +1 base 1
    const normRow = {};
    Object.entries(rawRow).forEach(([k, v]) => {
      normRow[normalizeHeader(k)] = v;
    });

    const rawName = String(pickField(normRow, ['nombre', 'producto', 'descripcion', 'name'])).trim();
    const rawCode = String(
      pickField(normRow, ['codigo', 'sku', 'codigodebarras', 'barcode', 'code'])
    ).trim();
    const rawCategory = String(pickField(normRow, ['categoria', 'rubro', 'grupo', 'category'])).trim() || 'General';
    const rawPrice = pickField(normRow, ['preciousd', 'precio', 'usd', 'priceusd', 'price', 'preciodolares']);
    const rawStatus = pickField(normRow, ['estado', 'disponibilidad', 'disponible', 'activo', 'status']);
    const rawImage = String(pickField(normRow, ['imagen', 'image', 'foto', 'urlimagen'])).trim();
    const rawPresentation = String(pickField(normRow, ['presentacion', 'unidad', 'tamano', 'peso', 'presentation'])).trim();
    const rawBestseller = pickField(normRow, ['destacado', 'masvendido', 'lomasvendido', 'bestseller']);
    const rawPromo = pickField(normRow, ['promocion', 'promo', 'oferta']);

    if (!rawName || /^[.\s\-_]+$/.test(rawName)) {
      warnings.push(`Fila ${rowNum}: omitida (sin nombre válido).`);
      return;
    }

    const priceUsd = parsePrice(rawPrice);
    if (!Number.isFinite(priceUsd) || priceUsd <= 0) {
      warnings.push(`Fila ${rowNum} ("${rawName}"): precio USD inválido ("${rawPrice}").`);
      return;
    }

    let code = rawCode || `IMP-${String(idx + 1).padStart(3, '0')}`;
    if (seenCodes.has(code.toLowerCase())) {
      code = `${code}-${idx + 1}`;
      warnings.push(`Fila ${rowNum}: código repetido ajustado a "${code}".`);
    }
    seenCodes.add(code.toLowerCase());

    products.push({
      code,
      name: rawName,
      presentation: rawPresentation || 'Unidad',
      category: rawCategory,
      priceUsd: Math.round(priceUsd * 100) / 100,
      status: parseStatus(rawStatus),
      image: rawImage,
      bestseller: parseBooleanFlag(rawBestseller),
      promo: parseBooleanFlag(rawPromo)
    });
  });

  if (!products.length) {
    throw new Error(
      'No se encontraron productos válidos. Asegúrate de incluir columnas: Codigo, Nombre, Categoria, PrecioUSD, Estado.'
    );
  }

  return {
    sheetName: preferredSheet,
    totalRows: rawRows.length,
    products,
    warnings
  };
}

/**
 * Descarga una plantilla .xlsx lista para editar, prellenada con el formato esperado.
 */
export function downloadCatalogTemplate(currentProducts = []) {
  const XLSX = ensureSheetJsLoaded();

  const source = currentProducts.length
    ? currentProducts
    : [
        {
          code: 'DES-001',
          name: 'Harina de Maíz Blanco',
          presentation: 'Paquete 1 kg',
          category: 'Despensa',
          priceUsd: 1.35,
          status: 'Disponible',
          image: '',
          bestseller: true,
          promo: false
        }
      ];

  const rows = source.map((p) => ({
    Codigo: p.code,
    Nombre: p.name,
    Categoria: p.category,
    PrecioUSD: Number(p.priceUsd),
    Estado: p.status === 'Agotado' ? 'Agotado' : 'Disponible',
    Imagen: p.image && p.image.startsWith('http') ? p.image : '',
    Presentacion: p.presentation || '',
    Destacado: p.bestseller ? 'Si' : 'No',
    Promocion: p.promo ? 'Si' : 'No'
  }));

  const worksheet = XLSX.utils.json_to_sheet(rows);
  worksheet['!cols'] = [
    { wch: 12 }, // Codigo
    { wch: 34 }, // Nombre
    { wch: 24 }, // Categoria
    { wch: 12 }, // PrecioUSD
    { wch: 14 }, // Estado
    { wch: 36 }, // Imagen
    { wch: 20 }, // Presentacion
    { wch: 12 }, // Destacado
    { wch: 12 }  // Promocion
  ];

  const instructions = [
    ['Columna', 'Obligatoria', 'Descripción / Ejemplo'],
    ['Codigo', 'Recomendada', 'Código único o SKU. Ej: DES-001'],
    ['Nombre', 'Sí', 'Nombre visible del producto. Ej: Arroz Premium'],
    ['Categoria', 'Sí', 'Agrupa los filtros superiores. Ej: Despensa'],
    ['PrecioUSD', 'Sí', 'Número en dólares (usa punto o coma). Ej: 1.60'],
    ['Estado', 'Sí', 'Disponible o Agotado'],
    ['Imagen', 'Opcional', 'URL pública https://... (si queda vacía se muestra ícono limpio)'],
    ['Presentacion', 'Opcional', 'Ej: Bolsa 1 kg, Botella 1 L'],
    ['Destacado', 'Opcional', 'Si / No — aparece en el filtro "Lo más vendido"'],
    ['Promocion', 'Opcional', 'Si / No — aparece en el filtro "Promociones"']
  ];
  const guideSheet = XLSX.utils.aoa_to_sheet(instructions);
  guideSheet['!cols'] = [{ wch: 16 }, { wch: 14 }, { wch: 56 }];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Catalogo');
  XLSX.utils.book_append_sheet(workbook, guideSheet, 'Guia_Columnas');

  XLSX.writeFile(workbook, 'plantilla-catalogo.xlsx');
}
