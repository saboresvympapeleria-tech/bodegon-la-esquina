# Bodegón La Esquina — Catálogo Multimoneda y Pedidos por WhatsApp

Aplicación web móvil primero (`mobile-first`), rápida y sin paso de compilación, construida con **HTML5**, **Tailwind CSS**, **JavaScript ES Modules**, **localStorage** y **SheetJS (`xlsx`) vía CDN**.

## Estructura del proyecto

```
tienda-whatsapp/
├── index.html          # Vista pública (/) y contenedor del panel (#/admin)
├── css/
│   └── styles.css      # Tokens visuales, animaciones, switches y accesibilidad
├── js/
│   ├── data.js         # 8 productos demo en 3 categorías + configuración inicial
│   ├── storage.js      # Repositorio localStorage + plantilla SupabaseAdapterBlueprint
│   ├── excel.js        # Importador y generador de plantilla .xlsx (SheetJS CDN)
│   ├── whatsapp.js     # Formateo USD / Bs. y constructor de enlaces wa.me
│   └── app.js          # Lógica interactiva de tienda, carrito, checkout y /admin
└── assets/             # Imágenes optimizadas de los productos de muestra
```

## Cómo ejecutar localmente

Por usar ES Modules (`type="module"`), ábrela con un servidor estático simple:

```bash
python3 -m http.server 8080
```

- **Tienda pública:** `http://localhost:8080/#/`
- **Panel administrativo:** `http://localhost:8080/#/admin`
- **PIN inicial de demostración:** `1234` (editable dentro del panel)

## Carga masiva por Excel (.xlsx)

En **Admin → Carga masiva por Excel (.xlsx)** puedes descargar la plantilla `plantilla-catalogo.xlsx` o subir tu propio archivo `.xlsx`, `.xls` o `.csv` con estas columnas:

| Columna | Requerida | Descripción |
| --- | --- | --- |
| `Codigo` | Recomendada | SKU o código único (`DES-001`) |
| `Nombre` | Sí | Nombre visible del producto |
| `Categoria` | Sí | Genera automáticamente los botones de filtro |
| `PrecioUSD` | Sí | Precio en dólares (acepta `.` o `,`) |
| `Estado` | Sí | `Disponible` o `Agotado` |
| `Imagen` | Opcional | URL pública `https://...` (si está vacía usa ícono limpio) |
| `Presentacion` | Opcional | Ej: `Paquete 1 kg`, `Botella 1 L` |
| `Destacado` | Opcional | `Si` / `No` (filtro *Lo más vendido*) |
| `Promocion` | Opcional | `Si` / `No` (filtro *Promociones*) |

## Conectar a Supabase o Firebase

Toda la persistencia pasa por `storeRepository` en `js/storage.js`. Para migrar desde `localStorage`:

1. Crea las tablas `store_config` y `products` en Supabase (o colecciones en Firestore).
2. Instancia `SupabaseAdapterBlueprint` (o tu adaptador Firebase) con las mismas 7 funciones async.
3. Llama a `storeRepository.setAdapter(miAdaptador)` antes de `init()` en `js/app.js`.
