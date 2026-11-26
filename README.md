# Odoo Solicitud de Códigos — Rutina semanal

Extrae tareas Approved del proyecto "Solicitud de Códigos" en Odoo, detecta candidatos a variantes, genera Excel, y tras aprobación crea productos + mueve tarjetas.

## Uso

```bash
export ODOO_URL=https://guantap.odoo.com
export ODOO_DB=guantap
export ODOO_USER=amilcar.figueroa@guantap.com
export ODOO_KEY=...

pip install -r requirements.txt

# Paso 1: extraer y revisar
python3 main.py extract

# Paso 2: tras aprobar, crear en Odoo
python3 main.py apply
```

## Paso 2.5 — Proponer etiquetas (NUEVO, obligatorio en rutina)

Después de mostrar la tabla expandida (con variantes ya separadas por talla/color/etc) y ANTES de pedir aprobación final, Claude debe:

1. Leer el catálogo vivo de tags many2many en `product.template`:
   - `x_studio_categoria` → `x_tipologia_categoria`
   - `x_studio_intencion_de_compra` → `x_tipologia_intencion`
   - `x_studio_ocasion_de_compra` → `x_tipologia_ocasion`
   - `x_studio_genero` → `x_tipologia_genero`
2. Proponer por producto qué tags aplican (usando nombre/marca/tipo del producto).
3. Reportar duplicados (e.g. mismo nombre con/sin tilde). Sugerir migrar al canónico y archivar el alias.
4. Mostrar al usuario para ajuste antes del `apply`.
5. El `apply` debe escribir también los 4 campos junto con la creación.

Mapeo conocido marca → género default (sobreescribe el usuario si necesita):
- Muñecas Lupita → Femenino
- Tres25 → Femenino
- Origenes → Masculino
- Paisajes → Mixto

## Detección de variantes

Detecta automáticamente:
- Rango de tallas: `(TXS - T2XL)`, `(S - XL)`, `(XS al XXL)`
- Listas: `TXS, TS, TM` o `S/M/L`
- Rangos numéricos: `(T1 - T4)`
- Palabras clave: "surtidos", "varios colores" → marca para decisión manual

## Barcode corto (desde el 26-nov-2026)

El `name` lleva la nomenclatura completa con el precio (`GUA-CAJ-CUB-PEQ-01.50`). El `barcode` es su versión corta: sin `.00` final, sin tildes ni Ñ, y solo letras y números (`GUACAJCUBPEQ0150`). Lo genera `barcode_corto()` en `main.py`, y `price_change_friday.py` usa la misma regla.

- **Por qué:** en etiqueta de 2", los barcodes largos salen con barras demasiado finas y el escáner no pita. Se probó con Xibal (29-sep) y con el stand del Grinch (26-nov).
- **Choques:** `apply` aborta si un barcode corto se repite dentro del plan o si ya lo usa otro producto, incluidos los archivados.
- **Auditoría de precios:** debe leer el precio del `name`, no del `barcode`.

## Precio y costo

- `list_price` va **sin IVA a 6 decimales**: `precio_con_iva / 1.13`. Si se trunca, el cobro se descuadra con la cantidad.
- Costo en consignación: 72% del `list_price`.
- Productos propios de Guantap (marca «Guantap Ventas»): no tienen un res.partner con ese nombre, así que `apply` aborta. Se crean con un script aparte y con el costo real.
