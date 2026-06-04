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

## Detección de variantes

Detecta automáticamente:
- Rango de tallas: `(TXS - T2XL)`, `(S - XL)`, `(XS al XXL)`
- Listas: `TXS, TS, TM` o `S/M/L`
- Rangos numéricos: `(T1 - T4)`
- Palabras clave: "surtidos", "varios colores" → marca para decisión manual
