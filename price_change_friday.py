#!/usr/bin/env python3
"""
Cambio de precios coordinado con re-etiquetado en tiendas.
Correr el viernes en la mañana después de confirmar que tiendas están listas.

Estrategia: RENOMBRAR código + ajustar list_price en el MISMO SKU (no crear nuevos).
- Mantiene mismo product.template id → ETL/liquidación intactos
- Cero traslados de inventario
- POS staff ve el nuevo código+precio inmediatamente

Uso:
    cd "/Users/amilcarfigueroa/Odoo Manager/odoo-solicitud-codigos"
    set -a && source .env && set +a
    /usr/bin/python3 price_change_friday.py
"""
import xmlrpc.client, os, sys, re, unicodedata

def barcode_corto(codigo):
    """Misma regla que main.barcode_corto (copiada para no depender de openpyxl):
    sin '.00' final, sin tildes ni Ñ, solo letras y números. El escáner no lee los largos."""
    s = re.sub(r"\.00$", "", (codigo or "").strip().upper())
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s)

url=os.environ['ODOO_URL']; db=os.environ['ODOO_DB']
user=os.environ['ODOO_USER']; key=os.environ['ODOO_KEY']
uid=xmlrpc.client.ServerProxy(f'{url}/xmlrpc/2/common').authenticate(db,user,key,{})
M=xmlrpc.client.ServerProxy(f'{url}/xmlrpc/2/object')
def x(m,meth,args,kw=None): return M.execute_kw(db,uid,key,m,meth,args,kw or {})

# (id, old_code, new_code, new_precio_iva)
CHANGES = [
    (20433, 'CAL-MAQ-08.00',          'CAL-MAQ-06.00',          6.00),
    (20420, 'CAL-COM-PAR-DIS-06.00',  'CAL-COM-PAR-DIS-07.00',  7.00),
    (20422, 'CAL-COM-PAR-ROJ-06.00',  'CAL-COM-PAR-ROJ-07.00',  7.00),
    (20423, 'CAL-COM-PAR-SOL-06.00',  'CAL-COM-PAR-SOL-07.00',  7.00),
    (20424, 'CAL-COM-PAR-YIN-06.00',  'CAL-COM-PAR-YIN-07.00',  7.00),
    (20421, 'CAL-COM-PAR-PRO-06.00',  'CAL-COM-PAR-PRO-07.00',  7.00),
    (20419, 'CAL-COM-PAR-AVE-06.00',  'CAL-COM-PAR-AVE-07.00',  7.00),
    (20447, 'CAL-TOB-03.99',          'CAL-TOB-03.00',          3.00),
]

confirm = input("¿Tiendas listas para re-etiquetar? (escribe 'SI' para proceder): ").strip()
if confirm != 'SI':
    print("Cancelado. Corre otra vez cuando estén listas.")
    sys.exit(0)

for pid, old, new, precio in CHANGES:
    # Verify current state
    cur = x('product.template','read',[[pid]],{'fields':['name','list_price']})[0]
    if cur['name'] != old:
        print(f"⚠️  {pid} tiene nombre {cur['name']!r}, esperaba {old!r} — SALTO")
        continue
    # 6 decimales: ver nota en main.py — con 3 la base trunca y el IVA descuadra por cantidad
    list_price = round(precio/1.13, 6)
    # coste: mantenemos margen 28% respecto al nuevo precio
    coste = round(list_price*0.72, 6)
    x('product.template','write',[[pid],{
        'name': new,
        'barcode': barcode_corto(new),
        'list_price': list_price,
        'standard_price': coste,
    }])
    # Also update the seller price so purchase reflects the new cost
    sellers = x('product.supplierinfo','search_read',
                [[('product_tmpl_id','=',pid)]],{'fields':['id']})
    for s in sellers:
        x('product.supplierinfo','write',[[s['id']],{'price':coste}])
    print(f"  ✓ {pid}: {old} → {new}  |  list={list_price}  coste={coste}")

print(f"\n✅ {len(CHANGES)} productos actualizados. Recordar a tiendas re-etiquetar físicamente.")
