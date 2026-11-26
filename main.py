#!/usr/bin/env python3
"""
Odoo "Solicitud de Códigos" weekly routine.

Modes:
  python3 main.py extract   -> Extract approved tasks, detect variants, write Excel.
                               Prints report and EXITS for human approval.
  python3 main.py apply     -> Read approved_plan.json, create products in Odoo,
                               move tasks to "Creados"/Done.

Env vars required:
  ODOO_URL, ODOO_DB, ODOO_USER, ODOO_KEY
"""
import os
import re
import sys
import json
import unicodedata
import xmlrpc.client
from datetime import datetime, timezone

import openpyxl

ODOO_URL = os.environ["ODOO_URL"]
ODOO_DB = os.environ["ODOO_DB"]
ODOO_USER = os.environ["ODOO_USER"]
ODOO_KEY = os.environ["ODOO_KEY"]

PROJECT_ID = int(os.environ.get("ODOO_PROJECT_ID", "3"))
STAGE_PORHACER = int(os.environ.get("ODOO_STAGE_PORHACER", "82"))
STAGE_CREADOS = int(os.environ.get("ODOO_STAGE_CREADOS", "83"))

PLAN_PATH = "approved_plan.json"
EXTRA_FIELDS_COPY = ["x_studio_intencion_de_compra", "x_studio_ocasion_de_compra", "x_studio_genero"]

# -------- Barcode corto --------
def barcode_corto(codigo):
    """Barcode que el escáner sí lee en etiqueta de 2": la nomenclatura sin '.00' final,
    sin tildes ni Ñ, y solo letras y números (sin '-', '/', '.', '%', '#' ni espacios).
    Ej.: GUA-CAJ-CUB-PEQ-01.50 -> GUACAJCUBPEQ0150 · DOT-GRI-IMA-REG-07.00 -> DOTGRIIMAREG07.
    Regla probada con Xibal (29-sep-2026) y el stand del Grinch (26-nov-2026): los barcodes
    largos salen con barras demasiado finas y no pitan. El `name` conserva la nomenclatura
    completa con el precio; la auditoría de precios debe leer `name`, no `barcode`."""
    s = re.sub(r"\.00$", "", (codigo or "").strip().upper())
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]", "", s)

# -------- Odoo client --------
def odoo_login():
    uid = xmlrpc.client.ServerProxy(f"{ODOO_URL}/xmlrpc/2/common").authenticate(
        ODOO_DB, ODOO_USER, ODOO_KEY, {})
    models = xmlrpc.client.ServerProxy(f"{ODOO_URL}/xmlrpc/2/object")
    def call(model, method, *args, **kw):
        return models.execute_kw(ODOO_DB, uid, ODOO_KEY, model, method, list(args), kw)
    return call

# -------- HTML extraction --------
def clean(s):
    return re.sub(r"\s+", " ", s).strip() if s else ""

def extract_from_desc(html, labels):
    if not html:
        return ""
    cells = re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>",
                       html.replace("&nbsp;", " "), re.DOTALL | re.IGNORECASE)
    cells_clean = [clean(re.sub(r"<[^>]+>", "", c)) for c in cells]
    for label in labels:
        for i, c in enumerate(cells_clean):
            if label.lower() in c.lower():
                for j in range(i + 1, len(cells_clean)):
                    if cells_clean[j]:
                        return cells_clean[j]
    return ""

def parse_price(s):
    if not s:
        return 0.0
    m = re.search(r"(\d+(?:[.,]\d+)?)", s.replace(",", "."))
    return float(m.group(1)) if m else 0.0

# -------- Variant detection --------
SIZE_ORDER = ["TXS", "TS", "TM", "TL", "TXL", "T2XL", "T3XL", "T4XL"]
SIZE_ALIASES = {  # normalize to TXX
    "XS": "TXS", "S": "TS", "M": "TM", "L": "TL", "XL": "TXL", "XXL": "T2XL",
    "2XL": "T2XL", "3XL": "T3XL", "4XL": "T4XL",
}
def norm_size(tok):
    t = tok.strip().upper().replace(" ", "")
    return SIZE_ALIASES.get(t, t)

def detect_variant_candidate(producto_nombre, codigo):
    """Return dict with type='range'|'list'|'flag' and details, or None."""
    if not producto_nombre:
        return None
    name = producto_nombre

    # 1. Range pattern: (TXS - T2XL) or (S - XL) or (XS al XXL) or (T1 - T4)
    m = re.search(r"\(\s*(T?\w{1,3})\s*(?:-|–|al|a)\s*(T?\w{1,4})\s*\)", name, re.IGNORECASE)
    if m:
        a, b = norm_size(m.group(1)), norm_size(m.group(2))
        if a in SIZE_ORDER and b in SIZE_ORDER:
            i, j = SIZE_ORDER.index(a), SIZE_ORDER.index(b)
            sizes = SIZE_ORDER[min(i, j):max(i, j) + 1]
            return {"type": "range", "kind": "talla", "values": sizes, "matched": m.group(0)}
        # Numeric range
        na, nb = re.match(r"T?(\d+)", m.group(1), re.I), re.match(r"T?(\d+)", m.group(2), re.I)
        if na and nb:
            x, y = int(na.group(1)), int(nb.group(1))
            return {"type": "range", "kind": "numero",
                    "values": [f"T{n}" for n in range(min(x, y), max(x, y) + 1)],
                    "matched": m.group(0)}

    # 2. List pattern: TXS, TS, TM   or   S/M/L
    m = re.search(r"\(?\s*(T?\w{1,4}(?:\s*[,/]\s*T?\w{1,4}){2,})\s*\)?", name)
    if m:
        toks = [norm_size(t) for t in re.split(r"[,/]", m.group(1))]
        if sum(1 for t in toks if t in SIZE_ORDER) >= 3:
            return {"type": "list", "kind": "talla",
                    "values": [t for t in toks if t in SIZE_ORDER],
                    "matched": m.group(0)}

    # 3. Flag words
    if re.search(r"\b(surtid[oa]s?|varios colores|colores varios|asorti[da]s?)\b", name, re.I):
        return {"type": "flag", "kind": "ambiguo", "values": [],
                "matched": "palabra clave 'surtidos/varios'"}

    return None

def expand_variant_code(codigo, ref, variant):
    """Given the base codigo and ref, produce list of (new_codigo, new_ref) for each value."""
    out = []
    # Try to insert the size token into codigo. If codigo already contains a size, replace it.
    for val in variant["values"]:
        # Strip any (range) from ref
        new_ref = re.sub(r"\s*\(.*?\)\s*", " ", ref).strip() + f" {val}"
        # For code: if size token exists, replace; else insert before final -NN.NN
        new_code = codigo
        replaced = False
        for s in SIZE_ORDER:
            if f"-{s}-" in new_code:
                new_code = new_code.replace(f"-{s}-", f"-{val}-")
                replaced = True
                break
        if not replaced:
            # Insert before the trailing -PRICE
            m = re.search(r"-(\d+\.\d+)$", new_code)
            if m:
                new_code = new_code[:m.start()] + f"-{val}" + m.group(0)
            else:
                new_code = f"{new_code}-{val}"
        out.append((new_code, new_ref))
    return out

# -------- EXTRACT MODE --------
def cmd_extract():
    call = odoo_login()
    tasks = call("project.task", "search_read",
        [["project_id", "=", PROJECT_ID],
         ["stage_id", "=", STAGE_PORHACER],
         ["state", "=", "03_approved"]],
        fields=["id", "name", "x_studio_nomenclatura_sugerida",
                "x_studio_nombre_de_producto", "description"])
    print(f"Tareas Approved encontradas: {len(tasks)}")
    if not tasks:
        print("Nada que hacer.")
        return

    base_rows = []
    for t in tasks:
        desc = t.get("description") or ""
        marca = extract_from_desc(desc, ["Proveedor/Marca", "Proveedor / Marca", "Proveedor", "Marca"])
        precio = parse_price(extract_from_desc(desc, ["Precio sugerido", "Precio Sugerido", "Precio"]))
        # 6 decimales: decimal.precision "Product Price" = 6 desde 22-jul-2026.
        # Con 3 decimales la base queda truncada y el IVA descuadra al multiplicar
        # (ej. 28.00/1.13 = 24.779 -> a 19 uds Odoo cobra $531.99 en vez de $532.00).
        list_price = round(precio / 1.13, 6)
        coste = round(list_price * 0.72, 6)
        base_rows.append({
            "task_id": t["id"],
            "codigo": t.get("x_studio_nomenclatura_sugerida") or "",
            "nombre": t.get("x_studio_nombre_de_producto") or "",
            "marca": marca,
            "precio_iva": precio,
            "list_price": list_price,
            "coste": coste,
        })

    # Detect variants
    candidates = []
    final_products = []
    for r in base_rows:
        v = detect_variant_candidate(r["nombre"], r["codigo"])
        if v and v["type"] in ("range", "list"):
            expansions = expand_variant_code(r["codigo"], r["nombre"], v)
            candidates.append({"base": r, "variant": v, "expansions": expansions})
            for code, ref in expansions:
                final_products.append({**r, "codigo": code, "nombre": ref, "variant_of_task": r["task_id"]})
        elif v and v["type"] == "flag":
            candidates.append({"base": r, "variant": v, "expansions": []})
            final_products.append({**r, "variant_of_task": r["task_id"]})
        else:
            final_products.append({**r, "variant_of_task": r["task_id"]})

    # Write Excel
    today = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    out = f"tareas_approved_{today}.xlsx"
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "Tareas Approved"
    ws1.append(["Código", "Nombre Producto", "Marca", "Precio"])
    for r in base_rows:
        ws1.append([r["codigo"], r["nombre"], r["marca"], r["precio_iva"]])

    ws3 = wb.create_sheet("Candidatos a Variantes")
    ws3.append(["Código base", "Nombre base", "Tipo", "Patrón detectado", "Expansión propuesta"])
    for c in candidates:
        exp_txt = "\n".join(f"{nc} | {nr}" for nc, nr in c["expansions"]) if c["expansions"] else "(requiere decisión manual)"
        ws3.append([c["base"]["codigo"], c["base"]["nombre"], c["variant"]["type"],
                    c["variant"]["matched"], exp_txt])

    ws2 = wb.create_sheet("Productos")
    ws2.append(["Nombre", "Tipo", "list_price", "standard_price",
                "default_code", "barcode", "Marca",
                "available_in_pos", "is_storable", "invoice_policy", "purchase_ok", "task_id"])
    for p in final_products:
        p["barcode"] = barcode_corto(p["codigo"])
        ws2.append([p["codigo"], "consu", p["list_price"], p["coste"],
                    p["nombre"], p["barcode"], p["marca"],
                    True, True, "order", True, p["variant_of_task"]])

    for ws in (ws1, ws2, ws3):
        for col in ws.columns:
            mx = max((len(str(c.value or "")) for c in col), default=10)
            ws.column_dimensions[col[0].column_letter].width = min(mx + 2, 60)
    wb.save(out)

    # Persist plan for apply step
    plan = {"generated_at": today, "base_rows": base_rows, "candidates": candidates,
            "final_products": final_products}
    with open(PLAN_PATH, "w") as f:
        json.dump(plan, f, indent=2, default=str)

    # Console report
    print(f"\nExcel: {out}")
    if candidates:
        print("\n========== ⚠️  CANDIDATOS A VARIANTES ==========")
        for c in candidates:
            print(f"\n  Código base: {c['base']['codigo']}")
            print(f"  Nombre:      {c['base']['nombre']}")
            print(f"  Tipo:        {c['variant']['type']}  | Patrón: {c['variant']['matched']}")
            if c["expansions"]:
                for nc, nr in c["expansions"]:
                    print(f"     → {nc}   |   {nr}")
            else:
                print("     ⚠ Requiere decisión manual")
        print("\n=================================================")
    else:
        print("\nSin candidatos a variantes.")

    print(f"\nTotal productos a crear: {len(final_products)}")
    print("\nResumen por marca:")
    by_brand = {}
    for p in final_products:
        by_brand[p["marca"]] = by_brand.get(p["marca"], 0) + 1
    for b, n in sorted(by_brand.items()):
        print(f"  {b}: {n}")

    print("\n--- HUMAN APPROVAL REQUIRED ---")
    print("Revisa el Excel y los candidatos arriba.")
    print("Para proceder y crear productos en Odoo + mover tareas, ejecuta: python3 main.py apply")
    print("Para cancelar, simplemente no ejecutes apply (el plan queda en approved_plan.json).")

# -------- APPLY MODE --------
def cmd_apply():
    if not os.path.exists(PLAN_PATH):
        print(f"ERROR: {PLAN_PATH} no existe. Ejecuta primero: python3 main.py extract")
        sys.exit(1)
    with open(PLAN_PATH) as f:
        plan = json.load(f)

    final_products = plan["final_products"]
    base_rows = plan["base_rows"]
    print(f"Productos a crear: {len(final_products)}")
    print(f"Tareas a mover:    {len(base_rows)}")

    call = odoo_login()

    # Validate brands
    brands = sorted({p["marca"] for p in final_products if p["marca"]})
    missing = []
    brand_map = {}
    for b in brands:
        cat = call("product.category", "search_read", [["name", "=", b]], fields=["id"], limit=1)
        pos = call("pos.category", "search_read", [["name", "=", b]], fields=["id"], limit=1)
        par = call("res.partner", "search_read", [["name", "=", b]], fields=["id"], limit=1)
        if not cat: missing.append((b, "product.category"))
        if not pos: missing.append((b, "pos.category"))
        if not par: missing.append((b, "res.partner"))
        if cat and pos and par:
            brand_map[b] = {"categ_id": cat[0]["id"], "pos_categ_id": pos[0]["id"], "partner_id": par[0]["id"]}
    if missing:
        print("\n❌ ABORT — faltan registros en Odoo:")
        for b, m in missing:
            print(f"   - Marca '{b}' no existe en {m}")
        sys.exit(2)

    # Barcode corto: repetidos dentro del plan o ya usados en Odoo (incluye archivados) -> abortar
    for p in final_products:
        p["barcode"] = p.get("barcode") or barcode_corto(p["codigo"])
    bcs = [p["barcode"] for p in final_products]
    repetidos = sorted({b for b in bcs if bcs.count(b) > 1})
    usados = call("product.product", "search_read",
                  [["barcode", "in", bcs], ["active", "in", [True, False]]], fields=["name", "barcode"])
    if repetidos or usados:
        print("\n❌ ABORT — barcodes en conflicto:")
        for b in repetidos:
            print(f"   - '{b}' se repite dentro del plan")
        for u in usados:
            print(f"   - '{u['barcode']}' ya lo usa {u['name']}")
        sys.exit(3)

    created = 0
    for p in final_products:
        bm = brand_map[p["marca"]]
        vals = {
            "name": p["codigo"],
            "type": "consu",
            "is_storable": True,
            "list_price": p["list_price"],
            "standard_price": p["coste"],
            "default_code": p["nombre"],
            "barcode": p["barcode"],
            "categ_id": bm["categ_id"],
            "available_in_pos": True,
            "pos_categ_ids": [(6, 0, [bm["pos_categ_id"]])],
            "purchase_ok": True,
            "invoice_policy": "order",
            "seller_ids": [(0, 0, {"partner_id": bm["partner_id"], "price": p["coste"]})],
        }
        pid = call("product.template", "create", vals)
        created += 1
        print(f"  ✓ {pid}: {p['codigo']}")

    # Move all original tasks
    task_ids = [r["task_id"] for r in base_rows]
    call("project.task", "write", task_ids, {"stage_id": STAGE_CREADOS, "state": "1_done"})
    print(f"\n✅ {created} productos creados")
    print(f"✅ {len(task_ids)} tareas movidas a Creados (Done)")

# -------- main --------
if __name__ == "__main__":
    mode = sys.argv[1] if len(sys.argv) > 1 else "extract"
    if mode == "extract":
        cmd_extract()
    elif mode == "apply":
        cmd_apply()
    else:
        print(f"Modo desconocido: {mode}. Usa 'extract' o 'apply'.")
        sys.exit(1)
