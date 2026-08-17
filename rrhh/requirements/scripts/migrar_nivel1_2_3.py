#!/usr/bin/env python3
"""Migración Nivel 1-3: Departamentos, Ciudades, Areas, Cargos y geografía fina"""

import subprocess, csv, io, mysql.connector

DB_CONFIG = {
    'host': '127.0.0.1', 'port': 3306, 'user': 'root',
    'password': '@Ap200905', 'database': 'intranetdb'
}
VBA = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Catalogos.accdb"

def run_mdb(table: str) -> list[dict]:
    r = subprocess.run(['mdb-export', VBA, table], capture_output=True, text=True)
    if r.returncode != 0:
        print(f"  ERROR {table}: {r.stderr[:100]}")
        return []
    return list(csv.DictReader(io.StringIO(r.stdout)))

def get_id(cursor, table: str, pk_col: str, where_col: str, where_val: str) -> int | None:
    cursor.execute(f"SELECT {pk_col} FROM {table} WHERE {where_col} = %s LIMIT 1", (where_val,))
    r = cursor.fetchone()
    return r[0] if r else None

def get_catalogo(cursor, tipo: str, desc: str) -> int | None:
    cursor.execute(
        "SELECT id_catalogo FROM CAT_Catalogs WHERE tipo_catalogo = %s AND description = %s LIMIT 1",
        (tipo, desc)
    )
    r = cursor.fetchone()
    return r[0] if r else None

def insert_many(cursor, table: str, rows: list[dict], col_map: dict):
    if not rows: return
    cols = ','.join(col_map.keys())
    ph = ','.join(['%s'] * len(col_map))
    data = []
    for row in rows:
        vals = []
        for vc in col_map.values():
            v = row.get(vc, '')
            if isinstance(v, str):
                v = v.strip()
                if v in ('', '.'): v = None
            vals.append(v)
        data.append(tuple(vals))
    cursor.executemany(f"INSERT INTO {table} ({cols}) VALUES ({ph})", data)
    print(f"  {len(data)} filas -> {table}")

def main():
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    # Dynamic FK defaults
    cursor.execute('SELECT MIN(id_risk_classification) FROM CAT_RiskClassifications')
    dflt_risk = cursor.fetchone()[0] or 1
    cursor.execute('SELECT MIN(id_risk_level) FROM CAT_RiskLevels')
    dflt_risk_level = cursor.fetchone()[0]


    # ============================================
    # NIVEL 1: CAT_Departments
    # ============================================
    print("\n===== NIVEL 1 =====")
    print("1. CAT_Departments")
    rows = run_mdb('Departamentos')
    mapped = []
    for row in rows:
        pid = get_id(cursor, 'CAT_Countries', 'id_country', 'country_code', row.get('Codigo_Pais', '').strip())
        if not pid:
            continue
        mapped.append({
            'id_country': pid,
            'department_code': row.get('Codigo_Departamento', ''),
            'department_name': row.get('Nombre_Departamento', ''),
            'active': 1
        })
    cm = {'id_country': 'id_country', 'department_code': 'department_code', 'department_name': 'department_name', 'active': 'active'}
    insert_many(cursor, 'CAT_Departments', mapped, cm)

    # ============================================
    # NIVEL 2: CAT_Cities, CAT_Areas, CAT_Positions
    # ============================================
    print("\n===== NIVEL 2 =====")

    # CAT_Cities
    print("\n2. CAT_Cities")
    rows = run_mdb('Ciudades')
    mapped = []
    for row in rows:
        did = get_id(cursor, 'CAT_Departments', 'id_department', 'department_code', row.get('Codigo_Departamento', '').strip())
        if not did:
            continue
        mapped.append({
            'id_department': did,
            'city_code': row.get('Codigo_Ciudad', ''),
            'city_name': row.get('Nombre_Ciudad', ''),
            'postal_zone': row.get('cmpCodigo_Ciudad', ''),
            'active': 1
        })
    cm = {'id_department': 'id_department', 'city_code': 'city_code',
          'city_name': 'city_name', 'postal_zone': 'postal_zone', 'active': 'active'}
    insert_many(cursor, 'CAT_Cities', mapped, cm)

    # CAT_Areas
    print("\n3. CAT_Areas")
    rows = run_mdb('TBcat_AreaTrabajo')
    mapped = []
    for row in rows:
        mapped.append({
            'area_code': row.get('Codigo_Area', ''),
            'area_name': row.get('Area_Trabajo', ''),
            'active': 1 if row.get('Activo', '1') == '1' else 0
        })
    cm = {'area_code': 'area_code', 'area_name': 'area_name', 'active': 'active'}
    insert_many(cursor, 'CAT_Areas', mapped, cm)

    # CAT_CostCenters
    print("\n4. CAT_CostCenters")
    rows = run_mdb('TBcat_CentroCostos')
    mapped = []
    for row in rows:
        mapped.append({
            'cost_center_code': row.get('Centro_Costos', '')[:20],
            'cost_center_name': row.get('Nombre_cCostos', ''),
            'active': 1 if row.get('Activo', '1') == '1' else 0
        })
    cm = {'cost_center_code': 'cost_center_code', 'cost_center_name': 'cost_center_name', 'active': 'active'}
    insert_many(cursor, 'CAT_CostCenters', mapped, cm)

    # CAT_Positions
    print("\n5. CAT_Positions")
    rows = run_mdb('TBcat_Cargos')
    mapped = []
    seen_codigos = set()
    for row in rows:
        nombre_cargo = row.get('Cargo', '')
        codigo = nombre_cargo[:30] if nombre_cargo else f"CARGO_{row.get('Id','0')}"
        # ensure unique within 30 char limit
        dedup = codigo
        i = 2
        while dedup in seen_codigos:
            suffix = f"_{i}"
            max_base = 30 - len(suffix)
            dedup = f"{codigo[:max_base]}{suffix}"
            i += 1
        seen_codigos.add(dedup)
        mapped.append({
            'id_risk_classification': dflt_risk,
            'position_code': dedup,
            'position_name': nombre_cargo,
            'id_area': None,
            'id_risk_level': None,
            'active': 1
        })
    cm = {'id_risk_classification': 'id_risk_classification', 'position_code': 'position_code', 'position_name': 'position_name',
          'id_area': 'id_area', 'id_risk_level': 'id_risk_level', 'active': 'active'}
    insert_many(cursor, 'CAT_Positions', mapped, cm)
    # Default estructura_ficha = 1 for all cargos
    # ============================================
    # NIVEL 3: CAT_Neighborhoods, CAT_RuralDistricts, CAT_Territories
    # ============================================
    print("\n===== NIVEL 3 =====")

    def geo_insert(vba_table: str, mysql_table: str, extra_cols: list, cursor, conn):
        """Inserta datos geograficos desde VBA"""
        rows = run_mdb(vba_table)
        mapped = []
        for row in rows:
            cid = get_id(cursor, 'CAT_Cities', 'id_city', 'city_code', row.get('Codigo_Ciudad', '').strip())
            if not cid:
                continue
            e = {k: row.get(v, '') for k, v in extra_cols}
            base = {'id_city': cid, 'code': row.get('Codigo_Ciudad', ''),
                    'name': row.get('Barrio' if vba_table == 'Barrios' else vba_table[:-1].upper(), ''),
                    'active': 1}
            base.update(e)
            mapped.append(base)
        cm = {'id_city': 'id_city', 'code': 'code', 'name': 'name',
              **{k: k for k, _ in extra_cols}, 'active': 'active'}
        # filter extra_cols present in mapped
        actual_keys = [k for k in cm.keys() if k in mapped[0]] if mapped else cm
        insert_many(cursor, mysql_table, mapped, {k: cm[k] for k in actual_keys})

    print("\n6. CAT_Neighborhoods")
    rows_b = run_mdb('Barrios')
    mapped_b = []
    for row in rows_b:
        cid = get_id(cursor, 'CAT_Cities', 'id_city', 'city_code', row.get('Codigo_Ciudad', '').strip())
        if not cid: continue
        nombre = row.get('Barrio', row.get('Nombre_Ciudad', '')).strip()
        if not nombre or nombre == '.':
            continue
        mapped_b.append({
            'id_city': cid, 'code': row.get('Codigo_Ciudad', ''),
            'name': nombre,
            'active': 1
        })
    cm_b = {'id_city': 'id_city', 'neighborhood_code': 'code', 'neighborhood_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_Neighborhoods', mapped_b, cm_b)

    print("\n7. CAT_RuralDistricts")
    rows_v = run_mdb('Veredas')
    mapped_v = []
    for row in rows_v:
        cid = get_id(cursor, 'CAT_Cities', 'id_city', 'city_code', row.get('Codigo_Ciudad', '').strip())
        if not cid: continue
        nombre = row.get('Vereda', row.get('Nombre_Ciudad', '')).strip()
        if not nombre or nombre == '.':
            continue
        mapped_v.append({
            'id_city': cid, 'code': row.get('Codigo_Ciudad', ''),
            'name': nombre,
            'postal_zone': row.get('Zona_Postal', ''),
            'postal_code': row.get('Codigo_Postal', ''),
            'active': 1
        })
    cm_v = {'id_city': 'id_city', 'rural_district_code': 'code', 'rural_district_name': 'name',
            'postal_zone': 'postal_zone', 'postal_code': 'postal_code', 'active': 'active'}
    insert_many(cursor, 'CAT_RuralDistricts', mapped_v, cm_v)

    print("\n8. CAT_Territories")
    rows_t = run_mdb('Territorios')
    mapped_t = []
    for row in rows_t:
        cid = get_id(cursor, 'CAT_Cities', 'id_city', 'city_code', row.get('Codigo_Ciudad', '').strip())
        if not cid: continue
        nombre = row.get('Ubicacion', row.get('Nombre_Ciudad', '')).strip()
        if not nombre or nombre == '.':
            continue
        mapped_t.append({
            'id_city': cid, 'code': row.get('Codigo_Ciudad', ''),
            'name': nombre,
            'postal_zone': row.get('Zona_Postal', ''),
            'postal_code': row.get('Codigo_Postal', ''),
            'active': 1
        })
    cm_t = {'id_city': 'id_city', 'territory_code': 'code', 'territory_name': 'name',
            'postal_zone': 'postal_zone', 'postal_code': 'postal_code', 'active': 'active'}
    insert_many(cursor, 'CAT_Territories', mapped_t, cm_t)

    conn.commit()
    cursor.close(); conn.close()
    print("\n✅ Migracion niveles 1-3 completada.")

if __name__ == '__main__':
    main()
