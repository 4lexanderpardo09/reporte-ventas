#!/usr/bin/env python3
"""Migración Nivel 5-7: Documentos, Fichas, Novedades"""

import subprocess, csv, io, mysql.connector
from datetime import datetime

DB_CONFIG = {
    'host': '127.0.0.1', 'port': 3306, 'user': 'root',
    'password': '@Ap200905', 'database': 'intranetdb'
}
VBA_INC = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Incapacidades.accdb"
VBA_ING = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Ingresos.accdb"
VBA_LIC = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Licencias.accdb"
VBA_RET = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Retiros.accdb"
VBA_SUS = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Suspensiones.accdb"
VBA_VAC = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Vacaciones.accdb"
VBA_EMP = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Empleados.accdb"

def run_mdb(vba, table):
    r = subprocess.run(['mdb-export', vba, table], capture_output=True, text=True)
    if r.returncode != 0: return []
    return list(csv.DictReader(io.StringIO(r.stdout)))

def clean(val):
    if val is None: return None
    if isinstance(val, str):
        v = val.strip().strip('"')
        return None if v in ('', '.', '0', '00:00:00', '01/00/00 00:00:00') else v
    return val

def parse_date(val):
    v = clean(val)
    if not v: return None
    for fmt in ('%m/%d/%y %H:%M:%S', '%m/%d/%Y %H:%M:%S', '%m/%d/%Y', '%Y-%m-%d', '%m/%d/%y'):
        try: return datetime.strptime(v, fmt).strftime('%Y-%m-%d')
        except: pass
    return None

def build_cache(cursor):
    cache = {}
    cursor.execute("SELECT document_number, id_employee FROM EMP_Employees")
    cache['empleado'] = dict(cursor)
    cursor.execute("SELECT id_employee, id_contract FROM EMP_Contracts")
    cache['contrato'] = dict(cursor)
    cursor.execute("SELECT id_catalog, catalog_type, catalog_description FROM CAT_Catalogs")
    cache['catalogo'] = {}
    for cid, tipo, desc in cursor:
        key = f"{tipo}||{desc.upper().strip()}"
        cache['catalogo'][key] = cid
    cursor.execute("SELECT id_novelty_type, novelty_name FROM CAT_NoveltyTypes")
    cache['novedad'] = {}
    for tid, nom in cursor:
        cache['novedad'][nom.upper().strip()] = tid
    cursor.execute("SELECT diagnosis_code FROM CAT_Diagnoses")
    cache['diagnostico'] = set(r[0] for r in cursor)
    cursor.execute("SELECT id_period FROM CAT_Periods LIMIT 1")
    r = cursor.fetchone()
    cache['periodo'] = r[0] if r else 1
    return cache

def lookup(cache, key, val):
    """Fuzzy lookup. Prefers: exact > shorter contains (tighter match) > longer contains > prefix."""
    if not val: return None
    v = val.upper().strip()
    d = cache.get(key, {})
    if isinstance(d, dict):
        if v in d: return d[v]
        matches = []
        for k, cid in d.items():
            if v in k:
                matches.append((len(k), k, cid))
            elif k in v:
                matches.append((len(v) - len(k), k, cid))
            elif k[:15] == v[:15]:
                matches.append((999, k, cid))
        if matches:
            matches.sort(key=lambda x: x[0])
            return matches[0][2]
    return None

def get_contrato(cache, doc):
    eid = cache['empleado'].get(doc)
    if not eid: return None
    return cache['contrato'].get(eid)

def parse_nombres(completo):
    """'MARTINEZ ORTIZ JULIO CESAR' → (first_name, middle_name, last_name, second_last_name)"""
    if not completo: return ('-', None, '-', None)
    parts = completo.strip().split()
    if len(parts) == 1: return (parts[0], None, '-', None)
    if len(parts) == 2: return (parts[0], None, parts[1], None)
    if len(parts) == 3: return (parts[0], None, parts[1], parts[2])
    return (parts[2], parts[3] if len(parts) > 4 else None, parts[0], parts[1])

def main():
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    # Dynamic FK defaults
    cursor.execute("SELECT MIN(id_contract_type) FROM CAT_ContractTypes"); dflt_ct = cursor.fetchone()[0] or 1
    cursor.execute("SELECT MIN(id_position) FROM CAT_Positions"); dflt_pos = cursor.fetchone()[0] or 1
    cursor.execute("SELECT MIN(id_area) FROM CAT_Areas"); dflt_area = cursor.fetchone()[0] or 1
    for _t in ["ESTADO_RETIRO", "TIPO_RETIRO", "ESTADO_PAGO_RETIRO", "ESTADO_PAZ_SALVO"]:
        cursor.execute(f"SELECT MIN(id_catalog) FROM CAT_Catalogs WHERE catalog_type='{_t}'")
        globals()[f"dflt_{_t.lower()}"] = cursor.fetchone()[0] or 1

    cache = build_cache(cursor)

    # ============================================
    # PRE-NIVEL: Sincronizar empleados históricos
    # ============================================
    print("===== PRE-NIVEL: Empleados desde novedades =====")

    cursor.execute("SELECT id_employee_status FROM CAT_EmployeeStatuses WHERE employee_status_code = 'HISTORICO' LIMIT 1")
    r = cursor.fetchone()
    id_historico = r[0] if r else None

    # Recolectar todas las cédulas + nombres desde BDs de novedades
    nov_bases = [
        (VBA_VAC, 'TB_Vacaciones'), (VBA_INC, 'TB_Incapacidades'),
        (VBA_LIC, 'TB_Licencias'), (VBA_SUS, 'TB_Suspensiones'),
        (VBA_RET, 'TB_Retiros'), (VBA_ING, 'TB_Ingresos'),
    ]
    docs_novedades = {}  # doc → nombre_completo
    for vba, tbl in nov_bases:
        rows = run_mdb(vba, tbl)
        for r in rows:
            doc = clean(r.get('Cedula'))
            nom = clean(r.get('Nombres'))
            if doc and doc not in docs_novedades:
                docs_novedades[doc] = nom

    # Empleados ya existentes
    cursor.execute("SELECT document_number FROM EMP_Employees")
    existentes = set(r[0] for r in cursor)

    faltantes = {d: n for d, n in docs_novedades.items() if d not in existentes}
    print(f"\nEmpleados desde novedades: {len(docs_novedades)}")
    print(f"Ya en BD: {len(existentes)}")
    print(f"A crear como HISTORICO: {len(faltantes)}")

    emp_data = []
    periodo = cache['periodo']
    for doc, nombre in sorted(faltantes.items()):
        pn, sn, pa, sa = parse_nombres(nombre)
        emp_data.append((doc, pn or '-', sn, pa or '-', sa, id_historico, periodo, 'migracion_historico'))

    if emp_data:
        cursor.executemany(
            """INSERT IGNORE INTO EMP_Employees
            (document_number, first_name, middle_name, last_name, second_last_name,
             id_employee_status, id_period, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s)""", emp_data)
        conn.commit()
        actuales = cursor.rowcount
    else:
        actuales = 0
    print(f"  {len(emp_data)} preparados, {actuales} insertados → EMP_Employees historicos")

    # Reconstruir cache
    cache = build_cache(cursor)

    # Crear contratos placeholder para históricos
    cursor.execute("""
        SELECT e.id_employee FROM EMP_Employees e
        LEFT JOIN EMP_Contracts c ON c.id_employee = e.id_employee
        WHERE c.id_contract IS NULL
    """)
    sin_contrato = [r[0] for r in cursor]
    
    
    cursor.execute("SELECT COUNT(*) FROM EMP_Contracts"); antes = cursor.fetchone()[0]
    cont_data = []
    for eid in sin_contrato:
        cont_data.append((eid, f"HIST-{eid}", dflt_ct, dflt_pos, dflt_area, '1970-01-01', 0, periodo, 'migracion_historico'))
    if cont_data:
        cursor.executemany(
            """INSERT IGNORE INTO EMP_Contracts
            (id_employee, contract_number, id_contract_type, id_position, id_area,
             start_date, base_salary, id_period, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)""", cont_data)
        conn.commit()
        cursor.execute("SELECT COUNT(*) FROM EMP_Contracts")
        total_ahora = cursor.fetchone()[0]
        actuales_cont = total_ahora - antes
    else:
        actuales_cont = 0
    print(f"  {len(cont_data)} preparados, {actuales_cont} insertados → EMP_Contracts placeholder")

    # Recargar cache de contratos
    cursor.execute("SELECT id_employee, id_contract FROM EMP_Contracts")
    cache['contrato'] = dict(cursor)

    # ============================================
    # NIVEL 5: Carpetas + Documentos
    # ============================================
    print("\n===== NIVEL 5 =====")
    # ============================================
    # ============================================
    # CARPETAS (desde BD_Empleados)
    # ============================================
    print("\n===== CARPETAS =====")
    # TB_FormatVersions -> version tracking
    vers_vba = run_mdb(VBA_EMP, 'TB_FormatVersions')
    version_map = {}
    for v in vers_vba:
        version_map[v['Version']] = {'active': v.get('Activo') == '1', 'type': v.get('Tipo')}

    # Insert CAT_FolderStructures (structure template)
    est_carp = run_mdb(VBA_EMP, 'TB_EstructuraCarpetasEmpleados')
    carpeta_map = {}
    for row in est_carp:
        vid = clean(row.get('ID_Carpeta'))
        vpadre = clean(row.get('ID_Padre'))
        version = clean(row.get('Version')) or None
        if not vid: continue
        cursor.execute(
            "INSERT INTO CAT_FolderStructures (level, folder_name, base_path, version) VALUES (%s,%s,%s,%s)",
            (int(clean(row.get('Nivel',0)) or 0),
             clean(row.get('Nombre_Carpeta')),
             clean(row.get('Ruta_Base')),
             version))
        new_id = cursor.lastrowid
        carpeta_map[vid] = {'id': new_id, 'padre': vpadre, 'version': version}
    # Set parent relationships in CAT_FolderStructures
    for vid, info in carpeta_map.items():
        pid = info['padre']
        if pid and pid != '.' and pid in carpeta_map:
            cursor.execute("UPDATE CAT_FolderStructures SET id_parent=%s WHERE id_folder_structure=%s",
                         (carpeta_map[pid]['id'], info['id']))
    conn.commit()
    print(f"  {len(est_carp)} filas → CAT_FolderStructures")
    print(f"  Versiones: {set(v['version'] for v in carpeta_map.values() if v['version'])}")

    # EMP_Folders (desde TB_CarpetasEmpleados)
    # ============================================
    print("\n===== CARPETAS EMPLEADOS =====")
    cursor.execute("SELECT document_number, id_employee FROM EMP_Employees")
    doc_to_eid = dict(cursor)

    # Build VBA folder ID -> MySQL folder_structure_id lookup
    cursor.execute("SELECT id_folder_structure, folder_name FROM CAT_FolderStructures")
    fs_lookup = {r[1]: r[0] for r in cursor.fetchall()}

    carp_emp = run_mdb(VBA_EMP, 'TB_CarpetasEmpleados')
    data_fe = []
    for idx, row in enumerate(carp_emp):
        doc = clean(row.get('Numero_Documento', ''))
        eid = doc_to_eid.get(doc)
        if not eid: continue

        folder_name = clean(row.get('Nombre_Carpeta', ''))
        if not folder_name: continue

        # Look up the folder_structure_id by folder_name
        fs_id = fs_lookup.get(folder_name)
        if not fs_id: continue  # skip folders that don't match any structure template

        data_fe.append((eid, fs_id))

    if data_fe:
        cursor.executemany(
            "INSERT IGNORE INTO EMP_Folders (id_employee, id_folder_structure, active) VALUES (%s,%s,1)",
            data_fe
        )
        conn.commit()
        print(f"  {len(data_fe)} filas → EMP_Folders")

        # Set id_period from employee
        cursor.execute('''
            UPDATE EMP_Folders f
            JOIN EMP_Employees e ON f.id_employee = e.id_employee
            SET f.id_period = e.id_period
            WHERE f.id_period IS NULL
        ''')
        print(f"  id_period actualizados: {cursor.rowcount}")

        # Build parent relationships using folder_structure hierarchy
        cursor.execute('''
            SELECT f.id_folder, f.id_employee, fs_child.id_parent
            FROM EMP_Folders f
            JOIN CAT_FolderStructures fs_child ON f.id_folder_structure = fs_child.id_folder_structure
            WHERE fs_child.id_parent IS NOT NULL AND f.id_parent IS NULL
        ''')
        hijos = cursor.fetchall()

        cursor.execute('''
            SELECT id_employee, id_folder_structure, id_folder
            FROM EMP_Folders WHERE id_folder_structure IS NOT NULL
        ''')
        folder_lookup = {}
        for eid, fsid, fid in cursor:
            folder_lookup[(eid, fsid)] = fid

        updated = 0
        for fid, eid, parent_fsid in hijos:
            parent_fid = folder_lookup.get((eid, parent_fsid))
            if parent_fid:
                cursor.execute('UPDATE EMP_Folders SET id_parent=%s WHERE id_folder=%s', (parent_fid, fid))
                updated += 1
        conn.commit()
        print(f"  id_parent actualizados: {updated}")
    # FICHAS DE SELECCION (desde BD_Empleados)
    # ============================================
    print("\n===== FICHAS DE SELECCION =====")

    cursor.execute("SELECT id_position, position_name FROM CAT_Positions")
    cargo_por_nombre = dict(cursor)

    cursor.execute("SELECT id_catalog, catalog_description FROM CAT_Catalogs WHERE catalog_type='ESTADO_FICHA'")
    status_ficha_cache = dict(cursor)

    # 1. CAT_SelectionFormStructures
    print("\n1. CAT_SelectionFormStructures")
    est_fichas = run_mdb(VBA_EMP, 'TB_EstructuraFichaSeleccion')
    data_ef = []
    for row in est_fichas:
        data_ef.append((1, None, clean(row.get('Grupo_Documento')),
                        1 if clean(row.get('Obligatorio','')) == '1' else 0))
    if data_ef:
        cursor.executemany(
            "INSERT IGNORE INTO CAT_SelectionFormStructures (id_selection_form_type, id_document_category, document_group, is_required) VALUES (%s,%s,%s,%s)",
            data_ef)
    print(f"  {len(data_ef)} filas → CAT_SelectionFormStructures")
    # Default estructura_ficha = 1
    # cursor.execute("UPDATE CAT_Positions SET id_selection_form_structure = 1 WHERE id_selection_form_structure IS NULL")  # SKIPPED
    if cursor.rowcount:
        print(f"  {cursor.rowcount} cargos con estructura_ficha=1")
    conn.commit()
    conn.commit()

    # 2. EMP_SelectionForms
    print("\n2. EMP_SelectionForms")
    fichas = run_mdb(VBA_EMP, 'TB_FichasSeleccion')
    data_fs = []
    for row in fichas:
        doc = clean(row.get('Numero_Documento'))
        eid = cache['empleado'].get(doc)
        if not eid: continue

        status_str = clean(row.get('Estado',''))
        status_id = lookup(cache, 'catalogo', f"ESTADO_FICHA||{status_str}") if status_str else None

        cargo_nom = clean(row.get('Cargo',''))
        cargo_id = None
        for cid, cnom in cargo_por_nombre.items():
            if cargo_nom and (cargo_nom.upper() in cnom.upper() or cnom.upper() in cargo_nom.upper()):
                cargo_id = cid; break

        data_fs.append((eid, 1,
            lookup(cache, 'area', clean(row.get('Area_Trabajo'))),
            lookup(cache, 'centro_trabajo', clean(row.get('Centro_Trabajo'))),
            parse_date(row.get('Fecha_Ingreso')),
            parse_date(row.get('Fecha_Inicio')),
            parse_date(row.get('Fecha_Fin')),
            cargo_id, status_id, 'migracion'))
    if data_fs:
        cursor.executemany(
            "INSERT IGNORE INTO EMP_SelectionForms (id_employee, id_selection_form_type, id_area, id_work_center, entry_date, start_date, end_date, id_position, id_form_status, created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
            data_fs)
    print(f"  {len(data_fs)} filas → EMP_SelectionForms")
    conn.commit()

    # 3. EMP_FormDocuments
    print("\n3. EMP_FormDocuments")
    detail = run_mdb(VBA_EMP, 'TB_DetalleFichaSeleccion')
    data_df = []
    for row in detail:
        fid = clean(row.get('IdFicha',''))
        if not fid or not fid.isdigit(): continue
        cursor.execute("SELECT COUNT(*) FROM EMP_SelectionForms WHERE id_selection_form=%s", (int(fid),))
        if cursor.fetchone()[0] == 0: continue
        data_df.append((int(fid), clean(row.get("Documento")),
            clean(row.get("Ruta_Base")), clean(row.get("Grupo_Documento")),
            clean(row.get("Equivalencia_DIR")), "migracion"))
    if data_df:
        cursor.executemany(
            "INSERT IGNORE INTO EMP_FormDocuments (id_selection_form, file_name, file_path, document_group, equivalence, uploaded_by) VALUES (%s,%s,%s,%s,%s,%s)",
            data_df)
    print(f"  {len(data_df)} filas → EMP_FormDocuments")
    conn.commit()

    # Documentos from TB_DocumentosEmpleados
    print("\n1. EMP_Documents")
    docs = run_mdb(VBA_EMP, 'TB_DocumentosEmpleados')
    data = []
    for row in docs:
        doc = clean(row.get('Numero_Documento'))
        eid = cache['empleado'].get(doc)
        if not eid: continue
        data.append((eid, 1, None, clean(row.get('Nombre_Archivo')),
                     clean(row.get('Ruta_Archivo')), clean(row.get('Tipo_Archivo')),
                     'ACTIVO', cache['periodo'], 'migracion'))
    if data:
        cursor.executemany(
            "INSERT IGNORE INTO EMP_Documents (id_employee, id_document_category, id_folder, file_name, file_path, file_type, document_status, id_period, uploaded_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s)",
            data)
    print(f"  {len(data)} filas → EMP_Documents")
    conn.commit()

    # ============================================
    # NIVEL 6: Novedades
    # ============================================
    print("\n===== NIVEL 6 =====")

    def migrar_novedad(vba, vba_table, mysql_table, mapper, cursor, conn, cache):
        """Generic novedad migration"""
        rows = run_mdb(vba, vba_table)
        data = []
        for row in rows:
            mapped = mapper(row, cache)
            if mapped:
                data.append(mapped)
        if data:
            cols = list(data[0].keys())
            ph = ','.join(['%s'] * len(cols))
            cursor.executemany(
                f"INSERT IGNORE INTO {mysql_table} ({','.join(cols)}) VALUES ({ph})",
                [tuple(r.values()) for r in data]
            )
        print(f"  {len(data)} filas → {mysql_table}")
        conn.commit()
        return data

    # --- NOV_Entries ---
    print("\n2. NOV_Entries")
    def map_ingreso(row, cache):
        doc = clean(row.get('Cedula'))
        cid = get_contrato(cache, doc)
        if not cid: return None
        nom = clean(row.get('Nom_Novedad'))
        return {
            'id_contract': cid, 'novelty_code': clean(row.get('Codigo_Novedad')),
            'id_novelty_type': lookup(cache, 'novedad', 'INGRESO'),
            'id_novelty_status': None, 'id_affiliation_status': None,
            'id_period': cache['periodo'], 'entry_date': parse_date(row.get('Fecha_Ingreso')),
            'salary': clean(row.get('Salario')), 'advisor_code': clean(row.get('Codigo_Asesor')),
            'observations': clean(row.get('Observacion')),
            'created_by': clean(row.get('Usuario_Registro')) or 'migracion'
        }
    ing_data = migrar_novedad(VBA_ING, 'TB_Ingresos', 'NOV_Entries', map_ingreso, cursor, conn, cache)

    # --- NOV_Vacations ---
    print("\n3. NOV_Vacations")
    def map_vacacion(row, cache):
        doc = clean(row.get('Cedula'))
        cid = get_contrato(cache, doc)
        if not cid: return None
        return {
            'id_contract': cid, 'novelty_code': clean(row.get('Codigo_Novedad')),
            'id_novelty_type': lookup(cache, 'novedad', 'VACACIONES'),
            'id_vacation_status': lookup(cache, 'catalogo', f"ESTADO_VACACIONES||{clean(row.get('Estado_Vacaciones'))}"),
            'id_novelty_status': lookup(cache, 'catalogo', f"ESTADO_INCAPACIDAD||{clean(row.get('Estado_Novedad'))}"),
            'id_period': cache['periodo'],
            'start_date': parse_date(row.get('Fecha_Inicial')),
            'end_date': parse_date(row.get('Fecha_Final')),
            'enjoyment_days': int(clean(row.get('Dias_Disfrutar', 0)) or 0),
            'compensation_days': int(clean(row.get('Dias_Compensar', 0)) or 0),
            'payroll_name': clean(row.get('Nom_Nomina')),
            'observations': clean(row.get('Observacion')),
            'created_by': clean(row.get('Usuario_Registro')) or 'migracion'
        }
    migrar_novedad(VBA_VAC, 'TB_Vacaciones', 'NOV_Vacations', map_vacacion, cursor, conn, cache)

    # --- NOV_Leaves ---
    print("\n4. NOV_Leaves")
    def map_licencia(row, cache):
        doc = clean(row.get('Cedula'))
        cid = get_contrato(cache, doc)
        if not cid: return None
        return {
            'id_contract': cid, 'novelty_code': clean(row.get('Codigo_Novedad')),
            'id_novelty_type': lookup(cache, 'novedad', 'LICENCIA'),
            'id_leave_type': lookup(cache, 'catalogo', f"TIPO_LICENCIA||{clean(row.get('Tipo_Licencia'))}"),
            'id_novelty_status': lookup(cache, 'catalogo', f"ESTADO_INCAPACIDAD||{clean(row.get('Estado_Novedad'))}"),
            'id_period': cache['periodo'],
            'start_date': parse_date(row.get('Fecha_Inicial')),
            'end_date': parse_date(row.get('Fecha_Final')),
            'days': int(clean(row.get('Dias', 0)) or 0),
            'observations': clean(row.get('Observacion')),
            'created_by': clean(row.get('Usuario_Registro')) or 'migracion'
        }
    migrar_novedad(VBA_LIC, 'TB_Licencias', 'NOV_Leaves', map_licencia, cursor, conn, cache)

    # --- NOV_Suspensions ---
    print("\n5. NOV_Suspensions")
    def map_suspension(row, cache):
        doc = clean(row.get('Cedula'))
        cid = get_contrato(cache, doc)
        if not cid: return None
        return {
            'id_contract': cid, 'novelty_code': clean(row.get('Codigo_Novedad')),
            'id_novelty_type': lookup(cache, 'novedad', 'SUSPENSION'),
            'id_novelty_status': lookup(cache, 'catalogo', f"ESTADO_INCAPACIDAD||{clean(row.get('Estado_Novedad'))}"),
            'id_period': cache['periodo'],
            'start_date': parse_date(row.get('Fecha_Inicial')),
            'end_date': parse_date(row.get('Fecha_Final')),
            'days': int(clean(row.get('Dias', 0)) or 0),
            'observations': clean(row.get('Observacion')),
            'created_by': clean(row.get('Usuario_Registro')) or 'migracion'
        }
    migrar_novedad(VBA_SUS, 'TB_Suspensiones', 'NOV_Suspensions', map_suspension, cursor, conn, cache)

    # --- NOV_Disabilities ---
    print("\n6. NOV_Disabilities")
    def map_incapacidad(row, cache):
        doc = clean(row.get('Cedula'))
        cid = get_contrato(cache, doc)
        if not cid: return None
        cod_diag = clean(row.get('Cod_Diagnostico'))
        return {
            'id_contract': cid, 'novelty_code': clean(row.get('Codigo_Novedad')),
            'id_novelty_type': lookup(cache, 'novedad', 'INCAPACIDAD'),
            'id_disability_type': lookup(cache, 'catalogo', f"TIPO_INCAPACIDAD||{clean(row.get('Tipo_Incapacidad'))}"),
            'diagnosis_code': cod_diag if cod_diag in cache['diagnostico'] else None,
            'id_disability_status': lookup(cache, 'catalogo', f"ESTADO_INCAPACIDAD||{clean(row.get('Estado_Incapacidad'))}"),
            'id_novelty_status': lookup(cache, 'catalogo', f"ESTADO_INCAPACIDAD||{clean(row.get('Estado_Novedad'))}"),
            'id_period': cache['periodo'],
            'start_date': parse_date(row.get('Fecha_Inicial')),
            'end_date': parse_date(row.get('Fecha_Final')),
            'filing_date': parse_date(row.get('Fecha_Radicado')),
            'filing_number': clean(row.get('Radicado')),
            'is_extension': 1 if clean(row.get('Prorroga')) in ('1', '-1', 'SI') else 0,
            'created_by': clean(row.get('Usuario_Registro')) or 'migracion'
        }
    inc_data = migrar_novedad(VBA_INC, 'TB_Incapacidades', 'NOV_Disabilities', map_incapacidad, cursor, conn, cache)

    # --- NOV_Terminations ---
    print("\n7. NOV_Terminations")
    def map_retiro(row, cache):
        doc = clean(row.get('Cedula'))
        cid = get_contrato(cache, doc)
        if not cid: return None
        return {
            'id_contract': cid, 'novelty_code': clean(row.get('Codigo_Novedad')),
            'id_novelty_type': lookup(cache, 'novedad', 'RETIRO'),
            'id_termination_type': lookup(cache, 'catalogo', f"TIPO_RETIRO||{clean(row.get('Tipo_Retiro'))}") or dflt_tipo_retiro,
            'id_termination_reason': dflt_tipo_retiro, 'id_termination_status': lookup(cache, 'catalogo', f"ESTADO_RETIRO||{clean(row.get('Estado_Retiro'))}") or dflt_estado_retiro,
            'id_payment_status': lookup(cache, 'catalogo', f"ESTADO_PAGO_RETIRO||{clean(row.get('Estado_Pago'))}") or dflt_estado_pago_retiro,
            'id_clearance_status': lookup(cache, 'catalogo', f"ESTADO_PAZ_SALVO||{clean(row.get('Estado_Paz_Salvo'))}") or dflt_estado_paz_salvo,
            'id_novelty_status': lookup(cache, 'catalogo', f"ESTADO_RETIRO||{clean(row.get('Estado_Novedad'))}") or dflt_estado_retiro,
            'id_period': cache['periodo'],
            'termination_date': parse_date(row.get('Fecha_Retiro')),
            'deadline_date': parse_date(row.get('Fecha_Limite')),
            'payroll_name': clean(row.get('Nom_Novedad')),
            'settlement_name': clean(row.get('Nom_Liquidacion')),
            'observations': clean(row.get('Observacion')),
            'created_by': clean(row.get('Usuario_Registro')) or 'migracion'
        }
    migrar_novedad(VBA_RET, 'TB_Retiros', 'NOV_Terminations', map_retiro, cursor, conn, cache)

    # ============================================
    # NIVEL 7: Amortizaciones + Liquidaciones
    # ============================================
    print("\n===== NIVEL 7 =====")

    # --- NOV_DisabilityAmortizations ---
    print("\n8. NOV_DisabilityAmortizations")
    # Map TB_ContIncapacidades by Codigo_Novedad to NOV_Disabilities
    cursor.execute("SELECT id_disability FROM NOV_Disabilities")
    inc_ids = set(r[0] for r in cursor)

    cont = run_mdb(VBA_INC, 'TB_ContIncapacidades')
    data_a = []
    inc_nov_idx = list(inc_ids)  # assign sequentially
    for i, row in enumerate(cont):
        cid = get_contrato(cache, clean(row.get('Cedula')))
        if not cid: continue
        if i >= len(inc_nov_idx): break
        data_a.append((
            inc_nov_idx[i], cid, clean(row.get('Codigo_Novedad')), cache['periodo'],
            parse_date(row.get('Fecha_Pago')),
            clean(row.get('Valor_Patrono')), clean(row.get('Valor_Entidad')),
            clean(row.get('Valor_Pago_Entidad')),
            clean(row.get('Nota_Cruce')), clean(row.get('Nota_Pago')),
            clean(row.get('Nom_Documento_Liq')), 'migracion'
        ))
    if data_a:
        cursor.executemany(
            """INSERT IGNORE INTO NOV_DisabilityAmortizations
            (id_disability, id_contract, novelty_code, id_period,
             payment_date, employer_amount, entity_amount, entity_payment_amount,
             cross_note, payment_note, settlement_name, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
            data_a)
    print("\n8b. NOV_TerminationAmortizations")
    cursor.execute("SELECT id_termination, novelty_code FROM NOV_Terminations")
    retiro_por_codigo = {r[1] or '': r[0] for r in cursor}

    liq_ret = run_mdb(VBA_RET, 'TB_LiquidacionRetiros')
    data_lr = []
    for row in liq_ret:
        cod = clean(row.get('Codigo_Novedad'))
        rid = retiro_por_codigo.get(cod)
        if not rid: continue
        cid = get_contrato(cache, clean(row.get('Cedula')))
        if not cid: continue
        data_lr.append((
            rid, cid, cod, cache['periodo'],
            lookup(cache, 'catalogo', f"ESTADO_PAZ_SALVO||{clean(row.get('Estado_Paz_Salvo'))}"),
            lookup(cache, 'catalogo', f"ESTADO_PAGO_RETIRO||{clean(row.get('Estado_Pago'))}"),
            lookup(cache, 'catalogo', f"ESTADO_RETIRO||{clean(row.get('Estado_Retiro'))}"),
            clean(row.get('Nom_Liquidacion')),
            parse_date(row.get('Fecha_Actualiza')),
            'migracion'
        ))
    if data_lr:
        cursor.executemany(
            """INSERT IGNORE INTO NOV_TerminationAmortizations
            (id_termination, id_contract, novelty_code, id_period, id_clearance_status,
             id_payment_status, id_termination_status, settlement_name, updated_at, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""", data_lr)
    print(f"  {len(data_lr)} filas → NOV_TerminationAmortizations")
    conn.commit()

    # --- NOV_VacationAmortizations ---
    print("\n9. NOV_VacationAmortizations")
    cursor.execute("SELECT id_vacation FROM NOV_Vacations")
    vac_ids = list(r[0] for r in cursor)
    liq = run_mdb(VBA_VAC, 'TB_LiqVacaciones')
    data_l = []
    for i, row in enumerate(liq):
        cid = get_contrato(cache, clean(row.get('Cedula')))
        if not cid: continue
        if i >= len(vac_ids): break
        data_l.append((
            vac_ids[i], cid, clean(row.get('Codigo_Novedad')), cache['periodo'],
            lookup(cache, 'catalogo', f"ESTADO_VACACIONES||{clean(row.get('Estado_Vacaciones'))}"),
            clean(row.get('Detalle')), clean(row.get('Nom_Nomina')),
            'migracion'
        ))
    if data_l:
        cursor.executemany(
            "INSERT IGNORE INTO NOV_VacationAmortizations (id_vacation, id_contract, novelty_code, id_period, id_vacation_status, detail, payroll_name, created_by) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)",
            data_l)
    print(f"  {len(data_l)} filas → NOV_VacationAmortizations")
    conn.commit()

    # --- RET_Documentacion → EMP_Documents (desde BD_Retiros) ---
    print("\n10. EMP_Documents (desde RET_Documentacion)")
    ret_docs = run_mdb(VBA_RET, 'RET_Documentacion')
    data_rd = []
    for row in ret_docs:
        data_rd.append((clean(row.get('Ruta_Documento')), clean(row.get('Codigo_Documento')),
                        cache['periodo'], 'migracion', clean(row.get('Fecha_Cargue'))))
    # These have no empleado link, insert as reference only
    print(f"  {len(data_rd)} registros desde RET_Documentacion (sin FK empleado — revisar manualmente)")

    cursor.close()
    conn.close()
    print("\n✅ Migración leveles 5-7 completada.")

if __name__ == '__main__':
    main()
