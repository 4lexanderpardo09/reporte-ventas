#!/usr/bin/env python3
"""Migracion Nivel 4: Empleados (BD_Empleados.accdb -> MySQL)"""

import subprocess, csv, io, re, mysql.connector
from datetime import datetime

DB_CONFIG = {
    'host': '127.0.0.1', 'port': 3306, 'user': 'root',
    'password': '@Ap200905', 'database': 'intranetdb'
}
VBA = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Empleados.accdb"

def run_mdb(table: str) -> list[dict]:
    r = subprocess.run(['mdb-export', VBA, table], capture_output=True, text=True)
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
    for fmt in ('%m/%d/%y %H:%M:%S', '%m/%d/%Y %H:%M:%S', '%Y-%m-%d'):
        try: return datetime.strptime(v, fmt).strftime('%Y-%m-%d')
        except: pass
    return None

def build_cache(cursor):
    """Build lookup dictionaries from MySQL"""
    cache = {}

    # CAT_Catalogs by tipo + description
    cursor.execute("SELECT id_catalog, catalog_type, catalog_description FROM CAT_Catalogs")
    cache['catalogo'] = {}
    for cid, tipo, desc in cursor:
        key = f"{tipo}||{desc.upper().strip()}"
        cache['catalogo'][key] = cid

    # CAT_PaymentForms by name
    cursor.execute("SELECT id_payment_form, payment_form_name FROM CAT_PaymentForms")
    cache['forma_pago'] = {}
    for cid, nom in cursor:
        cache['forma_pago'][nom.upper().strip()] = cid

    # CAT_ContractTypes by name
    cursor.execute("SELECT id_contract_type, contract_type_name FROM CAT_ContractTypes")
    cache['tipo_contrato'] = {}
    for cid, nom in cursor:
        cache['tipo_contrato'][nom.upper().strip()] = cid

    # CAT_SalaryTypes by name
    cursor.execute("SELECT id_salary_type, salary_type_name FROM CAT_SalaryTypes")
    cache['tipo_salario'] = {}
    for cid, nom in cursor:
        cache['tipo_salario'][nom.upper().strip()] = cid

    # CAT_EmploymentTypes by name
    cursor.execute("SELECT id_employment_type, employment_type_name FROM CAT_EmploymentTypes")
    cache['tipo_vinculacion'] = {}
    for cid, nom in cursor:
        cache['tipo_vinculacion'][nom.upper().strip()] = cid

    # CAT_ContributorTypes by name
    cursor.execute("SELECT id_contributor_type, contributor_type_name FROM CAT_ContributorTypes")
    cache['tipo_cotizante'] = {}
    for cid, nom in cursor:
        cache['tipo_cotizante'][nom.upper().strip()] = cid

    # CAT_RiskLevels by name
    cursor.execute("SELECT id_risk_level, risk_level_name FROM CAT_RiskLevels")
    cache['nivel_riesgo'] = {}
    for cid, nom in cursor:
        cache['nivel_riesgo'][nom.upper().strip()] = cid

    # CAT_ContractStatuses by name
    cursor.execute("SELECT id_contract_status, contract_status_name FROM CAT_ContractStatuses")
    cache['status_contrato'] = {}
    for cid, nom in cursor:
        cache['status_contrato'][nom.upper().strip()] = cid

    # CAT_WorkShifts by name
    cursor.execute("SELECT id_work_shift, work_shift_name FROM CAT_WorkShifts")
    cache['jornada'] = {}
    for cid, nom in cursor:
        cache['jornada'][nom.upper().strip()] = cid

    # CAT_Entities by tipo + name
    cursor.execute("SELECT id_entity, entity_type, entity_name FROM CAT_Entities")
    cache['entidad'] = {}
    for cid, tipo, nom in cursor:
        cache['entidad'][f"{tipo}||{nom.upper().strip()}"] = cid

    # CAT_Banks by name
    cursor.execute("SELECT id_bank, bank_name FROM CAT_Banks")
    cache['banco'] = {}
    for cid, nom in cursor:
        cache['banco'][nom.upper().strip()] = cid

    # CAT_WorkCenters by name
    cursor.execute("SELECT id_work_center, work_center_name FROM CAT_WorkCenters")
    cache['centro_trabajo'] = {}
    for cid, nom in cursor:
        cache['centro_trabajo'][nom.upper().strip()] = cid

    # CAT_Areas by name
    cursor.execute("SELECT id_area, area_name FROM CAT_Areas")
    cache['area'] = {}
    for cid, nom in cursor:
        cache['area'][nom.upper().strip()] = cid

    # CAT_Positions by name
    cursor.execute("SELECT id_position, position_name FROM CAT_Positions")
    cache['cargo'] = {}
    for cid, nom in cursor:
        cache['cargo'][nom.upper().strip()] = cid

    # CAT_Companies by name
    cursor.execute("SELECT id_company, company_name FROM CAT_Companies")
    cache['empresa'] = {}
    for cid, nom in cursor:
        cache['empresa'][nom.upper().strip()] = cid

    # CAT_Periods -- get or create default
    cursor.execute("SELECT id_period FROM CAT_Periods LIMIT 1")
    row = cursor.fetchone()
    if row:
        cache['periodo'] = row[0]
    else:
        cursor.execute(
            "INSERT INTO CAT_Periods (year, month, description, start_date, end_date, status, created_by) "
            "VALUES (2026, 1, 'MIGRACION', '2026-01-01', '2026-12-31', 'ABIERTO', 'migracion')"
        )
        cache['periodo'] = cursor.lastrowid

    return cache

def lookup(cache, key, val):
    """Fuzzy lookup. Prefers: exact > shorter contains (tighter match) > longer contains."""
    if not val: return None
    v = val.upper().strip()
    cache_dict = cache.get(key, {})

    # Exact match
    if v in cache_dict:
        return cache_dict[v]

    # Contains match -- prefer shorter k (tighter match, avoids "TECNICO" -> "TECNOLOGIA")
    matches = []
    for k, cid in cache_dict.items():
        if v in k:
            matches.append((len(k), k, cid))
        elif k in v:
            matches.append((len(v) - len(k), k, cid))
    if matches:
        matches.sort(key=lambda x: x[0])  # shorter first = tighter match
        return matches[0][2]

    return None
    for k, cid in cache_dict.items():
        if k[:10] == v[:10]:
            return cid

    return None

def main():
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    # Dynamic FK defaults
    cursor.execute('SELECT MIN(id_contract_type) FROM CAT_ContractTypes'); dflt_ct = cursor.fetchone()[0] or 1
    cursor.execute('SELECT MIN(id_position) FROM CAT_Positions'); dflt_pos = cursor.fetchone()[0] or 1
    cursor.execute('SELECT MIN(id_area) FROM CAT_Areas'); dflt_area = cursor.fetchone()[0] or 1
    cursor.execute('SELECT MIN(id_contract_status) FROM CAT_ContractStatuses'); dflt_cs = cursor.fetchone()[0] or 1
    cursor.execute('SELECT MIN(id_employee_status) FROM CAT_EmployeeStatuses'); dflt_es = cursor.fetchone()[0] or 1
    cache = build_cache(cursor)
    print(f"Periodo default: {cache['periodo']}")

    # ============================================
    # 1. EMP_Employees (desde TB_BasicosEmpleados + TB_AfiliacionEmpleados + TB_PagoEmpleados)
    # ============================================
    print("\n1. EMP_Employees")
    basicos = run_mdb('TB_BasicosEmpleados')
    afiliacion = run_mdb('TB_AfiliacionEmpleados')
    pago = run_mdb('TB_PagoEmpleados')
    sistema = run_mdb('TB_SistemaEmpleados')

    # Index by documento
    afil_map = {r.get('Numero_Documento','').strip(): r for r in afiliacion}
    pago_map = {r.get('Numero_Documento','').strip(): r for r in pago}
    sist_map = {r.get('Numero_Documento','').strip(): r for r in sistema}

    empleados = []
    data_fisicos = []

    for row in basicos:
        doc = clean(row.get('Numero_Documento'))
        if not doc: continue

        # Generar id_period desde Fecha_Creacion si existe
        if doc in sist_map:
            fcrea = parse_date(sist_map[doc].get('Fecha_Creacion', ''))
        else:
            fcrea = None

        tipo_doc_str = clean(row.get('Tipo_Documento'))
        # Normalize: "CEDULA" en VBA = CEDULA DE CIUDADANIA
        if tipo_doc_str and tipo_doc_str.upper() == 'CEDULA':
            tipo_doc_str = 'CEDULA DE CIUDADANIA'

        sexo_str = clean(row.get('Sexo'))
        if sexo_str and sexo_str.upper() == 'SIN DEFINIR':
            sexo_str = 'OTRO'

        # Normalize nivel educativo: VBA tiene payment_form_name sin prefijo numerico
        ne_str = clean(row.get('Nivel_Educativo'))
        mapa_ne = {
            'PRIMARIA': '1. PRIMARIA', 'BACHILLERATO': '2. BACHILLERATO',
            'TECNICO': '3. TECNICO', 'TECNOLOGIA': '4. TECNOLOGIA',
            'UNIVERSITARIO': '5. UNIVERSITARIO', 'ESPECIALIZACION': '6. ESPECIALIZACION',
            'MAESTRIA': '7. MAESTRIA', 'DOCTORADO': '8. DOCTORADO',
            'POSTDOCTORADO': '9. POSTDOCTORADO',
        }
        if ne_str and ne_str.upper() in mapa_ne:
            ne_str = mapa_ne[ne_str.upper()]

        empleados.append({
            'document_number': doc,
            'id_document_type': lookup(cache, 'catalogo', f"TIPO_DOC||{tipo_doc_str}") if tipo_doc_str else None,
            'first_name': clean(row.get('Primer_Nombre')) or '',
            'middle_name': clean(row.get('Segundo_Nombre')),
            'last_name': clean(row.get('Primer_Apellido')) or '',
            'second_last_name': clean(row.get('Segundo_Apellido')),
            'birth_date': parse_date(row.get('Fecha_Nacimiento')),
            'id_birth_city': None,  # VBA tiene IDs inconsistentes
            'document_issue_date': parse_date(row.get('Fecha_Expedicion')),
            'id_document_issue_place': None,
            'id_gender': lookup(cache, 'catalogo', f"GENERO||{sexo_str}") if sexo_str else None,
            'id_marital_status': lookup(cache, 'catalogo', f"ESTADO_CIVIL||{clean(row.get('Estado_Civil'))}"),
            'id_blood_type': lookup(cache, 'catalogo', f"TIPO_SANGRE||{clean(row.get('Tipo_Sangre'))}"),
            'id_education_level': lookup(cache, 'catalogo', f"NIVEL_EDUCATIVO||{ne_str}") if ne_str else None,
            'children_count': int(clean(row.get('Numero_Hijos', '0')) or 0),
            'socioeconomic_level': int(clean(row.get('Estrato', '0'))) if clean(row.get('Estrato')) and clean(row.get('Estrato')) not in ('0', '.') else None,
            'notes': clean(row.get('Notas')),
            'id_payment_form': None,  # from pago
            'id_bank': None,  # from pago
            'id_account_type': None,  # from pago
            'account_number': None,  # from pago
            'id_eps': None,  # from afiliacion
            'id_afp': None,
            'id_arl': None,
            'id_ccf': None,
            'id_severance_fund': None,
            'id_employee_status': None,
            'id_period': cache['periodo'],
            'created_by': clean(sist_map.get(doc, {}).get('Usuario_Registra', 'migracion')) or 'migracion',
        })

        # Datos fisicos
        peso_str = clean(row.get('Peso_Kg'))
        est_str = clean(row.get('Estatura_Mts'))
        data_fisicos.append({
            'doc': doc,
            'height_meters': float(est_str) if est_str and est_str != '0' else None,
            'weight_kg': float(peso_str) if peso_str and peso_str != '0' else None,
            'shoe_size': int(clean(row.get('Talla_Calzado', '0'))) if clean(row.get('Talla_Calzado')) and clean(row.get('Talla_Calzado')) != '0' else None,
            'shirt_size': clean(row.get('Talla_Camisa')),
            'pants_size': clean(row.get('Talla_Pantalon')),
        })

        # Afiliacion
        af = afil_map.get(doc, {})
        emp = empleados[-1]
        emp['id_eps'] = lookup(cache, 'entidad', f"EPS||{clean(af.get('Entidad_Salud'))}")
        emp['id_afp'] = lookup(cache, 'entidad', f"AFP||{clean(af.get('Fondo_Pension'))}")
        emp['id_arl'] = lookup(cache, 'entidad', f"ARL||{clean(af.get('Entidad_Riesgos'))}")
        emp['id_ccf'] = lookup(cache, 'entidad', f"CCF||{clean(af.get('Caja_Compensacion'))}")
        emp['id_severance_fund'] = lookup(cache, 'entidad', f"CESANTIAS||{clean(af.get('Fondo_Cesantias'))}")

        # Pago
        pg = pago_map.get(doc, {})
        emp['id_payment_form'] = lookup(cache, 'forma_pago', clean(pg.get('Forma_Pago')))
        emp['id_bank'] = lookup(cache, 'banco', clean(pg.get('Banco_Empleado')))
        emp['account_number'] = clean(pg.get('Numero_Cuenta'))
        tc = clean(pg.get('Tipo_Cuenta'))
        emp['id_account_type'] = lookup(cache, 'catalogo', f"TIPO_CUENTA||{tc}") if tc else None

    # Insert empleados
    cm_emp = {
        'document_number': 'document_number', 'id_document_type': 'id_document_type',
        'first_name': 'first_name', 'middle_name': 'middle_name',
        'last_name': 'last_name', 'second_last_name': 'second_last_name',
        'birth_date': 'birth_date', 'document_issue_date': 'document_issue_date',
        'id_gender': 'id_gender', 'id_marital_status': 'id_marital_status',
        'id_blood_type': 'id_blood_type', 'id_education_level': 'id_education_level',
        'children_count': 'children_count', 'socioeconomic_level': 'socioeconomic_level', 'notes': 'notes',
        'id_payment_form': 'id_payment_form',
        'id_bank': 'id_bank', 'id_account_type': 'id_account_type',
        'account_number': 'account_number', 'id_eps': 'id_eps',
        'id_afp': 'id_afp', 'id_arl': 'id_arl', 'id_ccf': 'id_ccf',
        'id_severance_fund': 'id_severance_fund', 'id_period': 'id_period',
        'created_by': 'created_by'
    }

    cols = ','.join(cm_emp.keys())
    ph = ','.join(['%s'] * len(cm_emp))
    data = []
    for emp in empleados:
        vals = []
        for c in cm_emp:
            vals.append(emp.get(c))
        data.append(tuple(vals))

    # Insert in batches
    batch_size = 100
    for i in range(0, len(data), batch_size):
        batch = data[i:i+batch_size]
        cursor.executemany(f"INSERT IGNORE INTO EMP_Employees ({cols}) VALUES ({ph})", batch)
    print(f"  {len(data)} filas -> EMP_Employees")
    conn.commit()

    # Set status ACTIVO for empleados without status
    cursor.execute("UPDATE EMP_Employees SET id_employee_status = 1 WHERE id_employee_status IS NULL")
    if cursor.rowcount:
        print(f"  {cursor.rowcount} empleados -> status ACTIVO")
    conn.commit()

    # ============================================
    # 2. EMP_PhysicalData
    # ============================================
    print("\n2. EMP_PhysicalData")
    # Get id_employee mapping
    cursor.execute("SELECT document_number, id_employee FROM EMP_Employees")
    doc_to_id = dict(cursor)

    data_f = []
    for df in data_fisicos:
        eid = doc_to_id.get(df['doc'])
        if not eid: continue
        data_f.append((
            eid, df['height_meters'], df['weight_kg'],
            df['shoe_size'], df['shirt_size'], df['pants_size']
        ))

    cursor.executemany(
        "INSERT IGNORE INTO EMP_PhysicalData (id_employee, height_meters, weight_kg, shoe_size, shirt_size, pants_size) VALUES (%s,%s,%s,%s,%s,%s)",
        data_f
    )
    print(f"  {len(data_f)} filas -> EMP_PhysicalData")
    conn.commit()

    # ============================================
    # 3. EMP_ContactData (contacto + emergencia)
    # ============================================
    print("\n3. EMP_ContactData")
    contacto = run_mdb('TB_ContactoEmpleados')
    per_contacto = run_mdb('TB_PerContactoEmpleados')
    per_map = {r.get('Numero_Documento','').strip(): r for r in per_contacto if r.get('Numero_Documento')}

    # Build ciudad lookup by name
    cursor.execute("SELECT city_name, id_city FROM CAT_Cities")
    ciudad_por_nombre = {}
    for nom, cid in cursor:
        key = nom.strip().upper().replace('I','I').replace('O','O').replace('A','A').replace('E','E').replace('U','U').replace('N','N')
        ciudad_por_nombre[key] = cid

    def buscar_ciudad(nombre_vba):
        if not nombre_vba: return None
        key = nombre_vba.strip().upper().replace('I','I').replace('O','O').replace('A','A').replace('E','E').replace('U','U').replace('N','N')
        # Exact match
        if key in ciudad_por_nombre:
            return ciudad_por_nombre[key]
        # Contains match
        for k, cid in ciudad_por_nombre.items():
            if key in k or k in key:
                return cid
        return None

    data_c = []
    for row in contacto:
        doc = clean(row.get('Numero_Documento'))
        eid = doc_to_id.get(doc)
        if not eid: continue

        pc = per_map.get(doc, {})
        ciudad_nom = clean(row.get('Ciudad_Residencia'))
        ciudad_id = buscar_ciudad(ciudad_nom)
        data_c.append((
            eid,
            clean(row.get('Direccion_Residencia')),
            ciudad_id,
            clean(row.get('Barrio_Residencia')),
            clean(row.get('Codigo_Postal')),
            clean(row.get('Telefono_1')),
            clean(row.get('Telefono_2')),
            clean(row.get('Movil')),
            clean(row.get('Email')),
            clean(pc.get('Nombres_Contacto')),
            clean(pc.get('Parentezco_Contacto')),
            clean(pc.get('Movil_Contacto')),
            clean(pc.get('NumDoc_Contacto')),
        ))

    cursor.executemany(
        "INSERT IGNORE INTO EMP_ContactData (id_employee, residence_address, id_residence_city, residence_neighborhood, postal_code, phone_1, phone_2, mobile, email, emergency_contact_name, emergency_contact_relationship, emergency_contact_phone, emergency_contact_document) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)",
        data_c
    )
    print(f"  {len(data_c)} filas -> EMP_ContactData")
    conn.commit()

    # ============================================
    # 4. EMP_Contracts (desde TB_ContratosEmpleados)
    # ============================================
    print("\n4. EMP_Contracts")
    contratos = run_mdb('TB_ContratosEmpleados')

    # Normalize auxilio
    aux_map = {
        'EN EFECTIVO': 1, 'SI': 1, 'NO': 0,
        '0': 0, '1': 1
    }

    data_ct = []
    for row in contratos:
        doc = clean(row.get('Numero_Documento'))
        eid = doc_to_id.get(doc)
        if not eid: continue

        aux_str = clean(row.get('Auxilio_Transporte'))
        aux_val = 0
        for k, v in aux_map.items():
            if aux_str and k in aux_str.upper():
                aux_val = v
                break

        sal_str = clean(row.get('Salario'))
        num_cont = clean(row.get('Numero_Contrato'))
        # VBA uses "1" for 281 contratos -- dedup
        if num_cont == '1':
            num_cont = f"CT-{eid}"

        # Normalizar valores VBA
        vinc_str = clean(row.get('Tipo_Vinculacion'))
        if vinc_str and vinc_str.upper() == 'CONTRATO LABORAL':
            vinc_str = 'DEPENDIENTE'

        jorn_str = clean(row.get('Jornada'))
        if jorn_str and jorn_str.upper() == 'LUN_SAB':
            jorn_str = 'LUNES A SABADO'

        data_ct.append((
            eid,
            num_cont,
            lookup(cache, 'tipo_contrato', clean(row.get('Tipo_Contrato'))),
            lookup(cache, 'cargo', clean(row.get('Cargo'))),
            lookup(cache, 'area', clean(row.get('Area_Trabajo'))),
            parse_date(row.get('Fecha_Ingreso')),
            parse_date(row.get('Fecha_Retiro')),
            1 if clean(row.get('Contrato_Vence')) == 'INDEFINIDO' or not clean(row.get('Contrato_Vence')) else 0,
            float(sal_str) if sal_str else 0,
            aux_val,
            int(clean(row.get('DiasPago_Vacaciones', 15)) or 15),
            1 if clean(row.get('Estado_Contrato', '')).upper() == 'ACTIVO' else 0,
            lookup(cache, 'tipo_salario', clean(row.get('Tipo_Salario'))),
            lookup(cache, 'tipo_vinculacion', vinc_str),
            lookup(cache, 'tipo_cotizante', clean(row.get('Tipo_Cotizante'))),
            lookup(cache, 'status_contrato', clean(row.get('Estado_Contrato'))),
            lookup(cache, 'centro_trabajo', clean(row.get('Centro_Trabajo'))),
            lookup(cache, 'empresa', clean(row.get('Empresa'))),
            lookup(cache, 'jornada', jorn_str),
            parse_date(row.get('Contrato_Vence')),
            cache['periodo'],
            'migracion',
        ))

    cursor.executemany(
        """INSERT IGNORE INTO EMP_Contracts
        (id_employee, contract_number, id_contract_type, id_position, id_area,
         start_date, end_date, is_indefinite, base_salary, transport_allowance,
         vacation_days, is_active, id_salary_type, id_employment_type,
         id_contributor_type, id_contract_status, id_work_center, id_company,
         id_work_shift, expiration_date, id_period, created_by)
        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
        data_ct
    )
    print(f"  {len(data_ct)} filas -> EMP_Contracts (desde VBA)")

    # Create placeholder contracts for employees without one
    cursor.execute("""
        SELECT e.id_employee, e.document_number FROM EMP_Employees e
        LEFT JOIN EMP_Contracts c ON c.id_employee = e.id_employee
        WHERE c.id_contract IS NULL
    """)
    sin_contrato = cursor.fetchall()
    placeholders = []
    for eid, doc in sin_contrato:
        placeholders.append((
            eid, f"PH-{doc or eid}", dflt_ct, dflt_pos, dflt_area,
            '1970-01-01', None, 0, 0, 0, 15, 0,
            None, None, None, dflt_cs, None, None,
            None, None, cache['periodo'], 'migracion'
        ))
    if placeholders:
        cursor.executemany(
            """INSERT IGNORE INTO EMP_Contracts
            (id_employee, contract_number, id_contract_type, id_position, id_area,
             start_date, end_date, is_indefinite, base_salary, transport_allowance,
             vacation_days, is_active, id_salary_type, id_employment_type,
             id_contributor_type, id_contract_status, id_work_center, id_company,
             id_work_shift, expiration_date, id_period, created_by)
            VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)""",
            placeholders
        )
    print(f"  {len(placeholders)} filas -> EMP_Contracts (placeholders inactivos)")
    conn.commit()

    cursor.close()
    conn.close()
    print("\n✅ Migracion nivel 4 (empleados) completada.")

if __name__ == '__main__':
    main()
