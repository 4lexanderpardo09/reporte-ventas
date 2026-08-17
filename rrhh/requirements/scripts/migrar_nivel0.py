#!/usr/bin/env python3
"""Migración Nivel 0: Tablas independientes (sin FKs) de BD_Catalogos → MySQL"""

import subprocess, csv, io, sys, mysql.connector
from typing import Optional

DB_CONFIG = {
    'host': '127.0.0.1',
    'port': 3306,
    'user': 'root',
    'password': '@Ap200905',
    'database': 'intranetdb'
}

VBA_PATH = "/home/alexander/dev/intranet/rrhh/requirements/bd-vba/BD_Catalogos.accdb"

def run_mdb(table: str) -> list[dict]:
    """Extrae datos de una tabla VBA via mdb-export"""
    result = subprocess.run(
        ['mdb-export', VBA_PATH, table],
        capture_output=True, text=True
    )
    if result.returncode != 0:
        print(f"  ERROR: {result.stderr}")
        return []
    reader = csv.DictReader(io.StringIO(result.stdout))
    return [row for row in reader]

def insert_many(cursor, table: str, rows: list[dict], col_map: dict):
    """Inserta filas en MySQL mapeando columnas VBA → MySQL"""
    if not rows:
        return
    mysql_cols = list(col_map.keys())
    vba_cols = [col_map[c] for c in mysql_cols]

    placeholders = ','.join(['%s'] * len(mysql_cols))
    cols_sql = ','.join(mysql_cols)
    sql = f"INSERT INTO {table} ({cols_sql}) VALUES ({placeholders})"

    data = []
    for row in rows:
        vals = []
        for vc in vba_cols:
            v = row.get(vc, '')
            if isinstance(v, str):
                v = v.strip()
                if v == '' or v == '.':
                    v = None
            vals.append(v)
        data.append(tuple(vals))

    cursor.executemany(sql, data)
    print(f"  {len(data)} filas → {table}")

def main():
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    total = 0

    # ============================================
    # 1. CAT_Countries
    # ============================================
    print("\n1. CAT_Countries")
    rows = run_mdb('Paises')
    col_map = {'country_code': 'Codigo_Pais', 'country_name': 'Nombre_Pais'}
    insert_many(cursor, 'CAT_Countries', rows, col_map)

    # ============================================
    # 2. CAT_Catalogs (dominios simples: id, nombre)
    # ============================================
    catalogos_map = {
        'TBcat_TipDocIdentificacion': ('TIPO_DOC', 'Doc_Identificacion'),
        'TBcat_Genero': ('GENERO', 'Sexo'),
        'TBcat_EstadoCivil': ('ESTADO_CIVIL', 'Estado_Civil'),
        'TBcat_TipoSangre': ('TIPO_SANGRE', 'Tipo_Sangre'),
        'TBcat_NivelEducativo': ('NIVEL_EDUCATIVO', 'Nivel_Educativo'),
        'TBcat_TipoCuentaBancaria': ('TIPO_CUENTA', 'Tipo_Cuenta'),
        'TBcat_TipLicencia': ('TIPO_LICENCIA', 'Tipo_Licencia'),
        'TBcat_TipIncapacidad': ('TIPO_INCAPACIDAD', 'Tipo_Incapacidad'),
        'TBcat_TipRetiro': ('TIPO_RETIRO', 'Tipo_Retiro'),
        'TBcat_EstadoIncapacidad': ('ESTADO_INCAPACIDAD', 'Estado_Incapacidad'),
        'TBcat_EstadoVacaciones': ('ESTADO_VACACIONES', 'Estado_Vacaciones'),
        'TBcat_EstadoPagoRetiro': ('ESTADO_PAGO_RETIRO', 'Estado_Pago_Retiro'),
        'TBcat_EstadoPazySalvo': ('ESTADO_PAZ_SALVO', 'Estado_Paz_Salvo'),
        'Tbcat_EstadoRetiro': ('ESTADO_RETIRO', 'Estado_Retiro'),
        'TBcat_DocIncapacidad': ('DOC_INCAPACIDAD', 'Doc_Incapacidad'),
        'TBcat_AuxilioTransporte': ('AUXILIO_TRANSPORTE', 'Auxilio_Transporte'),
    }

    print("\n2. CAT_Catalogs (dominios)")
    for vba_table, (tipo, col_name) in catalogos_map.items():
        rows = run_mdb(vba_table)
        mapped = []
        for row in rows:
            desc = row.get(col_name, '').strip()
            codigo = desc[:20] if desc else '?'
            mapped.append({
                'catalog_type': tipo,
                'code': codigo,
                'description': desc,
                'active': 1
            })
        col_map = {'catalog_type': 'catalog_type', 'catalog_code': 'code',
                   'catalog_description': 'description', 'active': 'active'}
        insert_many(cursor, 'CAT_Catalogs', mapped, col_map)

    # ============================================
    # 3. CAT_PaymentForms
    # ============================================
    print("\n3. CAT_PaymentForms")
    rows = run_mdb('TBcat_FormasPago')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Forma_Pago', '')[:20],
            'name': row.get('Forma_Pago', ''),
            'manages_bank': 1 if row.get('Maneja_Banco', '0') == '1' else 0,
            'active': 1
        })
    col_map = {'payment_form_code': 'code', 'payment_form_name': 'name', 'manages_bank': 'manages_bank', 'active': 'active'}
    insert_many(cursor, 'CAT_PaymentForms', mapped, col_map)

    # VBA usa TRANSFERENCIA como forma de pago (277 empleados)
    cursor.execute("SELECT COUNT(*) FROM CAT_PaymentForms WHERE payment_form_code = 'TRANSFERENCIA'")
    if cursor.fetchone()[0] == 0:
        cursor.execute("INSERT INTO CAT_PaymentForms (payment_form_code, payment_form_name, manages_bank, active) VALUES ('TRANSFERENCIA', 'TRANSFERENCIA', 1, 1)")
        print("  1 filas → CAT_PaymentForms (TRANSFERENCIA)")

    # ============================================
    # 4. CAT_ContractTypes
    # ============================================
    print("\n4. CAT_ContractTypes")
    rows = run_mdb('TBcat_TipoContrato')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Tipo_Contrato', '')[:20],
            'name': row.get('Tipo_Contrato', ''),
            'has_expiration': 1 if row.get('Maneja_Vencimiento', '0') == '1' else 0,
            'active': 1
        })
    col_map = {'contract_type_code': 'code', 'contract_type_name': 'name', 'has_expiration': 'has_expiration', 'active': 'active'}
    insert_many(cursor, 'CAT_ContractTypes', mapped, col_map)

    # ============================================
    # 5. CAT_SalaryTypes
    # ============================================
    print("\n5. CAT_SalaryTypes")
    rows = run_mdb('TBcat_TipoSalario')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Tipo_Salario', '')[:20],
            'name': row.get('Tipo_Salario', ''),
            'active': 1
        })
    col_map = {'salary_type_code': 'code', 'salary_type_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_SalaryTypes', mapped, col_map)

    # ============================================
    # 6. CAT_EmploymentTypes
    # ============================================
    print("\n6. CAT_EmploymentTypes")
    rows = run_mdb('TBcat_TipoVinculacion')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Tipo_Vinculacion', '')[:20],
            'name': row.get('Tipo_Vinculacion', ''),
            'generates_contributions': 1 if row.get('Cotizacion', '0') in ('1', 'DEPENDIENTE', 'SI') else 0,
            'active': 1
        })
    col_map = {'employment_type_code': 'code', 'employment_type_name': 'name', 'generates_contributions': 'generates_contributions', 'active': 'active'}
    insert_many(cursor, 'CAT_EmploymentTypes', mapped, col_map)

    # ============================================
    # 7. CAT_ContributorTypes
    # ============================================
    print("\n7. CAT_ContributorTypes")
    rows = run_mdb('TBcat_TipoCotizante')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Tipo_Cotizante', '')[:20],
            'name': row.get('Tipo_Cotizante', ''),
            'active': 1
        })
    col_map = {'contributor_type_code': 'code', 'contributor_type_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_ContributorTypes', mapped, col_map)

    # ============================================
    # 8. CAT_RiskLevels
    # ============================================
    print("\n8. CAT_RiskLevels")
    rows = run_mdb('TBcat_NivelRiesgo')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Nivel_Riesgo', '')[:20],
            'name': row.get('Nivel_Riesgo', ''),
            'risk_class': row.get('Clase_Riesgo', ''),
            'active': 1
        })
    col_map = {'risk_level_code': 'code', 'risk_level_name': 'name', 'risk_class': 'risk_class', 'active': 'active'}
    insert_many(cursor, 'CAT_RiskLevels', mapped, col_map)

    # ============================================
    # 9. CAT_WorkShifts
    # ============================================
    print("\n9. CAT_WorkShifts")
    rows = run_mdb('TBcat_Jornada')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Jornada', '')[:20],
            'name': row.get('Jornada', ''),
            'active': 1
        })
    col_map = {'work_shift_code': 'code', 'work_shift_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_WorkShifts', mapped, col_map)

    # ============================================
    # 10. CAT_EmployeeStatuses
    # ============================================
    print("\n10. CAT_EmployeeStatuses")
    rows = run_mdb('TBcat_EstadoEmpleado')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Estado_Empleado', '')[:20],
            'name': row.get('Estado_Empleado', ''),
            'active': 1
        })
    col_map = {'employee_status_code': 'code', 'employee_status_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_EmployeeStatuses', mapped, col_map)

    # ============================================
    # 11. CAT_AffiliationStatuses
    # ============================================
    print("\n11. CAT_AffiliationStatuses")
    rows = run_mdb('Tbcat_EstadoAfiliacion')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Estado_Afiliacion', '')[:20],
            'name': row.get('Estado_Afiliacion', ''),
            'active': 1
        })
    col_map = {'affiliation_status_code': 'code', 'affiliation_status_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_AffiliationStatuses', mapped, col_map)

    # ============================================
    # 12. CAT_ContractStatuses (no existe en VBA, valores por defecto)
    # ============================================
    print("\n12. CAT_ContractStatuses")
    statuss_contrato = [
        ('ACTIVO', 'Activo'),
        ('VENCIDO', 'Vencido'),
        ('TERMINADO', 'Terminado'),
        ('SUSPENDIDO', 'Suspendido'),
    ]
    for cod, nom in statuss_contrato:
        cursor.execute(
            "INSERT IGNORE INTO CAT_ContractStatuses (contract_status_code, contract_status_name, active) VALUES (%s, %s, 1)",
            (cod, nom)
        )
    print(f"  {len(statuss_contrato)} filas → CAT_ContractStatuses")

    # Estado HISTORICO para empleados desde novedades
    cursor.execute("SELECT COUNT(*) FROM CAT_EmployeeStatuses WHERE employee_status_code = 'HISTORICO'")
    if cursor.fetchone()[0] == 0:
        cursor.execute("INSERT INTO CAT_EmployeeStatuses (employee_status_code, employee_status_name, active) VALUES ('HISTORICO', 'Historico (migrado desde novedades)', 1)")
        print("  1 filas → CAT_EmployeeStatuses (HISTORICO)")

    # ============================================
    # 13. CAT_WorkCenters (TBcat_Regional)
    # ============================================
    print("\n13. CAT_WorkCenters")
    rows = run_mdb('TBcat_Regional')
    mapped = []
    for row in rows:
        nombre = row.get('Regional', '').strip()
        mapped.append({
            'code': nombre[:20] if nombre else '?',
            'name': nombre,
            'active': 1 if row.get('Activo', '1') == '1' else 0
        })
    col_map = {'work_center_code': 'code', 'work_center_name': 'name', 'active': 'active'}
    insert_many(cursor, 'CAT_WorkCenters', mapped, col_map)

    # ============================================
    # 14. CAT_DIANNomenclatures (TBcat_DireccionDIAN)
    # ============================================
    print("\n14. CAT_DIANNomenclatures")
    rows = run_mdb('TBcat_DireccionDIAN')
    mapped = []
    for row in rows:
        mapped.append({
            'alias': row.get('Alias', ''),
            'abbreviation': row.get('Abreviatura', ''),
            'active': 1 if row.get('Activo', '1') == '1' else 0
        })
    col_map = {'alias': 'alias', 'abbreviation': 'abbreviation', 'active': 'active'}
    insert_many(cursor, 'CAT_DIANNomenclatures', mapped, col_map)

    # ============================================
    # 15. CAT_Companies
    # ============================================
    print("\n15. CAT_Companies")
    rows = run_mdb('TBcat_Empresas')
    mapped = []
    for row in rows:
        mapped.append({
            'nit': f"VBA_{row.get('Id', '0')}",
            'company_name': row.get('Nombre_Empresa', ''),
            'active': 1
        })
    col_map = {'nit': 'nit', 'company_name': 'company_name', 'active': 'active'}
    insert_many(cursor, 'CAT_Companies', mapped, col_map)

    # ============================================
    # 16. CAT_Banks
    # ============================================
    print("\n16. CAT_Banks")
    rows = run_mdb('TBcat_Bancos')
    mapped = []
    for row in rows:
        mapped.append({
            'codigo_banco': row.get('Codigo_Banco', '').strip(),
            'nombre_banco': row.get('Nombre_Banco', ''),
            'active': 1 if row.get('Activo', '1') == '1' else 0
        })
    col_map = {'bank_code': 'codigo_banco', 'bank_name': 'nombre_banco', 'active': 'active'}
    insert_many(cursor, 'CAT_Banks', mapped, col_map)

    # ============================================
    # 17. CAT_Entities (EPS, AFP, ARL, CCF, CS unificadas)
    # ============================================
    entidades_map = {
        'TBCat_EPS': ('EPS', 'Entidad_Salud'),
        'TBcat_AFP': ('AFP', 'Entidad_Pension'),
        'TBcat_ARL': ('ARL', 'Entidad_Riesgos'),
        'TBcat_CCF': ('CCF', 'Entidad_Caja_Compensacion'),
        'TBcat_CS': ('CESANTIAS', 'Entidad_Cesantias'),
    }

    print("\n17. CAT_Entities")
    for vba_table, (tipo, col_name) in entidades_map.items():
        rows = run_mdb(vba_table)
        mapped = []
        for row in rows:
            mapped.append({
                'entity_type': tipo,
                'entity_code': row.get(col_name, '')[:20],
                'entity_name': row.get(col_name, ''),
                'active': 1 if row.get('Activo', '1') == '1' else 0
            })
        col_map = {'entity_type': 'entity_type', 'entity_code': 'entity_code',
                   'entity_name': 'entity_name', 'active': 'active'}
        insert_many(cursor, 'CAT_Entities', mapped, col_map)

    # Entidades adicionales desde BD_Empleados (nombres VBA no catalogados)
    print("   (entidades adicionales desde BD_Empleados)")
    extra_entidades = [
        ('ARL', 'SVS', 'SEGUROS DE VIDA SURA'),
        ('CCF', 'COMFACAUCA_', 'CAJA DE COMPENSACION FLIAR DEL CAUCA - COMFACAUCA'),
        ('CCF', 'COMFANAR_', 'CAJA DE COMPENSACION FAMILIAR DE NARIÑO'),
        ('CCF', 'COMPHUILA_', 'CAJA DE COMPENSACION FAMILIAR DE HUILA'),
        ('CCF', 'COMPUTUMAYO', 'CAJA DE COMPENSACION FAMILIAR DE PUTUMAYO'),
        ('AFP', 'PORVENIRPYC', 'PORVENIR PENSIONES Y CESANTIAS'),
        ('CESANTIAS', 'PORVENIRPYC', 'PORVENIR PENSIONES Y CESANTIAS'),
        ('CESANTIAS', 'PROTECCIONP', 'PENSIONES Y CESANTIAS PROTECCION'),
        ('CESANTIAS', 'COLFONDOSPC', 'COLFONDOS PENSIONES Y CESANTIAS'),
        ('EPS', 'E.P.S SANITAS', 'E.P.S SANITAS S.A'),
        ('EPS', 'SOS COMPLETO', 'SERVICIO OCCIDENTAL DE SALUD SOS'),
        ('EPS', 'AIC COMPLETO', 'ASOCIACION INDIGENA DEL CAUCA'),
        ('CCF', 'SINCCF', 'SINCCF'),
        ('AFP', 'SINFP', 'SINFP'),
        ('CESANTIAS', 'SINFP', 'SINFP'),
        ('AFP', 'PROTECCION PYC', 'PENSIONES Y CESANTIAS PROTECCION'),
    ]
    for tipo, cod, nom in extra_entidades:
        cursor.execute("SELECT COUNT(*) FROM CAT_Entities WHERE entity_type=%s AND entity_code=%s", (tipo, cod))
        if cursor.fetchone()[0] == 0:
            cursor.execute("INSERT INTO CAT_Entities (entity_type, entity_code, entity_name, active) VALUES (%s,%s,%s,1)", (tipo, cod, nom))
    print(f"  {len(extra_entidades)} entidades adicionales registradas")

    # ============================================
    # 18. CAT_RiskClassifications
    # ============================================
    print("\n18. CAT_RiskClassifications")
    rows = run_mdb('TBcat_CIIUClaseRiesgos')
    mapped = []
    for row in rows:
        mapped.append({
            'risk_class': row.get('Clase_Riesgo', ''),
            'ciiu_code': row.get('Codigo_CIIU', ''),
            'additional_digits': row.get('Digitos_Adicionales', ''),
            'economic_activity': row.get('Actividad_Economica', ''),
            'active': 1
        })
    col_map = {'risk_class': 'risk_class', 'ciiu_code': 'ciiu_code',
               'additional_digits': 'additional_digits', 'economic_activity': 'economic_activity', 'active': 'active'}
    insert_many(cursor, 'CAT_RiskClassifications', mapped, col_map)

    # ============================================
    # 19. CAT_NoveltyTypes
    # ============================================
    print("\n19. CAT_NoveltyTypes")
    rows = run_mdb('TBcat_TipNovedad')
    mapped = []
    for row in rows:
        mapped.append({
            'novelty_code': row.get('Codigo_Novedad', ''),
            'sequence_number': f"CON-{row.get('Codigo_Novedad', '??')}",
            'module': None,
            'novelty_name': row.get('Tipo_Novedad', ''),
            'active': 1
        })
    col_map = {'novelty_code': 'novelty_code', 'sequence_number': 'sequence_number',
               'module': 'module', 'novelty_name': 'novelty_name', 'active': 'active'}
    insert_many(cursor, 'CAT_NoveltyTypes', mapped, col_map)

    # ============================================
    # 20. CAT_Diagnoses
    # ============================================
    print("\n20. CAT_Diagnoses")
    rows = run_mdb('TBcat_DiagnosticosINC')
    mapped = []
    for row in rows:
        mapped.append({
            'diagnosis_code': row.get('Codigo_Diagnostico', '').strip(),
            'diagnosis_name': row.get('Nombre_Diagnostico', ''),
            'diagnosis_group': row.get('Descripcion', ''),
            'active': 1
        })
    col_map = {'diagnosis_code': 'diagnosis_code', 'diagnosis_name': 'diagnosis_name',
               'diagnosis_group': 'diagnosis_group', 'active': 'active'}
    insert_many(cursor, 'CAT_Diagnoses', mapped, col_map)

    # ============================================
    # 21. CAT_DocumentCategories
    # ============================================
    print("\n21. CAT_DocumentCategories")
    rows = run_mdb('TBcat_CategoriaDocumentos')
    mapped = []
    seen_codigos = set()
    for row in rows:
        codigo = row.get('Categoria_Documento', '')[:20]
        # Make unique if duplicate
        if codigo in seen_codigos:
            suffix = 2
            while f"{codigo}_{suffix}" in seen_codigos:
                suffix += 1
            codigo = f"{codigo}_{suffix}"
        seen_codigos.add(codigo)

        tipo_nov = row.get('Tipo_Novedad', '').strip()
        # Buscar id_tipo_novedad si existe
        nov_id = None
        if tipo_nov:
            cursor.execute(
                "SELECT id_novelty_type FROM CAT_NoveltyTypes WHERE novelty_name LIKE %s LIMIT 1",
                (f"%{tipo_nov}%",)
            )
            r = cursor.fetchone()
            if r:
                nov_id = r[0]

        mapped.append({
            'code': codigo,
            'name': row.get('Categoria_Documento', ''),
            'id_novelty_type': nov_id,
            'active': 1
        })
    col_map = {'document_category_code': 'code', 'document_category_name': 'name', 'id_novelty_type': 'id_novelty_type', 'active': 'active'}
    insert_many(cursor, 'CAT_DocumentCategories', mapped, col_map)

    # ============================================
    # 22. CAT_ReportTypes
    # ============================================
    print("\n22. CAT_ReportTypes")
    rows = run_mdb('TBcat_TipoReporte')
    mapped = []
    for row in rows:
        mapped.append({
            'code': row.get('Reporte', '')[:30],
            'module': row.get('Modulo', ''),
            'name': row.get('Reporte', ''),
            'where_sql': row.get('Where_SQL', ''),
            'active': 1 if row.get('Activo', '1') == '1' else 0
        })
    col_map = {'report_type_code': 'code', 'module': 'module', 'report_type_name': 'name',
               'where_sql': 'where_sql', 'active': 'active'}
    insert_many(cursor, 'CAT_ReportTypes', mapped, col_map)

    # ============================================
    # 23. CAT_SelectionFormTypes + ESTADO_FICHA
    # ============================================
    print("\n23. CAT_SelectionFormTypes + ESTADO_FICHA")
    tipos_ficha = [
        ('INICIAL', 'Ficha de seleccion inicial'),
        ('PROMOCION', 'Ficha de promocion interna'),
        ('TRASLADO', 'Ficha de traslado de sede/area'),
    ]
    for cod, nom in tipos_ficha:
        cursor.execute("SELECT COUNT(*) FROM CAT_SelectionFormTypes WHERE selection_form_type_code=%s", (cod,))
        if cursor.fetchone()[0] == 0:
            cursor.execute("INSERT INTO CAT_SelectionFormTypes (selection_form_type_code, selection_form_type_name, active) VALUES (%s,%s,1)", (cod, nom))
    print(f"  {len(tipos_ficha)} tipos registrados")

    # Estados de ficha en CAT_Catalogs
    statuss_ficha = [
        ('PENDIENTE', 'Pendiente'),
        ('EN PROCESO', 'En proceso'),
        ('COMPLETO', 'Completo'),
        ('RECHAZADO', 'Rechazado'),
    ]
    for cod, desc in statuss_ficha:
        cursor.execute("SELECT COUNT(*) FROM CAT_Catalogs WHERE catalog_type='ESTADO_FICHA' AND catalog_code=%s", (cod,))
        if cursor.fetchone()[0] == 0:
            cursor.execute("INSERT INTO CAT_Catalogs (catalog_type, catalog_code, catalog_description, active) VALUES ('ESTADO_FICHA', %s, %s, 1)", (cod, desc))
    print(f"  {len(statuss_ficha)} statuss de ficha registrados")

    conn.commit()
    cursor.close()
    conn.close()
    print("\n✅ Migración nivel 0 completada.")

if __name__ == '__main__':
    main()
