#!/usr/bin/env python3
"""Script maestro: ejecuta migración completa de un solo golpe"""
import subprocess, sys, os

SCRIPTS_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = [
    "migrar_nivel0.py",
    "migrar_nivel1_2_3.py",
    "migrar_nivel4_empleados.py",
    "migrar_nivel5_6_7.py",
]

def main():
    for script in SCRIPTS:
        path = os.path.join(SCRIPTS_DIR, script)
        print(f"\n{'='*60}")
        print(f"  Ejecutando: {script}")
        print(f"{'='*60}")

        result = subprocess.run(
            [sys.executable, path],
            capture_output=True, text=True
        )

        # Print stdout
        for line in result.stdout.split('\n'):
            if line.strip():
                print(f"  {line}")

        # Print stderr only if error
        if result.returncode != 0:
            print(f"\n  ❌ ERROR en {script} (código {result.returncode})")
            for line in result.stderr.split('\n'):
                if line.strip():
                    print(f"  ERR: {line}")
            sys.exit(1)

        print(f"  ✅ {script} completado")

    # Verification
    print(f"\n{'='*60}")
    print("  VERIFICACIÓN FINAL")
    print(f"{'='*60}")
    import mysql.connector
    try:
        conn = mysql.connector.connect(
            host='127.0.0.1', port=3306, user='root',
            password='@Ap200905', database='intranetdb'
        )
        cursor = conn.cursor()
        checks = [
            "EMP_Employees", "EMP_Contracts", "EMP_ContactData",
            "EMP_PhysicalData", "EMP_Documents", "NOV_Entries",
            "NOV_Vacations", "NOV_Leaves", "NOV_Suspensions",
            "NOV_Disabilities", "NOV_Terminations", "NOV_DisabilityAmortizations",
            "NOV_VacationAmortizations", "NOV_TerminationAmortizations",
            "EMP_SelectionForms", "EMP_FormDocuments", "CAT_SelectionFormStructures"
        ]
        for t in checks:
            cursor.execute(f"SELECT COUNT(*) FROM {t}")
            print(f"  {t}: {cursor.fetchone()[0]}")
        cursor.execute("SELECT es.employee_status_code, COUNT(*) FROM EMP_Employees e JOIN CAT_EmployeeStatuses es ON es.id_employee_status=e.id_employee_status GROUP BY es.employee_status_code")
        for c, n in cursor:
            print(f"  Estado {c}: {n}")
        cursor.close()
        conn.close()
    except Exception as e:
        print(f"  Error en verificación: {e}")

    print(f"\n✅ Migración completa exitosa.")

if __name__ == '__main__':
    main()
