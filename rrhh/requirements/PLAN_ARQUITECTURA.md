# Plan de Arquitectura — Backend RRHH

## Stack
- Backend: Laravel + Eloquent ORM + MySQL 8.0
- Documentacion API: Swagger (L5-Swagger / Scribe)

---

## Estructura del proyecto

```
rrhh-api/
├── app/
│   ├── Http/
│   │   ├── Controllers/       # Controladores por modulo
│   │   ├── Requests/          # Form Request validation
│   │   └── Middleware/        # Auth, roles, logs
│   ├── Models/                # Eloquent models
│   ├── Services/              # Logica de negocio
│   └── Providers/             # Service providers
├── config/                    # DB, JWT, AWS, app
├── database/
│   ├── migrations/            # Migraciones versionadas
│   └── seeders/               # Datos iniciales
├── routes/
│   └── api.php                # Rutas API
├── tests/
│   ├── Unit/
│   └── Feature/
├── composer.json
└── artisan
```

### Patron por modulo
```
app/Http/Controllers/{Modulo}Controller.php    # Controlador REST
app/Http/Requests/{Modulo}Request.php           # Form Request validacion
app/Services/{Modulo}Service.php                # Logica de negocio
app/Models/{Modulo}.php                         # Modelo Eloquent
database/migrations/xxxx_create_{modulo}_table.php  # Migracion
```

---

## Fase 1: Fundacion + Catalogos + Empleados

### Tasks (orden de implementacion)

#### Task 1.1: Proyecto Laravel base
```bash
composer create-project laravel/laravel rrhh-api
cd rrhh-api
composer require laravel/sanctum spatie/laravel-permission league/flysystem-aws-s3-v3
```

**Archivos a crear/modificar:**
- `.env` — configurar conexion MySQL, JWT, AWS
- `app/Providers/AppServiceProvider.php` — registros globales
- `config/cors.php` — orígenes permitidos
- `routes/api.php` — agrupar rutas API

**Criterio de exito:** `php artisan serve` levanta sin errores, `GET /api/health` responde OK

#### Task 1.2: Base / Traits comunes
Crear estructura base:
| Archivo | Contenido |
|---------|-----------|
| `app/Traits/PaginationTrait.php` | Paginacion, filtros, ordenamiento generico |
| `app/Traits/ApiResponseTrait.php` | Respuestas consistentes `{ data, meta, success, message }` |
| `app/Exceptions/Handler.php` | Manejo global de excepciones con formato JSON |

#### Task 1.3: Migraciones + Modelos Eloquent
Generar desde BD:
```bash
php artisan make:migration create_cat_paises_table
php artisan make:migration create_cat_departamentos_table
# ... repetir para 33 catalogos + modulos funcionales
```

**Modelos generados manualmente:**
| Archivo | Tabla |
|---------|-------|
| `app/Models/CatPais.php` | CAT_Paises |
| `app/Models/CatDepartamento.php` | CAT_Departamentos |
| `app/Models/CatCiudad.php` | CAT_Ciudades |
| `app/Models/CatBarrio.php` | CAT_Barrios |
| `app/Models/CatVereda.php` | CAT_Veredas |
| `app/Models/CatTerritorio.php` | CAT_Territorios |
| `app/Models/CatArea.php` | CAT_Areas |
| `app/Models/CatCentroCosto.php` | CAT_CentrosCostos |
| `app/Models/CatCargo.php` | CAT_Cargos |
| `app/Models/CatEmpresa.php` | CAT_Empresas |
| `app/Models/CatEntidad.php` | CAT_Entidades |
| `app/Models/CatBanco.php` | CAT_Bancos |
| `app/Models/CatDiagnostico.php` | CAT_Diagnosticos |
| `app/Models/CatCiiuClaseRiesgo.php` | CAT_CiiuClaseRiesgos |
| `app/Models/CatTipoNovedad.php` | CAT_TiposNovedad |
| `app/Models/CatPeriodo.php` | CAT_Periodos |
| `app/Models/CatTipoContrato.php` | CAT_TipoContrato |
| `app/Models/CatFormaPago.php` | CAT_FormasPago |
| `app/Models/CatTipoSalario.php` | CAT_TiposSalario |
| `app/Models/CatTipoVinculacion.php` | CAT_TiposVinculacion |
| `app/Models/CatTipoCotizante.php` | CAT_TiposCotizante |
| `app/Models/CatNivelRiesgo.php` | CAT_NivelesRiesgo |
| `app/Models/CatJornada.php` | CAT_Jornadas |
| `app/Models/CatCentroTrabajo.php` | CAT_CentrosTrabajo |
| `app/Models/CatEstadoEmpleado.php` | CAT_EstadosEmpleado |
| `app/Models/CatEstadoContrato.php` | CAT_EstadosContrato |
| `app/Models/CatEstadoAfiliacion.php` | CAT_EstadosAfiliacion |
| `app/Models/CatNomenclaturaDian.php` | CAT_NomenclaturaDIAN |
| `app/Models/CatCategoriaDocumento.php` | CAT_CategoriasDocumento |
| `app/Models/CatTipoReporte.php` | CAT_TipoReporte |
| `app/Models/CatTipoFichaSeleccion.php` | CAT_TiposFichaSeleccion |
| `app/Models/CatEstructuraCarpeta.php` | CAT_EstructuraCarpetas |
| `app/Models/CatEstructuraFichaSeleccion.php` | CAT_EstructuraFichaSeleccion |
| `app/Models/CatCatalogo.php` | CAT_Catalogos |

**Post-procesamiento:** Agregar `$fillable`, `$casts`, relaciones `belongsTo()`/`hasMany()`, y scopes para `activo`.

#### Task 1.4: Modulo Catalogos (CRUD generico)
Crear Controller + Service + Request por catalogo en `app/`:

**Sub-tasks para CADA uno de los 33 catalogos:**
```
Task 1.4.1: GET /api/paises (listar paginado)
Task 1.4.2: GET /api/paises/:id (obtener por ID)
Task 1.4.3: POST /api/paises (crear)
Task 1.4.4: PUT /api/paises/:id (actualizar)
Task 1.4.5: DELETE /api/paises/:id (eliminar logico)

Task 1.4.6 al 1.4.10: Departamentos (GET/POST/PUT/DELETE)
Task 1.4.11 al 1.4.15: Ciudades
... (repetir para los 33 catalogos)
```

**Form Requests requeridos por catalogo:**
```bash
php artisan make:request StorePaisRequest
php artisan make:request UpdatePaisRequest
```
```php
// app/Http/Requests/StorePaisRequest.php
public function rules(): array
{
    return [
        'codigo_pais' => 'required|string|max:5|unique:cat_paises,codigo_pais',
        'nombre_pais' => 'required|string|max:80',
        'activo'      => 'boolean',
    ];
}
```

**Criterio de exito:** POST/GET/PUT/DELETE funcional para 3 catalogos en Swagger.

#### Task 1.5: Modelos Eloquent Empleados
Crear migraciones y modelos para:
| Modelo | Tabla | Relaciones |
|---------|-------|------------|
| `app/Models/Empleado.php` | EMP_Empleados | → Catalogo (tipo_doc, genero, estado_civil, tipo_sangre, nivel_educativo, tipo_cuenta), → FormaPago, → Banco, → Entidad (eps, afp, arl, ccf, cesantias), → EstadoEmpleado, → Periodo |
| `app/Models/DatosContacto.php` | EMP_DatosContacto | → Empleado (1:1 UNIQUE), → Ciudad |
| `app/Models/DatosFisicos.php` | EMP_DatosFisicos | → Empleado (1:1 UNIQUE) |

#### Task 1.6: Modulo Empleados CRUD
Crear `app/Http/Controllers/EmpleadoController.php` + `app/Services/EmpleadoService.php` con endpoints:

```
Task 1.6.1: POST /api/empleados (crear con transaccion: empleado + contacto + fisicos)
Task 1.6.2: GET /api/empleados (listar paginado con filtros: estado, empresa, cargo)
Task 1.6.3: GET /api/empleados/buscar?q= (autocomplete por doc/nombre)
Task 1.6.4: GET /api/empleados/:id (con relaciones)
Task 1.6.5: PUT /api/empleados/:id (actualizar)
Task 1.6.6: DELETE /api/empleados/:id (soft delete)
Task 1.6.7: GET /api/empleados/:id/contratos
Task 1.6.8: GET /api/empleados/:id/novedades
Task 1.6.9: GET /api/empleados/:id/documentos
```

**Reglas de negocio (implementar en service):**
- `numero_doc` unico por tipo_doc (1.6.1)
- Cedula: 8-10 digitos si tipo=CEDULA_CIUDADANIA (1.6.1)
- Fecha_expedicion >= fecha_nacimiento (1.6.1)
- Transaccion: si falla contacto, no crear empleado (1.6.1)
- Soft delete: activo=false (1.6.6)

#### Task 1.7: Tests PHPUnit
| Sub-task | Test |
|----------|------|
| 1.7.1 | Unit: Catalogos service (CRUD basico) |
| 1.7.2 | Unit: Empleados service (reglas de negocio) |
| 1.7.3 | Feature: CRUD paises via API |
| 1.7.4 | Feature: creacion empleado completo con validaciones |

---
