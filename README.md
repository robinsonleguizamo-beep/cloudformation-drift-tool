# CloudFormation Drift Detection Tool

Herramienta para detectar drift en stacks de AWS CloudFormation de forma masiva, multi-cuenta y multi-región. Genera reportes en Excel con el estado de cada stack y los detalles de los recursos que han sido modificados fuera de CloudFormation.

## Características

- **Multi-cuenta**: Procesa múltiples cuentas AWS usando perfiles configurados en `~/.aws/config`
- **Multi-región**: Analiza stacks en `us-east-1` y `us-west-2`
- **Tolerante a fallos**: Sistema de checkpoint que permite reanudar la ejecución si se interrumpe o falla
- **Reportes por proyecto**: Agrupa cuentas por proyecto y genera reportes individuales y consolidados
- **Reportes por cuenta**: Genera un checkpoint Excel por cada cuenta procesada
- **Detección de drift real**: Ejecuta `DetectStackDrift` en cada stack (no solo consulta el último estado conocido)

## Requisitos

- Python 3.9+
- AWS CLI configurado con perfiles SSO o credenciales en `~/.aws/config`
- Tokens SSO activos para las cuentas a analizar

### Dependencias Python

```
boto3>=1.34.0
pandas>=2.0.0
openpyxl>=3.1.0
```

## Instalación

```bash
# Crear entorno virtual
python3 -m venv venv
source venv/bin/activate

# Instalar dependencias
pip install -r requirements.txt
```

## Configuración

### profiles_file.txt

Crear el archivo `profiles_file.txt` con un perfil AWS por línea. Los nombres deben coincidir con los perfiles en `~/.aws/config`. Las líneas vacías y las que empiezan con `#` se ignoran.

```text
# Proyecto Antifraude
Antifraude_P2P_Servicios_Cert
Antifraude_P2P_Servicios_CICD
Antifraude_P2P_Servicios_Test

# Proyecto QR
QR_Servicios_Cert
QR_Servicios_CICD
QR_Servicios_Test
```

### Convención de nombres de perfiles

El script agrupa los perfiles por proyecto basándose en sufijos de ambiente:

| Sufijo | Ambiente |
|--------|----------|
| `_Cert` | Certificación |
| `_Test` | Testing |
| `_CICD` | CI/CD |
| `_Dev` | Desarrollo |
| `_Desarrollo` | Desarrollo |
| `_APP` | Aplicación/Producción |
| `_Monit` | Monitoreo |
| `_SANDBOX` | Sandbox |
| `_QA` | QA |

Ejemplo: `QR_Servicios_Cert` → Proyecto: `QR_Servicios`, Ambiente: `Cert`

### Parámetros configurables

En la cabecera del script se pueden modificar:

| Variable | Valor por defecto | Descripción |
|----------|-------------------|-------------|
| `REGIONS` | `["us-east-1", "us-west-2"]` | Regiones AWS a analizar |
| `MAX_WAIT_TIME` | `300` (5 min) | Timeout por stack para drift detection |
| `CHECKPOINT_INTERVAL` | `5` | Guardar checkpoint cada N stacks |

## Uso

### Ejecución principal

```bash
source venv/bin/activate
python CloudFormationDrift.py
```

O con los scripts de ejecución:

```bash
# macOS/Linux
./run.sh

# Windows
run.bat
```

### Reanudación automática

Si el script falla o se interrumpe (Ctrl+C, error de red, token expirado), el progreso se guarda automáticamente. Al ejecutar nuevamente, continúa desde donde quedó:

```
🔄 REANUDANDO EJECUCIÓN - 150 stacks ya procesados
   Datos en inventario: 150 summaries, 42 details
```

Los stacks ya procesados se saltan con el indicador ⏭️.

### Consolidar reportes

Para generar un Excel consolidado con todos los perfiles procesados:

```bash
python consolidar_perfiles.py
```

Genera `drift_consolidado_perfiles.xlsx` con las hojas:
- **ESTADISTICAS**: Resumen ejecutivo general
- **RESUMEN**: Totales por perfil en el orden de `profiles_file.txt`
- **DriftSummary**: Todos los stacks con su estado de drift
- **DriftDetails**: Recursos individuales con diferencias detectadas
- **SOLO_DRIFTED**: Solo los stacks que tienen drift

## Archivos generados

| Archivo | Descripción |
|---------|-------------|
| `cloudformation_drift_report.xlsx` | Reporte final consolidado (generado al completar todos los perfiles) |
| `drift_{Proyecto}.xlsx` | Reporte por proyecto (todos sus ambientes) |
| `drift_{Perfil}_checkpoint.xlsx` | Checkpoint por cuenta individual |
| `drift_consolidado_perfiles.xlsx` | Consolidado generado por `consolidar_perfiles.py` |
| `drift_checkpoint.json` | Estado de progreso para reanudación |
| `drift_execution.log` | Log de ejecución con timestamps |
| `cloudformation_drift_report_interrupted.xlsx` | Reporte parcial guardado en caso de error |

## Estructura del reporte Excel

### Hoja RESUMEN

| Columna | Descripción |
|---------|-------------|
| AccountAlias | Nombre del perfil/cuenta |
| AccountId | ID de la cuenta AWS |
| TotalStacks | Total de stacks analizados |
| InSync | Stacks sin cambios (estado esperado) |
| Drifted | Stacks con diferencias detectadas |
| NotChecked | Stacks que no se pudieron verificar |
| Errors | Stacks con error o timeout |
| TotalDriftedResources | Total de recursos con drift |

### Hoja DriftSummary

| Columna | Descripción |
|---------|-------------|
| AccountAlias | Nombre del perfil |
| AccountId | ID de la cuenta AWS |
| Region | Región del stack |
| StackName | Nombre del stack |
| DriftStatus | `IN_SYNC`, `DRIFTED`, `NOT_CHECKED`, `ERROR`, `TIMEOUT` |
| DriftedResourcesCount | Cantidad de recursos con drift |
| DetectionTime | Fecha/hora de la detección |
| Error | Mensaje de error (si aplica) |

### Hoja DriftDetails

| Columna | Descripción |
|---------|-------------|
| AccountAlias | Nombre del perfil |
| Region | Región |
| StackName | Stack al que pertenece |
| ResourceType | Tipo de recurso AWS (ej: `AWS::Lambda::Function`) |
| LogicalResourceId | ID lógico en el template |
| PhysicalResourceId | ID físico del recurso |
| DriftStatus | `MODIFIED` o `DELETED` |
| PropertyDifferences | Detalle de las propiedades que cambiaron |

## Sistema de checkpoint

El script implementa persistencia en múltiples niveles:

1. **Cada 5 stacks**: Guarda `drift_checkpoint.json` y el checkpoint Excel de la cuenta
2. **Después de cada cuenta**: Guarda el progreso completo
3. **En caso de error**: Guarda todo lo recolectado hasta el momento
4. **Ctrl+C**: Captura la interrupción y guarda antes de salir

El checkpoint **no se borra** si hay perfiles que fallaron por autenticación, permitiendo reanudar después de renovar tokens SSO.

### Limpiar checkpoint manualmente

Si necesitas forzar una ejecución desde cero:

```bash
rm drift_checkpoint.json
```

## Troubleshooting

### Token SSO expirado

```
[ERROR] No se pudo obtener identidad STS (posible token SSO vencido)
```

Renueva los tokens con:
```bash
aws sso login --profile <nombre_perfil>
```

### Timeout en drift detection

Algunos stacks grandes pueden tardar más de 5 minutos. Ajusta `MAX_WAIT_TIME` si es necesario.

### El script no encuentra el checkpoint al reanudar

Asegúrate de ejecutar el script desde el mismo directorio donde se generó el checkpoint, o confía en que el script cambia automáticamente al directorio donde está el archivo `.py`.

## Permisos AWS requeridos

El rol/usuario debe tener permisos de:

```json
{
  "Effect": "Allow",
  "Action": [
    "cloudformation:ListStacks",
    "cloudformation:DetectStackDrift",
    "cloudformation:DescribeStackDriftDetectionStatus",
    "cloudformation:DescribeStackResourceDrifts",
    "sts:GetCallerIdentity"
  ],
  "Resource": "*"
}
```
