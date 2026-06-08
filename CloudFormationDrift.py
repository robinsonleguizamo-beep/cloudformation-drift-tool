import os
import sys
import time
import json
from pathlib import Path
from datetime import datetime

import boto3
from botocore.exceptions import ClientError, ProfileNotFound, TokenRetrievalError
import pandas as pd


# Archivo con la lista de perfiles (uno por línea, se ignoran líneas con #)
PROFILES_FILE = "profiles_file.txt"

# Regiones a consultar
REGIONS = ["us-east-1", "us-west-2"]

OUTPUT_FILE = "cloudformation_drift_report.xlsx"
CHECKPOINT_FILE = "drift_checkpoint.json"
LOG_FILE = "drift_execution.log"

# Tiempo máximo de espera por stack (en segundos)
MAX_WAIT_TIME = 300  # 5 minutos

# Guardar checkpoint cada X stacks
CHECKPOINT_INTERVAL = 5

# Asegurar que el directorio de trabajo sea donde está el script
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(SCRIPT_DIR)


def log_message(message):
    """Escribe mensaje en log y en consola."""
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log_line = f"[{timestamp}] {message}"
    print(message)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(log_line + "\n")


def load_checkpoint():
    """Carga el checkpoint si existe."""
    if os.path.exists(CHECKPOINT_FILE):
        try:
            with open(CHECKPOINT_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                # Convertir processed_stacks a set para búsquedas O(1)
                if isinstance(data.get("processed_stacks"), list):
                    data["processed_stacks"] = set(data["processed_stacks"])
                return data
        except Exception as e:
            log_message(f"[WARN] No se pudo cargar checkpoint: {e}")
    return {"processed_stacks": set(), "inventory": {"DriftSummary": [], "DriftDetails": []}}


def save_checkpoint(checkpoint_data):
    """Guarda el checkpoint actual."""
    try:
        # Convertir set a lista para serialización JSON
        data_to_save = checkpoint_data.copy()
        if isinstance(data_to_save.get("processed_stacks"), set):
            data_to_save["processed_stacks"] = list(data_to_save["processed_stacks"])
        with open(CHECKPOINT_FILE, "w", encoding="utf-8") as f:
            json.dump(data_to_save, f, indent=2, default=str)
    except Exception as e:
        log_message(f"[WARN] No se pudo guardar checkpoint: {e}")


def save_project_report(project_name, project_inventory):
    """Guarda un reporte consolidado por proyecto (todos los ambientes)."""
    try:
        project_file = f"drift_{project_name}.xlsx"
        
        df_summary = pd.DataFrame(project_inventory["DriftSummary"])
        df_details = pd.DataFrame(project_inventory["DriftDetails"])
        
        if not df_summary.empty:
            df_summary = df_summary.astype(str)
        if not df_details.empty:
            df_details = df_details.astype(str)
        
        # Crear resumen por ambiente dentro del proyecto
        resumen_rows = []
        if not df_summary.empty:
            for account in df_summary['AccountAlias'].unique():
                df_account = df_summary[df_summary['AccountAlias'] == account]
                environment = get_environment(account)
                
                resumen_rows.append({
                    "Proyecto": project_name,
                    "Ambiente": environment,
                    "AccountAlias": account,
                    "AccountId": df_account['AccountId'].iloc[0] if not df_account.empty else '',
                    "TotalStacks": len(df_account),
                    "InSync": len(df_account[df_account['DriftStatus'] == 'IN_SYNC']),
                    "Drifted": len(df_account[df_account['DriftStatus'] == 'DRIFTED']),
                    "NotChecked": len(df_account[df_account['DriftStatus'] == 'NOT_CHECKED']),
                    "Errors": len(df_account[df_account['DriftStatus'].isin(['ERROR', 'TIMEOUT'])]),
                })
        
        df_resumen = pd.DataFrame(resumen_rows)
        if not df_resumen.empty:
            df_resumen = df_resumen.astype(str)
        
        with pd.ExcelWriter(project_file, engine="openpyxl") as writer:
            df_resumen.to_excel(writer, sheet_name="RESUMEN", index=False)
            df_summary.to_excel(writer, sheet_name="DriftSummary", index=False)
            df_details.to_excel(writer, sheet_name="DriftDetails", index=False)
        
        log_message(f"  ✓ Reporte de proyecto guardado: {project_file}")
        
    except Exception as e:
        log_message(f"[WARN] No se pudo guardar reporte de proyecto {project_name}: {e}")


def save_account_checkpoint(account_alias, account_inventory, total_processed):
    """Guarda un checkpoint por cuenta."""
    try:
        checkpoint_file = f"drift_{account_alias}_checkpoint.xlsx"
        
        df_summary = pd.DataFrame(account_inventory["DriftSummary"])
        df_details = pd.DataFrame(account_inventory["DriftDetails"])
        
        if not df_summary.empty:
            df_summary = df_summary.astype(str)
        if not df_details.empty:
            df_details = df_details.astype(str)
        
        with pd.ExcelWriter(checkpoint_file, engine="openpyxl") as writer:
            df_summary.to_excel(writer, sheet_name="DriftSummary", index=False)
            df_details.to_excel(writer, sheet_name="DriftDetails", index=False)
        
        log_message(f"  ✓ Checkpoint de cuenta guardado: {checkpoint_file}")
    except Exception as e:
        log_message(f"[WARN] No se pudo guardar checkpoint de cuenta: {e}")


def save_account_report(account_alias, account_inventory):
    """Guarda un reporte individual por cuenta."""
    try:
        account_file = f"drift_{account_alias}.xlsx"
        
        df_summary = pd.DataFrame(account_inventory["DriftSummary"])
        df_details = pd.DataFrame(account_inventory["DriftDetails"])
        
        if not df_summary.empty:
            df_summary = df_summary.astype(str)
        if not df_details.empty:
            df_details = df_details.astype(str)
        
        # Crear resumen para esta cuenta
        resumen_data = {
            "AccountAlias": account_alias,
            "TotalStacks": len(df_summary),
            "InSync": len(df_summary[df_summary['DriftStatus'] == 'IN_SYNC']) if not df_summary.empty else 0,
            "Drifted": len(df_summary[df_summary['DriftStatus'] == 'DRIFTED']) if not df_summary.empty else 0,
            "NotChecked": len(df_summary[df_summary['DriftStatus'] == 'NOT_CHECKED']) if not df_summary.empty else 0,
            "Errors": len(df_summary[df_summary['DriftStatus'].isin(['ERROR', 'TIMEOUT'])]) if not df_summary.empty else 0,
            "TotalDriftedResources": len(df_details),
        }
        
        df_resumen = pd.DataFrame([resumen_data])
        df_resumen = df_resumen.astype(str)
        
        with pd.ExcelWriter(account_file, engine="openpyxl") as writer:
            df_resumen.to_excel(writer, sheet_name="RESUMEN", index=False)
            df_summary.to_excel(writer, sheet_name="DriftSummary", index=False)
            df_details.to_excel(writer, sheet_name="DriftDetails", index=False)
        
        log_message(f"  ✓ Reporte guardado: {account_file}")
        
    except Exception as e:
        log_message(f"[WARN] No se pudo guardar reporte de cuenta {account_alias}: {e}")


def save_partial_excel(inventory, suffix="partial"):
    """Guarda un Excel parcial con los datos actuales."""
    try:
        partial_file = OUTPUT_FILE.replace(".xlsx", f"_{suffix}.xlsx")
        
        df_summary = pd.DataFrame(inventory["DriftSummary"])
        df_details = pd.DataFrame(inventory["DriftDetails"])
        
        if not df_summary.empty:
            df_summary = df_summary.astype(str)
        if not df_details.empty:
            df_details = df_details.astype(str)
        
        with pd.ExcelWriter(partial_file, engine="openpyxl") as writer:
            df_summary.to_excel(writer, sheet_name="DriftSummary", index=False)
            df_details.to_excel(writer, sheet_name="DriftDetails", index=False)
        
        log_message(f"  ✓ Checkpoint guardado: {partial_file}")
    except Exception as e:
        log_message(f"[WARN] No se pudo guardar Excel parcial: {e}")


def extract_project_name(profile_name):
    """
    Extrae el nombre del proyecto removiendo los sufijos de ambiente.
    Ejemplo: 'Antifraude_P2P_Servicios_Cert' -> 'Antifraude_P2P_Servicios'
    """
    suffixes = ['_Test', '_CICD', '_Cert', '_Dev', '_Desarrollo', '_APP', '_Monit', '_SANDBOX', '_QA']
    project_name = profile_name
    
    for suffix in suffixes:
        if project_name.endswith(suffix):
            project_name = project_name[:-len(suffix)]
            break
    
    return project_name


def get_environment(profile_name):
    """
    Extrae el ambiente del nombre del perfil.
    Ejemplo: 'Antifraude_P2P_Servicios_Cert' -> 'Cert'
    """
    suffixes = {
        '_Test': 'Test',
        '_CICD': 'CICD', 
        '_Cert': 'Cert',
        '_Dev': 'Dev',
        '_Desarrollo': 'Desarrollo',
        '_APP': 'APP',
        '_Monit': 'Monit',
        '_SANDBOX': 'SANDBOX',
        '_QA': 'QA'
    }
    
    for suffix, env in suffixes.items():
        if profile_name.endswith(suffix):
            return env
    
    return 'Unknown'


def group_profiles_by_project(profiles):
    """
    Agrupa los perfiles por proyecto.
    Retorna un dict: {proyecto: [perfil1, perfil2, ...]}
    """
    projects = {}
    
    for profile in profiles:
        project_name = extract_project_name(profile)
        
        if project_name not in projects:
            projects[project_name] = []
        
        projects[project_name].append(profile)
    
    return projects


def load_profiles(profiles_file: str = PROFILES_FILE):
    """
    Lee los nombres de perfiles desde profiles_file.txt (uno por línea).
    Ignora líneas vacías o que empiecen con #.
    """
    path = Path(profiles_file)
    if not path.exists():
        log_message(f"[ERROR] No se encontró el archivo de perfiles: {profiles_file}")
        log_message("Crea profiles_file.txt con un perfil por línea (los mismos nombres de ~/.aws/config).")
        sys.exit(1)

    profiles = []
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#"):
            continue
        profiles.append(line)

    if not profiles:
        log_message(f"[ERROR] El archivo {profiles_file} no contiene perfiles válidos.")
        sys.exit(1)

    return profiles


def get_session(profile_name: str) -> boto3.Session:
    try:
        return boto3.Session(profile_name=profile_name)
    except ProfileNotFound:
        log_message(f"[WARN] Perfil no encontrado en ~/.aws/config: {profile_name}")
        return None


def get_account_info(session: boto3.Session):
    """
    Devuelve (account_id, arn_user/role) usando STS.
    Si falla (p.ej. token SSO vencido), devuelve (None, None).
    """
    try:
        sts = session.client("sts", region_name="us-east-1")
        ident = sts.get_caller_identity()
        return ident.get("Account"), ident.get("Arn")
    except (ClientError, TokenRetrievalError) as e:
        log_message(f"[ERROR] No se pudo obtener identidad STS (posible token SSO vencido): {e}")
        return None, None


def safe_client(session: boto3.Session, service_name: str, region_name: str):
    """
    Intenta crear un cliente; si falla, devuelve None.
    """
    try:
        return session.client(service_name, region_name=region_name)
    except Exception as e:
        log_message(f"[WARN] No se pudo crear cliente {service_name} en {region_name}: {e}")
        return None


def detect_stack_drift(cfn_client, stack_name):
    """
    Inicia la detección de drift para un stack y espera a que termine.
    Retorna el drift_detection_id o None si falla.
    """
    try:
        response = cfn_client.detect_stack_drift(StackName=stack_name)
        drift_detection_id = response.get('StackDriftDetectionId')
        return drift_detection_id
    except ClientError as e:
        log_message(f"      [ERROR] No se pudo iniciar drift detection: {e}")
        return None


def wait_for_drift_detection(cfn_client, drift_detection_id, stack_name, max_wait=MAX_WAIT_TIME):
    """
    Espera a que la detección de drift termine.
    Retorna el estado final o None si timeout.
    """
    start_time = time.time()
    
    while True:
        try:
            response = cfn_client.describe_stack_drift_detection_status(
                StackDriftDetectionId=drift_detection_id
            )
            
            detection_status = response.get('DetectionStatus')
            
            if detection_status == 'DETECTION_COMPLETE':
                return response
            elif detection_status == 'DETECTION_FAILED':
                log_message(f"      [ERROR] Drift detection falló para {stack_name}")
                return response
            
            # Verificar timeout
            elapsed = time.time() - start_time
            if elapsed > max_wait:
                log_message(f"      [WARN] Timeout esperando drift detection para {stack_name}")
                return None
            
            # Esperar 2 segundos antes de volver a consultar
            time.sleep(2)
            
        except ClientError as e:
            log_message(f"      [ERROR] Error consultando estado de drift: {e}")
            return None


def get_stack_resource_drifts(cfn_client, stack_name):
    """
    Obtiene los detalles de drift de cada recurso del stack.
    """
    drifts = []
    
    try:
        # Paginación manual porque describe_stack_resource_drifts no soporta get_paginator
        next_token = None
        
        while True:
            params = {
                'StackName': stack_name,
                'StackResourceDriftStatusFilters': ['MODIFIED', 'DELETED']
            }
            
            if next_token:
                params['NextToken'] = next_token
            
            response = cfn_client.describe_stack_resource_drifts(**params)
            
            for drift in response.get('StackResourceDrifts', []):
                drifts.append(drift)
            
            next_token = response.get('NextToken')
            if not next_token:
                break
                
    except ClientError as e:
        log_message(f"      [WARN] No se pudieron obtener detalles de drift: {e}")
    
    return drifts


def collect_cloudformation_drift(session, region, account_alias, account_id, inventory, checkpoint_data):
    """
    Detecta drift en todos los stacks de CloudFormation en una región.
    """
    cfn_client = safe_client(session, "cloudformation", region)
    if not cfn_client:
        return

    log_message(f"  - CloudFormation en {region}...")

    # Listar todos los stacks (activos)
    stack_names = []
    try:
        paginator = cfn_client.get_paginator('list_stacks')
        for page in paginator.paginate(
            StackStatusFilter=[
                'CREATE_COMPLETE', 'UPDATE_COMPLETE', 'UPDATE_ROLLBACK_COMPLETE',
                'IMPORT_COMPLETE', 'IMPORT_ROLLBACK_COMPLETE'
            ]
        ):
            for stack_summary in page.get('StackSummaries', []):
                stack_names.append(stack_summary.get('StackName'))
                
    except ClientError as e:
        log_message(f"    [ERROR] No se pudieron listar stacks: {e}")
        return

    if not stack_names:
        log_message(f"    No hay stacks activos en esta región")
        return

    log_message(f"    Total de stacks encontrados: {len(stack_names)}")

    # Procesar cada stack
    stacks_processed_in_batch = 0
    
    for idx, stack_name in enumerate(stack_names, 1):
        # Crear identificador único del stack
        stack_id = f"{account_alias}|{region}|{stack_name}"
        
        # Verificar si ya fue procesado
        if stack_id in checkpoint_data["processed_stacks"]:
            log_message(f"    [{idx}/{len(stack_names)}] ⏭️  Stack ya procesado: {stack_name}")
            continue
        
        log_message(f"    [{idx}/{len(stack_names)}] Procesando stack: {stack_name}")
        
        # Iniciar drift detection
        drift_detection_id = detect_stack_drift(cfn_client, stack_name)
        if not drift_detection_id:
            inventory["DriftSummary"].append({
                "AccountAlias": account_alias,
                "AccountId": account_id,
                "Region": region,
                "StackName": stack_name,
                "DriftStatus": "ERROR",
                "DriftedResourcesCount": None,
                "Error": "No se pudo iniciar drift detection",
            })
            checkpoint_data["processed_stacks"].add(stack_id)
            continue
        
        # Esperar a que termine
        log_message(f"      Esperando detección de drift...")
        drift_result = wait_for_drift_detection(cfn_client, drift_detection_id, stack_name)
        
        if not drift_result:
            inventory["DriftSummary"].append({
                "AccountAlias": account_alias,
                "AccountId": account_id,
                "Region": region,
                "StackName": stack_name,
                "DriftStatus": "TIMEOUT",
                "DriftedResourcesCount": None,
                "Error": "Timeout esperando resultado",
            })
            checkpoint_data["processed_stacks"].add(stack_id)
            continue
        
        # Obtener información del drift
        stack_drift_status = drift_result.get('StackDriftStatus')
        drifted_resources_count = drift_result.get('DriftedStackResourceCount', 0)
        
        log_message(f"      ✓ Estado: {stack_drift_status} | Recursos con drift: {drifted_resources_count}")
        
        # Agregar resumen del stack
        inventory["DriftSummary"].append({
            "AccountAlias": account_alias,
            "AccountId": account_id,
            "Region": region,
            "StackName": stack_name,
            "DriftStatus": stack_drift_status,
            "DriftedResourcesCount": drifted_resources_count,
            "DetectionTime": drift_result.get('Timestamp'),
            "Error": None,
        })
        
        # Si hay drift, obtener detalles de los recursos
        if stack_drift_status in ['DRIFTED', 'MODIFIED']:
            resource_drifts = get_stack_resource_drifts(cfn_client, stack_name)
            
            for resource_drift in resource_drifts:
                inventory["DriftDetails"].append({
                    "AccountAlias": account_alias,
                    "AccountId": account_id,
                    "Region": region,
                    "StackName": stack_name,
                    "ResourceType": resource_drift.get('ResourceType'),
                    "LogicalResourceId": resource_drift.get('LogicalResourceId'),
                    "PhysicalResourceId": resource_drift.get('PhysicalResourceId'),
                    "DriftStatus": resource_drift.get('StackResourceDriftStatus'),
                    "Timestamp": resource_drift.get('Timestamp'),
                    "PropertyDifferences": str(resource_drift.get('PropertyDifferences', [])),
                })
        
        # Marcar como procesado
        checkpoint_data["processed_stacks"].add(stack_id)
        stacks_processed_in_batch += 1
        
        # Guardar checkpoint cada X stacks (checkpoint por cuenta)
        if stacks_processed_in_batch >= CHECKPOINT_INTERVAL:
            checkpoint_data["inventory"] = inventory
            save_checkpoint(checkpoint_data)
            save_account_checkpoint(account_alias, inventory, len(checkpoint_data['processed_stacks']))
            stacks_processed_in_batch = 0


def main():
    # Cargar checkpoint si existe
    checkpoint_data = load_checkpoint()
    inventory = checkpoint_data.get("inventory", {"DriftSummary": [], "DriftDetails": []})
    
    # Crear un set de stacks ya incluidos en el inventario para evitar duplicados al reanudar
    existing_summary_keys = set()
    for item in inventory["DriftSummary"]:
        key = f"{item.get('AccountAlias')}|{item.get('Region')}|{item.get('StackName')}"
        existing_summary_keys.add(key)
    
    # Inicializar log
    log_message("=" * 70)
    log_message("CLOUDFORMATION DRIFT DETECTION - MULTI-CUENTA")
    log_message("=" * 70)
    log_message(f"📂 Directorio de trabajo: {os.getcwd()}")
    log_message(f"📄 Checkpoint file: {os.path.abspath(CHECKPOINT_FILE)}")
    log_message(f"   Checkpoint existe: {os.path.exists(CHECKPOINT_FILE)}")
    
    if checkpoint_data["processed_stacks"]:
        log_message(f"🔄 REANUDANDO EJECUCIÓN - {len(checkpoint_data['processed_stacks'])} stacks ya procesados")
        log_message(f"   Datos en inventario: {len(inventory['DriftSummary'])} summaries, {len(inventory['DriftDetails'])} details")
    else:
        log_message("🆕 NUEVA EJECUCIÓN - No se encontró checkpoint previo")
    
    profiles = load_profiles()
    
    # Agrupar perfiles por proyecto
    projects = group_profiles_by_project(profiles)
    
    # Rastrear perfiles que fallaron por autenticación
    failed_profiles = []
    
    log_message(f"Total de perfiles: {len(profiles)}")
    log_message(f"Total de proyectos: {len(projects)}")
    log_message(f"Regiones: {', '.join(REGIONS)}\n")

    try:
        # Procesar por proyecto
        for project_name, project_profiles in projects.items():
            log_message("=" * 70)
            log_message(f"PROYECTO: {project_name}")
            log_message(f"Ambientes: {', '.join([get_environment(p) for p in project_profiles])}")
            log_message("=" * 70)
            
            # Inventario del proyecto (todos sus ambientes)
            # Al reanudar, cargar datos previos del checkpoint para este proyecto
            project_inventory = {
                "DriftSummary": [],
                "DriftDetails": [],
            }
            
            # Recuperar datos ya procesados de este proyecto desde el inventario del checkpoint
            for item in inventory["DriftSummary"]:
                if item.get("AccountAlias") in project_profiles:
                    project_inventory["DriftSummary"].append(item)
            for item in inventory["DriftDetails"]:
                if item.get("AccountAlias") in project_profiles:
                    project_inventory["DriftDetails"].append(item)
            
            # Procesar cada perfil del proyecto
            for profile in project_profiles:
                log_message(f"\nPerfil: {profile}")
                session = get_session(profile)
                if not session:
                    failed_profiles.append(profile)
                    continue

                account_id, arn = get_account_info(session)
                if not account_id:
                    log_message("  [ERROR] No se pudo obtener AccountId, se omite este perfil.\n")
                    failed_profiles.append(profile)
                    continue

                account_alias = profile
                environment = get_environment(profile)
                log_message(f"  Ambiente:  {environment}")
                log_message(f"  AccountId: {account_id}")
                log_message(f"  ARN:       {arn}")

                # Crear inventario específico para esta cuenta
                account_inventory = {
                    "DriftSummary": [],
                    "DriftDetails": [],
                }

                try:
                    for region in REGIONS:
                        log_message(f"  >>> Región {region}")
                        collect_cloudformation_drift(session, region, account_alias, account_id, account_inventory, checkpoint_data)
                except Exception as e:
                    log_message(f"  [ERROR] Error procesando cuenta {profile} en región: {e}")
                    log_message("  💾 Guardando progreso parcial de esta cuenta...")
                finally:
                    # SIEMPRE agregar lo que se haya recolectado, incluso si falló a mitad
                    if account_inventory["DriftSummary"] or account_inventory["DriftDetails"]:
                        # Agregar al inventario del proyecto
                        project_inventory["DriftSummary"].extend(account_inventory["DriftSummary"])
                        project_inventory["DriftDetails"].extend(account_inventory["DriftDetails"])
                        
                        # Agregar al inventario global evitando duplicados
                        for item in account_inventory["DriftSummary"]:
                            key = f"{item.get('AccountAlias')}|{item.get('Region')}|{item.get('StackName')}"
                            if key not in existing_summary_keys:
                                inventory["DriftSummary"].append(item)
                                existing_summary_keys.add(key)
                        
                        for item in account_inventory["DriftDetails"]:
                            inventory["DriftDetails"].append(item)
                        
                        # Guardar checkpoint después de cada cuenta
                        checkpoint_data["inventory"] = inventory
                        save_checkpoint(checkpoint_data)
                        save_account_checkpoint(account_alias, account_inventory, len(checkpoint_data['processed_stacks']))
            
            # Guardar reporte del proyecto (consolidado de todos sus ambientes)
            log_message(f"\n📊 Generando reporte consolidado del proyecto {project_name}...")
            save_project_report(project_name, project_inventory)
            log_message("")
    
    except KeyboardInterrupt:
        log_message("\n⚠️  Ejecución interrumpida por el usuario")
        log_message("💾 Guardando progreso...")
        checkpoint_data["inventory"] = inventory
        save_checkpoint(checkpoint_data)
        save_partial_excel(inventory, suffix="interrupted")
        log_message("✓ Progreso guardado. Ejecuta el script nuevamente para continuar.")
        sys.exit(1)
    
    except Exception as e:
        log_message(f"\n❌ ERROR INESPERADO: {e}")
        log_message("💾 Guardando todo el progreso recolectado hasta ahora...")
        checkpoint_data["inventory"] = inventory
        save_checkpoint(checkpoint_data)
        save_partial_excel(inventory, suffix="interrupted")
        log_message("✓ Progreso guardado. Ejecuta el script nuevamente para continuar desde donde quedó.")
        raise

    # Guardar checkpoint final
    checkpoint_data["inventory"] = inventory
    save_checkpoint(checkpoint_data)

    # Si ya existe un reporte viejo, lo borramos
    if os.path.exists(OUTPUT_FILE):
        os.remove(OUTPUT_FILE)

    log_message("=" * 70)
    log_message(f"📊 Generando archivo Excel: {OUTPUT_FILE}")
    log_message("=" * 70)

    # Crear DataFrames
    df_summary = pd.DataFrame(inventory["DriftSummary"])
    df_details = pd.DataFrame(inventory["DriftDetails"])

    # Convertir todo a string
    if not df_summary.empty:
        df_summary = df_summary.astype(str)
    if not df_details.empty:
        df_details = df_details.astype(str)

    # Crear resumen general
    resumen_rows = []
    if not df_summary.empty:
        for account in df_summary['AccountAlias'].unique():
            df_account = df_summary[df_summary['AccountAlias'] == account]
            
            # Calcular total de recursos con drift de forma segura
            total_drifted = 0
            for val in df_account['DriftedResourcesCount']:
                try:
                    if val != 'None' and val is not None:
                        total_drifted += int(float(val))
                except (ValueError, TypeError):
                    pass
            
            resumen_rows.append({
                "AccountAlias": account,
                "AccountId": df_account['AccountId'].iloc[0],
                "TotalStacks": len(df_account),
                "InSync": len(df_account[df_account['DriftStatus'] == 'IN_SYNC']),
                "Drifted": len(df_account[df_account['DriftStatus'] == 'DRIFTED']),
                "NotChecked": len(df_account[df_account['DriftStatus'] == 'NOT_CHECKED']),
                "Errors": len(df_account[df_account['DriftStatus'].isin(['ERROR', 'TIMEOUT'])]),
                "TotalDriftedResources": total_drifted,
            })

    df_resumen = pd.DataFrame(resumen_rows)
    if not df_resumen.empty:
        df_resumen = df_resumen.astype(str)

    # Escribir Excel
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # Hoja de resumen general
        df_resumen.to_excel(writer, sheet_name="RESUMEN", index=False)
        
        # Hoja con resumen por stack
        df_summary.to_excel(writer, sheet_name="DriftSummary", index=False)
        
        # Hoja con detalles de recursos con drift
        df_details.to_excel(writer, sheet_name="DriftDetails", index=False)

    log_message("\n✅ Reporte de CloudFormation Drift generado correctamente.")
    log_message(f"📁 Archivo: {OUTPUT_FILE}")
    
    if not df_summary.empty:
        log_message(f"\n📈 Estadísticas:")
        log_message(f"   - Total de cuentas procesadas: {len(df_summary['AccountAlias'].unique())}")
        log_message(f"   - Total de stacks analizados: {len(df_summary)}")
        drifted = len(df_summary[df_summary['DriftStatus'] == 'DRIFTED'])
        log_message(f"   - Stacks con drift: {drifted}")
        if not df_details.empty:
            log_message(f"   - Total de recursos con drift: {len(df_details)}")
    
    # Solo limpiar checkpoint si REALMENTE se procesaron todos los perfiles
    if failed_profiles:
        log_message(f"\n⚠️  No se limpia el checkpoint porque {len(failed_profiles)} perfil(es) fallaron:")
        for fp in failed_profiles:
            log_message(f"    - {fp}")
        log_message("    Renueva los tokens SSO y ejecuta nuevamente para completar.")
    else:
        if os.path.exists(CHECKPOINT_FILE):
            os.remove(CHECKPOINT_FILE)
            log_message("\n🧹 Checkpoint limpiado (ejecución completada)")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log_message("\nProceso interrumpido por el usuario.")
        sys.exit(1)
    except Exception as e:
        log_message(f"\n💀 Error fatal no controlado: {e}")
        log_message("El progreso fue guardado en el checkpoint. Ejecuta nuevamente para continuar.")
        sys.exit(1)
