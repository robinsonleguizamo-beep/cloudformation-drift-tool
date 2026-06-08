"""
Consolida los archivos de checkpoint por perfil en un solo Excel.
Lee los drift_<perfil>_checkpoint.xlsx y genera un consolidado total.
"""
import os
import sys
from datetime import datetime

import pandas as pd


SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
os.chdir(SCRIPT_DIR)

OUTPUT_FILE = "drift_consolidado_perfiles.xlsx"

# Lista de perfiles a consolidar
PERFILES = [
    "Antifraude_P2P_Servicios_Cert",
    "Antifraude_P2P_Servicios_CICD",
    "Antifraude_P2P_Servicios_Test",
    "BilleteraColsubsidio_Servicios_Cert",
    "BilleteraColsubsidio_Servicios_Test",
    "Compensacion_EntreCuentas_P2P_Servicios_Cert",
    "Compensacion_EntreCuentas_P2P_Servicios_CICD",
    "Compensacion_EntreCuentas_P2P_Servicios_Test",
    "Copi_SPI_Servicios_Cert",
    "Copi_SPI_Servicios_CICD",
    "Copi_SPI_Servicios_Test",
    "CuentasTecnicas_P2P_Portal_Cert",
    "CuentasTecnicas_P2P_Portal_CICD",
    "CuentasTecnicas_P2P_Portal_Test",
    "DatafonoWeb_APP_Cert",
    "DatafonoWeb_APP_CICD",
    "DirectorioRedeban_Servicios_APP_Cert",
    "DirectorioRedeban_Servicios_APP_CICD",
    "DirectorioRedeban_Servicios_APP_Test",
    "Dispersiones_Servicios_Cert",
    "Dispersiones_Servicios_CICD",
    "Dispersiones_Servicios_Test",
    "Gestion_Documental_IA_Servicios_CICD",
    "Gestion_Documental_IA_Servicios_Desarrollo",
    "HubTransferencias_Servicios_Cert",
    "HubTransferencias_Servicios_CICD",
    "HubTransferencias_Servicios_Test",
    "IBMGateway_P2P_Servicios_Cert",
    "IBMGateway_P2P_Servicios_CICD",
    "IBMGateway_P2P_Servicios_Test",
    "Inicializaciones_Web_APP_Cert",
    "Inicializaciones_Web_APP_CICD",
    "Inicializaciones_Web_APP_Test",
    "Latinia_Servicios_Test",
    "MarcasdeTiempo_SPI_Servicios_Cert",
    "MarcasdeTiempo_SPI_Servicios_CICD",
    "MarcasdeTiempo_SPI_Servicios_Test",
    "OGG_Servicios_Cert",
    "OGG_Servicios_CICD",
    "OGG_Servicios_Test",
    "Open_Banking_Adaptadores_Cert",
    "Open_Banking_Adaptadores_CICD",
    "Open_Banking_Adaptadores_Test",
    "Open_Banking_Directory_APP_CERT",
    "Open_Banking_Directory_APP_DEV",
    "Open_Banking_Sandbox_APP_DEV",
    "Open_Banking_Servicios_CERT",
    "Open_Banking_Servicios_CICD",
    "Open_Banking_Servicios_TEST",
    "PagosBatch_APP_Cert",
    "PagosBatch_APP_Dev",
    "PIC_Gobernanza_Servicios_Cert",
    "PIC_Gobernanza_Servicios_CICD",
    "PIC_Gobernanza_Servicios_Test",
    "PIC_Login_Portal_APP_Cert",
    "PIC_Login_Portal_APP_CICD",
    "PIC_Login_Portal_APP_Test",
    "PIC_Portal_APP_Cert",
    "PIC_Portal_APP_CICD",
    "PIC_Portal_APP_Test",
    "Plat_Lealtad_APP_Cert",
    "Plat_Lealtad_APP_CICD",
    "Plat_Lealtad_APP_Test",
    "QR_Servicios_Cert",
    "QR_Servicios_CICD",
    "QR_Servicios_Test",
    "Redeban_Autoridad_Certificadora",
    "Redeban_Transit_LatiniaOperadores",
    "SEGURIDAD_FW_TEST_Y_CERT",
    "SoyYo_Dev",
    "SoyYo_QA",
    "SoyYo_SANDBOX",
    "Splunk_Servicios_Cert",
    "VoucherDigital_CICD",
    "VoucherDigital_Portal_APP_Cert",
    "VoucherDigital_Portal_APP_CICD",
    "VoucherDigital_Portal_APP_Test",
    "VoucherDigital_Servicios_APP_Cert",
    "VoucherDigital_Servicios_APP_Test",
    "VoucherDigitalSIP_Servicios_APP_Cert",
    "VoucherDigitalSIP_Servicios_APP_Monit",
    "VoucherDigitalSIP_Servicios_APP_Test",
]


def main():
    print("=" * 70)
    print("CONSOLIDACIÓN DE REPORTES POR PERFIL")
    print(f"Fecha: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("=" * 70)
    print(f"Perfiles a consolidar: {len(PERFILES)}")

    all_summary = []
    all_details = []
    perfiles_encontrados = 0
    perfiles_sin_archivo = []

    for perfil in PERFILES:
        archivo = f"drift_{perfil}_checkpoint.xlsx"

        if not os.path.exists(archivo):
            perfiles_sin_archivo.append(perfil)
            continue

        perfiles_encontrados += 1

        try:
            xl = pd.ExcelFile(archivo, engine="openpyxl")
            sheets = xl.sheet_names

            if "DriftSummary" in sheets:
                df = pd.read_excel(xl, sheet_name="DriftSummary", dtype=str)
                if not df.empty:
                    all_summary.append(df)

            if "DriftDetails" in sheets:
                df = pd.read_excel(xl, sheet_name="DriftDetails", dtype=str)
                if not df.empty:
                    all_details.append(df)

            xl.close()
            print(f"  ✓ {perfil}")

        except Exception as e:
            print(f"  ✗ {perfil}: {e}")

    print(f"\nPerfiles leídos: {perfiles_encontrados}/{len(PERFILES)}")

    if perfiles_sin_archivo:
        print(f"\n⚠️  Perfiles sin archivo ({len(perfiles_sin_archivo)}):")
        for p in perfiles_sin_archivo:
            print(f"    - {p}")

    # Consolidar
    df_summary = pd.concat(all_summary, ignore_index=True) if all_summary else pd.DataFrame()
    df_details = pd.concat(all_details, ignore_index=True) if all_details else pd.DataFrame()

    print(f"\n📊 Totales:")
    print(f"   DriftSummary: {len(df_summary)} filas")
    print(f"   DriftDetails: {len(df_details)} filas")

    if df_summary.empty:
        print("\n[ERROR] No hay datos para consolidar.")
        sys.exit(1)

    # Resumen ejecutivo por cuenta
    resumen_rows = []
    for account in df_summary['AccountAlias'].unique():
        df_acc = df_summary[df_summary['AccountAlias'] == account]

        total_drifted_resources = 0
        if 'DriftedResourcesCount' in df_acc.columns:
            for val in df_acc['DriftedResourcesCount']:
                try:
                    if val and val != 'None' and val != 'nan':
                        total_drifted_resources += int(float(val))
                except (ValueError, TypeError):
                    pass

        resumen_rows.append({
            "AccountAlias": account,
            "AccountId": df_acc['AccountId'].iloc[0] if 'AccountId' in df_acc.columns else '',
            "Region": ', '.join(df_acc['Region'].unique()) if 'Region' in df_acc.columns else '',
            "TotalStacks": len(df_acc),
            "InSync": len(df_acc[df_acc['DriftStatus'] == 'IN_SYNC']) if 'DriftStatus' in df_acc.columns else 0,
            "Drifted": len(df_acc[df_acc['DriftStatus'] == 'DRIFTED']) if 'DriftStatus' in df_acc.columns else 0,
            "NotChecked": len(df_acc[df_acc['DriftStatus'] == 'NOT_CHECKED']) if 'DriftStatus' in df_acc.columns else 0,
            "Errors": len(df_acc[df_acc['DriftStatus'].isin(['ERROR', 'TIMEOUT'])]) if 'DriftStatus' in df_acc.columns else 0,
            "TotalDriftedResources": total_drifted_resources,
        })

    df_resumen = pd.DataFrame(resumen_rows)
    df_resumen['Drifted'] = pd.to_numeric(df_resumen['Drifted'], errors='coerce').fillna(0).astype(int)
    df_resumen = df_resumen.sort_values('Drifted', ascending=False)
    df_resumen = df_resumen.astype(str)

    # Estadísticas
    total_stacks = len(df_summary)
    in_sync = len(df_summary[df_summary['DriftStatus'] == 'IN_SYNC']) if 'DriftStatus' in df_summary.columns else 0
    drifted = len(df_summary[df_summary['DriftStatus'] == 'DRIFTED']) if 'DriftStatus' in df_summary.columns else 0
    not_checked = len(df_summary[df_summary['DriftStatus'] == 'NOT_CHECKED']) if 'DriftStatus' in df_summary.columns else 0
    errors = len(df_summary[df_summary['DriftStatus'].isin(['ERROR', 'TIMEOUT'])]) if 'DriftStatus' in df_summary.columns else 0

    df_stats = pd.DataFrame({
        "Métrica": [
            "Total de perfiles/cuentas",
            "Total de stacks analizados",
            "Stacks IN_SYNC",
            "Stacks DRIFTED",
            "Stacks NOT_CHECKED",
            "Stacks con ERROR/TIMEOUT",
            "Total recursos con drift",
            "% Stacks con drift",
            "Fecha de generación",
        ],
        "Valor": [
            str(len(df_summary['AccountAlias'].unique())),
            str(total_stacks),
            str(in_sync),
            str(drifted),
            str(not_checked),
            str(errors),
            str(len(df_details)),
            f"{(drifted/total_stacks*100):.1f}%" if total_stacks > 0 else "0%",
            datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        ]
    })

    # Escribir Excel
    print(f"\n💾 Escribiendo: {OUTPUT_FILE}")

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        df_stats.to_excel(writer, sheet_name="ESTADISTICAS", index=False)
        df_resumen.to_excel(writer, sheet_name="RESUMEN_POR_CUENTA", index=False)
        df_summary.to_excel(writer, sheet_name="DriftSummary", index=False)
        df_details.to_excel(writer, sheet_name="DriftDetails", index=False)

        # Hoja solo con DRIFTED
        if 'DriftStatus' in df_summary.columns:
            df_drifted_only = df_summary[df_summary['DriftStatus'] == 'DRIFTED']
            if not df_drifted_only.empty:
                df_drifted_only.to_excel(writer, sheet_name="SOLO_DRIFTED", index=False)

    print(f"\n✅ Consolidado generado: {OUTPUT_FILE}")
    print(f"   Tamaño: {os.path.getsize(OUTPUT_FILE) / 1024:.1f} KB")
    print(f"\n📈 Resumen final:")
    print(f"   Cuentas: {len(df_summary['AccountAlias'].unique())}")
    print(f"   Stacks: {total_stacks}")
    print(f"   IN_SYNC: {in_sync} ({in_sync/total_stacks*100:.1f}%)")
    print(f"   DRIFTED: {drifted} ({drifted/total_stacks*100:.1f}%)")
    print(f"   Recursos con drift: {len(df_details)}")


if __name__ == "__main__":
    main()
