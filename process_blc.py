"""
Sistema de procesamiento y verificación de transacciones bancarias.
Genera archivos BLC y realiza validaciones contra liquidaciones y facturas.
"""

import pandas as pd
import re
from datetime import datetime
from decimal import Decimal
from pathlib import Path
from typing import Dict, List, Tuple, Optional
from dataclasses import dataclass
import os

# ============================================================================
# CONFIGURACIÓN
# ============================================================================

BASE_DIR = Path(__file__).resolve().parent

# Rutas de archivos de entrada
PATHS = {
    'colonizado': BASE_DIR / "01-Reportes-Fac-SucursalTRES-TerminalTRES" / "Colonizado.xlsx",
    'transacciones_dir': BASE_DIR / "02-Reporte-Pasarela",
    'output': BASE_DIR / "04-BLC-ecommerce-generado",
    'logs': BASE_DIR / "05-log",
    'afiliados': BASE_DIR / "03-Afiliados-LIQ-BAC",
    'facturas_pendientes': BASE_DIR / "Facturas pendientes"
}

# Configuración de afiliados
AFILIADO_CONFIG = {
    "39394022": {"moneda": "COLONES", "comision": 0.015},
    "72111036": {"moneda": "DOLARES", "comision": 0.015},
    "12411030": {"moneda": "COLONES", "comision": 0.10},
    "12411022": {"moneda": "COLONES", "comision": 0.075},
    "12411049": {"moneda": "COLONES", "comision": 0.16},
    "12411036": {"moneda": "COLONES", "comision": 0.015},
    "12630840": {"moneda": "COLONES", "comision": 0.015}, # Nueva pasarela
}

# Constantes
IVA_RETENCION = 0.00905
TOLERANCIA_DIFERENCIA = 1.0
TOLERANCIA_DECIMAL = Decimal('0.01')

@dataclass
class ResultadoValidacion:
    """Resultado de validación de facturas."""
    monto_acumulado: float
    facturas_procesadas: List[Dict]
    warnings: List[str]
    faltantes: List[Dict]
    descuadradas: List[Dict]

@dataclass
class AsientoContable:
    """Representa un asiento contable con su encabezado y detalles."""
    header: str
    details: List[str]

# ============================================================================
# UTILIDADES DE EXTRACCIÓN Y VALIDACIÓN
# ============================================================================

def extraer_id_transaccion(detalle: str) -> Optional[str]:
    """
    Extrae el ID de transacción del campo DetalleMerc.
    
    Args:
        detalle: Texto con formato "ID-transacción:12345"
        
    Returns:
        ID de transacción o None si no se encuentra
    """
    if not isinstance(detalle, str):
        return None
    
    match = re.search(r"ID-transacción:(\d+)", detalle, re.IGNORECASE)
    return match.group(1) if match else None

def obtener_config_afiliado(processor: str, campo: str) -> Optional[any]:
    """
    Obtiene configuración específica de un afiliado.
    
    Args:
        processor: Número de afiliado
        campo: Campo a obtener ('moneda' o 'comision')
        
    Returns:
        Valor configurado o None
    """
    config = AFILIADO_CONFIG.get(str(processor))
    return config.get(campo) if config else None

def calcular_comision_bancaria(factura: Dict, processor: str) -> float:
    """
    Calcula la comisión bancaria según configuración del afiliado.
    
    Args:
        factura: Diccionario con datos de la factura
        processor: Número de afiliado
        
    Returns:
        Monto de comisión bancaria
    """
    tasa_comision = obtener_config_afiliado(processor, 'comision') or 0.015
    return factura["Total Factura"] * tasa_comision

def es_factura_valida(registro: pd.Series) -> bool:
    """
    Verifica si una factura tiene estado válido.
    
    Args:
        registro: Serie de pandas con datos de la factura en Colonizado
        
    Returns:
        True si la factura está Activa/Pagada y aceptada por Hacienda
    """
    estado = str(registro.get("Estado", "")).strip().lower()
    estado_hacienda = str(registro.get("Estado Hacienda", "")).strip().lower()
    return estado in ("activo", "pagado") and estado_hacienda == "aceptado"

# ============================================================================
# PROCESAMIENTO DE TRANSACCIONES Y FACTURAS
# ============================================================================

def validar_facturas_grupo(
    grupo: pd.DataFrame,
    df_colonizado: pd.DataFrame,
    mapa_proyectos: Dict[str, str]
) -> ResultadoValidacion:
    """
    Valida y procesa facturas para un grupo de transacciones.
    
    Busca facturas en Colonizado que coincidan con las transacciones por Orden de Compra,
    y verifica su validez y consistencia de montos.
    
    Args:
        grupo: Transacciones del mismo día y afiliado
        df_colonizado: DataFrame con las facturas del archivo Colonizado
        mapa_proyectos: Diccionario con la asociación consecutivo -> proyecto
        
    Returns:
        ResultadoValidacion con montos, facturas válidas, advertencias, faltantes y descuadradas
    """
    monto_acumulado = 0
    facturas_procesadas = []
    warnings = []
    faltantes = []
    descuadradas = []
    
    # Asegurar que la columna 'Orden de Compra' sea de tipo string para la comparación
    df_colonizado = df_colonizado.copy()
    df_colonizado["order_id_str"] = df_colonizado["Orden de Compra"].astype(str).str.strip()

    for _, transaccion in grupo.iterrows():
        order_id = str(transaccion["orderid"]).strip()
        
        # Buscar en Colonizado por 'Orden de Compra'
        facturas_candidatas = df_colonizado[
            df_colonizado["order_id_str"] == order_id
        ]

        if facturas_candidatas.empty:
            msg = f"NO SE ENCONTRÓ FACTURA PARA TRANSACCIÓN (orderid: {order_id})"
            warnings.append(msg)
            faltantes.append({
                'id': transaccion.get('id'),
                'orderid': order_id,
                'amount': transaccion.get('amount'),
                'time': transaccion.get('time'),
                'first_name': transaccion.get('first_name'),
                'last_name': transaccion.get('last_name'),
                'email': transaccion.get('email'),
                'processor': transaccion.get('processor')
            })
            continue

        # Buscar primera factura válida
        factura_encontrada = False
        for _, factura in facturas_candidatas.iterrows():
            if es_factura_valida(factura):
                factura_dict = factura.to_dict()
                
                # Validación 2 (Individual): Comparar cobro en pasarela vs monto de la factura
                monto_pasarela = float(transaccion["amount"])
                monto_factura = float(factura["Total Factura"])
                diferencia_individual = abs(monto_pasarela - monto_factura)
                
                if diferencia_individual >= 1.0:
                    msg = (
                        f"ERROR MONTO DESCUADRADO: Orden {order_id} - Factura {factura['# Documento']}. "
                        f"Monto en pasarela: {monto_pasarela:.2f}, Monto en factura: {monto_factura:.2f}. "
                        f"Diferencia: {monto_pasarela - monto_factura:.2f}"
                    )
                    warnings.append(msg)
                    descuadradas.append({
                        'id': transaccion.get('id'),
                        'orderid': order_id,
                        '# Documento': factura.get('# Documento'),
                        'monto_pasarela': monto_pasarela,
                        'monto_factura': monto_factura,
                        'diferencia': monto_pasarela - monto_factura,
                        'time': transaccion.get('time'),
                        'first_name': transaccion.get('first_name'),
                        'last_name': transaccion.get('last_name'),
                        'email': transaccion.get('email'),
                        'processor': transaccion.get('processor')
                    })
                else:
                    monto_acumulado += factura["Total Factura"]
                    doc_num_str = str(factura["# Documento"]).strip().split('.')[0]
                    proyecto = mapa_proyectos.get(doc_num_str)
                    if not proyecto or proyecto.strip() == "":
                        msg = f"ERROR: Consecutivo {doc_num_str} (Factura {factura['# Documento']}) no se encontró o no tiene un código de proyecto con el formato válido (XXXXXX-XXXX) en el archivo de Auditoría."
                        warnings.append(msg)
                        faltantes.append({
                            'id': transaccion.get('id'),
                            'orderid': order_id,
                            '# Documento': factura.get('# Documento'),
                            'error_tipo': 'Auditoría Faltante / Proyecto Inválido'
                        })
                    else:
                        factura_dict['proyecto'] = proyecto
                        facturas_procesadas.append(factura_dict)
                        factura_encontrada = True
                break

        if not factura_encontrada and not facturas_candidatas.empty and not descuadradas:
            msg = (
                f"NO SE ENCONTRÓ FACTURA VÁLIDA (Activo/Pagado y Aceptado) "
                f"PARA TRANSACCIÓN (orderid: {order_id})"
            )
            warnings.append(msg)

    return ResultadoValidacion(monto_acumulado, facturas_procesadas, warnings, faltantes, descuadradas)

# ============================================================================
# CARGA Y PREPARACIÓN DE DATOS
# ============================================================================

def cargar_datos() -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, str]]:
    """
    Carga todos los archivos de entrada necesarios.
    
    Returns:
        Tupla con (transacciones, colonizado, mapa_proyectos)
        
    Raises:
        FileNotFoundError: Si algún archivo no existe
    """
    # Buscar dinámicamente transacciones.xlsx o transactions.xlsx
    file_t = PATHS['transacciones_dir'] / "transactions.xlsx"
    if not file_t.exists():
        file_t = PATHS['transacciones_dir'] / "transacciones.xlsx"
        if not file_t.exists():
            raise FileNotFoundError("No se encontró transacciones.xlsx ni transactions.xlsx en 02-Reporte-Pasarela.")
            
    df_transacciones = pd.read_excel(file_t)
    df_colonizado = pd.read_excel(
        PATHS['colonizado']
    )
    
    # Cargar Auditoria.xlsx
    file_aud = PATHS['colonizado'].parent / "Auditoria.xlsx"
    if not file_aud.exists():
        file_aud = PATHS['colonizado'].parent / "auditoria.xlsx"
        if not file_aud.exists():
            raise FileNotFoundError("No se encontró Auditoria.xlsx en 01-Reportes-Fac-SucursalTRES-TerminalTRES.")
            
    df_auditoria = pd.read_excel(file_aud)
    
    # Limpiar espacios en columnas críticas
    if "Estado" in df_colonizado.columns:
        df_colonizado["Estado"] = df_colonizado["Estado"].astype(str).str.strip()
    if "Estado Hacienda" in df_colonizado.columns:
        df_colonizado["Estado Hacienda"] = df_colonizado["Estado Hacienda"].astype(str).str.strip()
        
    # Crear un diccionario para mapear Consecutivo Comprobante -> Proyecto
    df_auditoria["consecutivo_str"] = df_auditoria["Consecutivo Comprobante"].astype(str).str.strip().str.split('.').str[0]
    
    def extraer_proyecto(detalle):
        if pd.isna(detalle):
            return ""
        detalle_str = str(detalle).strip()
        import re
        match = re.search(r'_([a-zA-Z0-9]{6}-[a-zA-Z0-9]{4})', detalle_str)
        if match:
            return match.group(1)
        return ""

    df_auditoria["proyecto"] = df_auditoria["DetalleMerc"].apply(extraer_proyecto)
    mapa_proyectos = dict(zip(df_auditoria["consecutivo_str"], df_auditoria["proyecto"]))
    
    return df_transacciones, df_colonizado, mapa_proyectos

def filtrar_transacciones_validas(df: pd.DataFrame) -> pd.DataFrame:
    """
    Filtra transacciones con estado válido para procesamiento.
    
    Args:
        df: DataFrame con todas las transacciones
        
    Returns:
        DataFrame con transacciones filtradas y fecha parseada
    """
    filtro = (
        (df["type"] == "settle") &
        (df["status"] == "complete") &
        (df["responsetext"].astype(str).str.upper() == "APROBADA")
    )
    
    df_validas = df[filtro].copy()
    
    # Intentar parsear con formato específico, si falla, parsear automáticamente
    df_validas["time_dt"] = pd.to_datetime(
        df_validas["time"],
        format="%d/%m/%Y %H:%M",
        errors='coerce'
    )
    if df_validas["time_dt"].isna().any():
        df_validas["time_dt"] = pd.to_datetime(df_validas["time"], errors='coerce')
        
    df_validas["fecha_dia"] = df_validas["time_dt"].dt.date
    
    return df_validas

def cargar_liquidacion_afiliado(processor: str, fecha: datetime.date) -> pd.DataFrame:
    """
    Carga y prepara archivo de liquidación de un afiliado.
    
    Args:
        processor: Número de afiliado
        fecha: Fecha a procesar
        
    Returns:
        DataFrame con datos de liquidación filtrados por fecha
        
    Raises:
        FileNotFoundError: Si el archivo del afiliado no existe
    """
    archivo = PATHS['afiliados'] / f"afiliado{processor}.csv"
    if not archivo.exists():
        archivo = PATHS['afiliados'] / f"Afiliado{processor}.csv"
    if not archivo.exists():
        raise FileNotFoundError(f"No se encontró el archivo de liquidación para el afiliado {processor}")
        
    df = pd.read_csv(archivo, encoding='latin1')
    
    df["Fecha"] = pd.to_datetime(df["Fecha"], dayfirst=True, errors='coerce')
    df = df.dropna(subset=["Fecha"])
    df["Fecha"] = df["Fecha"].dt.date
    
    # Intentar buscar el mismo día
    df_fecha = df[df["Fecha"] == fecha]
    if df_fecha.empty:
        # Fallback al día siguiente (liquidación al día siguiente para transacciones de fin de semana o nocturnas)
        from datetime import timedelta
        dia_siguiente = fecha + timedelta(days=1)
        df_fecha = df[df["Fecha"] == dia_siguiente]
        if not df_fecha.empty:
            print(f"  [INFO] Conciliando transacciones de la fecha {fecha} con la liquidación del día siguiente {dia_siguiente} para afiliado {processor}")
            
    return df_fecha

# ============================================================================
# GENERACIÓN DE ARCHIVO BLC
# ============================================================================

def generar_encabezado_blc(fecha: datetime.date, moneda: str) -> str:
    """Genera línea de encabezado para archivo BLC/BL$."""
    fecha_formato = fecha.strftime("%d%m%Y")
    tipo_moneda = "1" if moneda == "DOLARES" else "0"
    prefijo = "BL$" if moneda == "DOLARES" else "BLC"
    return f"0;{prefijo};{fecha_formato};;;{tipo_moneda}\n"

def generar_linea_liquidacion(
    fecha: datetime.date,
    processor: str,
    pago_banco: float,
    moneda: str
) -> str:
    """Genera línea de liquidación principal."""
    fecha_str = fecha.strftime("%Y%m%d")
    cuenta = "1-13-030-02-01-00" if moneda == "DOLARES" else "1-13-030-01-01-00"
    return (
        f"1;{cuenta};;;LIQ{fecha_str} /AFI-{processor} "
        f"COMERCIO ELECTRONICO;{pago_banco:.2f}\n"
    )

def generar_lineas_factura(factura: Dict, processor: str) -> List[str]:
    """
    Genera todas las líneas contables para una factura.
    
    Args:
        factura: Diccionario con datos de la factura
        processor: Número de afiliado
        
    Returns:
        Lista de líneas contables formateadas
    """
    proyecto = factura.get('proyecto', '11-03-07')
    
    consecutivo = str(factura["# Documento"])
    receptor = factura["Nombre Receptor"]
    detalle = f"{consecutivo}//{proyecto}//{receptor}"
    
    monto_sin_iva = factura["Sub Total"]
    comision = calcular_comision_bancaria(factura, processor)
    detalle_comision = f"COM BAN CE {detalle}"
    
    moneda = obtener_config_afiliado(processor, 'moneda')
    
    if moneda == "DOLARES":
        cuenta_8_10_090 = "8-10-090-02-01-00"
        cuenta_1_20_060 = "1-20-060-02-01-00"
    else:
        cuenta_8_10_090 = "8-10-090-01-01-00"
        cuenta_1_20_060 = "1-20-060-01-01-00"
        
    monto_total = factura["Total Factura"]
    comision_showare = monto_total * 0.10
    comision_adicional = monto_total * 0.05
    
    detalle_showare = f"COM SHOWARE {detalle}"
    detalle_adicional = f"COM SER BOL {detalle}"
    
    return [
        f'1;8-10-010-01-10-00;{proyecto};;{detalle};-{monto_sin_iva:.2f}\n',
        f'1;{cuenta_8_10_090};{proyecto};;{detalle};{monto_sin_iva:.2f}\n',
        f'1;{cuenta_1_20_060};{proyecto};;{detalle};-{monto_total:.2f}\n',
        f'1;8-10-020-01-11-00;{proyecto};11-03-07;{detalle_comision};{comision:.2f}\n',
        f'1;8-10-020-01-11-00;{proyecto};11-03-07;{detalle_showare};{comision_showare:.2f}\n',
        f'1;2-30-060-02-35-00;{proyecto};;{detalle_showare};-{comision_showare:.2f}\n',
        f'1;8-10-020-01-11-00;{proyecto};11-03-07;{detalle_adicional};{comision_adicional:.2f}\n',
        f'1;4-30-030-03-00-00;{proyecto};;{detalle_adicional};-{comision_adicional:.2f}\n'
    ]

def escribir_asiento_blc(
    f_out,
    fecha: datetime.date,
    processor: str,
    facturas: List[Dict],
    df_liquidacion: pd.DataFrame,
    monto_total: float
):
    """
    Escribe un asiento contable completo en el archivo BLC.
    
    Args:
        f_out: Archivo de salida
        fecha: Fecha del asiento
        processor: Número de afiliado
        facturas: Lista de facturas procesadas
        df_liquidacion: DataFrame con liquidación del afiliado
        monto_total: Monto total acumulado
    """
    moneda = obtener_config_afiliado(processor, 'moneda')
    
    # Encabezado
    f_out.write(generar_encabezado_blc(fecha, moneda))
    
    # Liquidación principal
    pago_banco = df_liquidacion[
        df_liquidacion["Descripción"].str.strip() == "PAGO EN BANCO SAN JOSE"
    ]["Pagar"].sum()
    f_out.write(generar_linea_liquidacion(fecha, processor, pago_banco, moneda))
    
    # Retención IVA
    monto_iva = monto_total * IVA_RETENCION
    f_out.write(
        f"1;1-21-010-01-02-00;;;RETENCION IVA AFILIADOS;{monto_iva:.2f}\n"
    )
    
    # IVA sobre ajustes (si existe)
    monto_iva_ajuste = df_liquidacion[
        df_liquidacion["Descripción"].str.strip() == "IVA SOBRE AJUSTES"
    ]["Débitos"].sum()
    if monto_iva_ajuste > 0:
        f_out.write(
            f"1;2-30-060-02-13-00;;11-03-07;IVA SOBRE AJUSTES;{monto_iva_ajuste:.2f}\n"
        )
    
    # Servicio mensual (si existe)
    monto_servicio = df_liquidacion[
        df_liquidacion["Descripción"].str.strip() == "SERVICIO MENSUAL ECOMMERC"
    ]["Débitos"].sum()
    if monto_servicio > 0:
        f_out.write(
            f"1;2-30-060-02-13-00;;11-03-07;SERVICIO MENSUAL ECOMMERC;{monto_servicio:.2f}\n"
        )
    
    # Líneas de facturas
    for factura in facturas:
        for linea in generar_lineas_factura(factura, processor):
            f_out.write(linea)

# ============================================================================
# VERIFICACIÓN Y VALIDACIÓN
# ============================================================================

def verificar_montos(
    monto_calculado: float,
    monto_liquidacion: float,
    fecha: datetime.date,
    concepto: str,
    log_lines: List[str],
    facturas: List[Dict]
) -> Tuple[bool, List[str]]:
    """
    Verifica coincidencia entre montos calculados y liquidados.
    
    Args:
        monto_calculado: Monto calculado por el sistema
        monto_liquidacion: Monto en archivo de liquidación
        fecha: Fecha del proceso
        concepto: Descripción del concepto verificado
        log_lines: Lista para agregar mensajes de log
        facturas: Facturas procesadas (para ajustes)
        
    Returns:
        Tupla (todo_ok, lineas_ajuste)
    """
    diferencia = monto_calculado - monto_liquidacion
    ajustes = []
    
    log_lines.append(f"\n--- Verificación de {concepto} ---")
    log_lines.append(f"Monto calculado: {monto_calculado:.2f}")
    log_lines.append(f"Monto liquidado: {monto_liquidacion:.2f}")
    log_lines.append(f"Diferencia: {diferencia:.2f}")
    
    if abs(diferencia) < 1e-9:
        log_lines.append(f"OK: {concepto} coincide exactamente.")
        return True, ajustes
    
    if abs(diferencia) < TOLERANCIA_DIFERENCIA:
        # Diferencia menor, se puede ajustar
        proyecto = "50AUNA-0000"
        if facturas:
            for f in facturas:
                p = f.get('proyecto')
                if p and p != "11-03-07":
                    proyecto = p
                    break
        ajuste = f"1;2-30-060-02-23-00;{proyecto};;AJUSTE NETEO {concepto};{diferencia:.2f}\n"
        ajustes.append(ajuste)
        log_lines.append(f"INFO: Diferencia menor ajustable ({diferencia:.2f})")
        return True, ajustes
    
    # Diferencia significativa - error
    log_lines.append(
        f"ALERTA: INCONSISTENCIA EN {concepto.upper()} - "
        f"diferencia de {diferencia:.2f}"
    )
    return False, ajustes

def procesar_grupo_transacciones(
    fecha: datetime.date,
    processor: str,
    grupo: pd.DataFrame,
    df_colonizado: pd.DataFrame,
    mapa_proyectos: Dict[str, str],
    f_out,
    f_log,
    generar: bool,
    verificar: bool,
    global_faltantes: List[Dict],
    global_descuadradas: List[Dict]
) -> List[str]:
    """
    Procesa un grupo de transacciones (mismo día y afiliado).
    
    Returns:
        Lista de errores encontrados
    """
    errores = []
    log_lines = ["*" * 40, f"Procesando fecha: {fecha}, Afiliado: {processor}"]
    
    print("\n" + "*" * 40)
    print(f"Procesando fecha: {fecha}, Afiliado: {processor}")
    
    # Validar configuración de afiliado
    moneda = obtener_config_afiliado(processor, 'moneda')
    if not moneda:
        msg = f"ADVERTENCIA: Afiliado {processor} sin configuración. Saltando."
        log_lines.append(msg)
        if verificar:
            f_log.write("\n".join(log_lines) + "\n")
        return errores
    
    # Validar facturas
    resultado = validar_facturas_grupo(grupo, df_colonizado, mapa_proyectos)
    
    # Acumular faltantes y descuadradas globales
    global_faltantes.extend(resultado.faltantes)
    global_descuadradas.extend(resultado.descuadradas)
    
    for warning in resultado.warnings:
        print(warning)
        log_lines.append(f"ADVERTENCIA: {warning}")
    
    # Cargar liquidación
    try:
        df_liquidacion = cargar_liquidacion_afiliado(processor, fecha)
    except FileNotFoundError as e:
        msg = f"Error: No se encontró archivo de afiliado {processor}"
        log_lines.append(msg)
        errores.append(f"Fecha {fecha}, Afiliado {processor}: {msg}")
        if verificar:
            f_log.write("\n".join(log_lines) + "\n")
        return errores
    
    monto_pasarela = grupo["amount"].sum()
    monto_liquidado = df_liquidacion[
        df_liquidacion["Descripción"].str.strip() == "FACTURACION"
    ]["Créditos"].sum()
    
    # Validación 1: Pasarela vs Liquidación
    ok_validacion_1 = True
    diferencia_pasarela_liq = abs(monto_pasarela - monto_liquidado)
    if diferencia_pasarela_liq >= 1.0:
        msg = (
            f"ERROR: Monto de pasarela ({monto_pasarela:.2f}) y liquidación del afiliado ({monto_liquidado:.2f}) "
            f"no coinciden para la fecha {fecha} y afiliado {processor}. Dif: {monto_pasarela - monto_liquidado:.2f}"
        )
        print(msg)
        log_lines.append(msg)
        errores.append(msg)
        ok_validacion_1 = False

    # Validación 2: Liquidación vs Facturas
    ok_validacion_2 = True
    if ok_validacion_1:
        if resultado.faltantes or resultado.descuadradas:
            msg = (
                f"ERROR: No se genera el asiento para la fecha {fecha} y afiliado {processor} "
                f"debido a que existen facturas faltantes o descuadradas."
            )
            print(msg)
            log_lines.append(msg)
            errores.append(msg)
            ok_validacion_2 = False
        else:
            diferencia_facturas = abs(monto_liquidado - resultado.monto_acumulado)
            if diferencia_facturas < 1.0:
                log_lines.append(f"INFO: Diferencia de redondeo tolerable ({monto_liquidado - resultado.monto_acumulado:.2f})")
            else:
                msg = (
                    f"ERROR: Existe una factura cuyo monto no corresponde con lo cobrado en la pasarela "
                    f"para la fecha {fecha} y afiliado {processor} (Liquidación: {monto_liquidado:.2f}, Facturado: {resultado.monto_acumulado:.2f})"
                )
                print(msg)
                log_lines.append(msg)
                errores.append(msg)
                ok_validacion_2 = False
                
    continuar_procesamiento = ok_validacion_1 and ok_validacion_2
    
    # Verificar comisiones si todo_ok y verificar está habilitado (informativo para el log)
    if continuar_procesamiento and verificar:
        # Verificar comisiones
        comision_calculada = round(
            sum(
                calcular_comision_bancaria(f, processor)
                for f in resultado.facturas_procesadas
            ),
            2
        )
        comision_liquidada = df_liquidacion[
            df_liquidacion["Descripción"].str.strip() == "COMISION"
        ]["Débitos"].sum()
        
        ok_comision, _ = verificar_montos(
            comision_calculada,
            comision_liquidada,
            fecha,
            "Comisión Bancaria",
            log_lines,
            resultado.facturas_procesadas
        )
    
    # Generar archivo contable
    if generar and continuar_procesamiento:
        log_lines.append("\n--- Escribiendo archivo contable ---")
        escribir_asiento_blc(
            f_out,
            fecha,
            processor,
            resultado.facturas_procesadas,
            df_liquidacion,
            resultado.monto_acumulado
        )
        log_lines.append("--- Fin de escritura ---")
    else:
        log_lines.append("\n--- SE ABORTÓ LA ESCRITURA DEL ASIENTO POR ERRORES DE VALIDACIÓN ---")
    
    if verificar:
        f_log.write("\n".join(log_lines) + "\n")
    
    return errores

# ============================================================================
# VERIFICACIÓN DE ASIENTOS
# ============================================================================

def parsear_asientos_archivo(filepath: Path) -> List[AsientoContable]:
    """
    Lee y parsea asientos contables del archivo BLC.
    
    Args:
        filepath: Ruta al archivo CT
        
    Returns:
        Lista de AsientoContable
    """
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            lines = f.readlines()
    except FileNotFoundError:
        return []
    
    asientos = []
    asiento_actual = None
    
    for line in lines:
        parts = line.strip().split(';')
        if parts[0] == '0':  # Encabezado de asiento
            if asiento_actual:
                asientos.append(asiento_actual)
            asiento_actual = AsientoContable(header=line.strip(), details=[])
        elif parts[0] == '1' and asiento_actual:  # Detalle
            asiento_actual.details.append(line.strip())
    
    if asiento_actual:
        asientos.append(asiento_actual)
    
    return asientos

def calcular_balance_asiento(asiento: AsientoContable) -> Dict[str, Decimal]:
    """
    Calcula los montos por cuenta de un asiento.
    
    Returns:
        Diccionario con montos clave del asiento
    """
    montos = {
        'liq': Decimal('0'),
        'desc_liq': '',
        '1_21': Decimal('0'),
        '1_20': Decimal('0'), # 1-20-060-xx-xx-xx (Total Línea, Débito)
        '8_10': Decimal('0'), # 8-10-020-01-11-00 (Comisión, Crédito)
        '8_10_090': Decimal('0'), # 8-10-090-xx-xx-xx (monto_sin_iva, Crédito)
        '8_10_010': Decimal('0'), # 8-10-010-01-10-00 (monto_sin_iva, Débito)
        '2_30': Decimal('0'), # 2-30-060-02-23-00 (AJUSTE NETEO ASIENTO)
        '2_30_13': Decimal('0'), # 2-30-060-02-13-00 (IVA SOBRE AJUSTES + SERVICIO MENSUAL, Crédito)
        '2_30_35': Decimal('0'), # 2-30-060-02-35-00 (Proveedor Showare, Pasivo/Crédito)
        '4_30': Decimal('0')     # 4-30-030-03-00-00 (Ingresos por Servicios de Boletería, Crédito)
    }
    
    for detail in asiento.details:
        parts = detail.strip().split(';')
        cuenta = parts[1].strip()
        
        try:
            monto_str = parts[-1].strip()
            monto = Decimal(monto_str) if monto_str else Decimal('0')
        except:
            monto = Decimal('0')
        
        # Mapear cuentas a montos
        if cuenta in ('1-13-030-01-01-00', '1-13-030-02-01-00'):
            montos['liq'] = monto
            montos['desc_liq'] = parts[4].strip()
        elif cuenta == '1-21-010-01-02-00':
            montos['1_21'] = monto
        elif cuenta in ('1-20-060-01-01-00', '1-20-060-02-01-00'):
            montos['1_20'] += monto
        elif cuenta == '8-10-020-01-11-00':
            montos['8_10'] += monto
        elif cuenta in ('8-10-090-01-01-00', '8-10-090-02-01-00'):
            montos['8_10_090'] += monto
        elif cuenta == '8-10-010-01-10-00':
            montos['8_10_010'] += monto
        elif cuenta == '2-30-060-02-23-00':
            montos['2_30'] = monto
        elif cuenta == '2-30-060-02-13-00':
            montos['2_30_13'] += monto
        elif cuenta == '2-30-060-02-35-00':
            montos['2_30_35'] += monto
        elif cuenta == '4-30-030-03-00-00':
            montos['4_30'] += monto
    
    return montos

def verificar_asiento(asiento: AsientoContable, index: int, log_handle) -> Optional[Decimal]:
    """
    Verifica balance de un asiento contable.
    
    Returns:
        Diferencia encontrada o None si balancea correctamente
    """
    montos = calcular_balance_asiento(asiento)
    
    # Calcular total esperado (suma de créditos - suma de débitos)
    # El monto 'liq' es el crédito principal que debe balancear con el resto
    # de los movimientos.
    
    # Suma de todos los créditos (excluyendo 'liq' que es el objetivo)
    total_otros_creditos = (
        montos['1_21'] +
        montos['8_10'] +
        montos['8_10_090'] +
        montos['2_30_13']
    )
    
    # Suma de todos los débitos (que son créditos en formato negativo en el archivo plano)
    total_debitos = (
        abs(montos['1_20']) + # 1-20-060 es un débito (valor negativo)
        abs(montos['8_10_010']) + # 8-10-010 es un débito (valor negativo)
        abs(montos['2_30_35']) +  # 2-30-060-02-35-00 (valor negativo)
        abs(montos['4_30'])       # 4-30-030-03-00-00 (valor negativo)
    )
    
    # El 'calculado' representa el monto que debería tener 'liq' para balancear
    # (Débitos - Otros Créditos)
    calculado = total_debitos - total_otros_creditos
    
    # Si hay un ajuste (2-30-060-02-23-00), se aplica a la diferencia
    calculado -= montos['2_30']
    
    diferencia = montos['liq'] - calculado
    
    # Log del resultado
    log_handle.write("*" * 40 + "\n")
    log_handle.write(f"Asiento #{index + 1}: {montos['desc_liq']}\n")
    log_handle.write(f"Monto Global LIQ: {montos['liq']:.2f}\n")
    log_handle.write(f"Monto Calculado: {calculado:.2f}\n")
    log_handle.write(f"Diferencia: {diferencia:.2f}\n")
    
    if abs(diferencia) < TOLERANCIA_DECIMAL:
        log_handle.write("Resultado: OK - Exitoso\n")
        return None
    else:
        log_handle.write("Resultado: ERROR - MONTOS NO COINCIDEN\n")
        return diferencia

def aplicar_ajustes_asientos(filepath: Path, ajustes: List[Tuple[int, Decimal]]):
    """
    Aplica ajustes de balance a asientos contables.
    
    Args:
        filepath: Ruta al archivo CT
        ajustes: Lista de (índice_asiento, diferencia)
    """
    with open(filepath, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    # Agrupar líneas por asiento
    asientos_lines = []
    asiento_actual = []
    
    for line in lines:
        if line.strip().startswith('0;') and asiento_actual:
            asientos_lines.append(asiento_actual)
            asiento_actual = []
        asiento_actual.append(line)
    
    if asiento_actual:
        asientos_lines.append(asiento_actual)
    
    # Aplicar ajustes
    nuevas_lineas = []
    for i, lineas_asiento in enumerate(asientos_lines):
        nuevas_lineas.extend(lineas_asiento)
        
        for i_asiento, diferencia in ajustes:
            if i_asiento == i:
                ajuste = f"1;2-30-060-02-23-00;;;AJUSTE NETEO ASIENTO;{-diferencia:.2f}\n"
                nuevas_lineas.append(ajuste)
                print(f"  - Ajuste de {-diferencia:.2f} en asiento #{i + 1}")
                break
    
    # Escribir archivo ajustado
    with open(filepath, 'w', encoding='utf-8') as f:
        f.writelines(nuevas_lineas)

def verificar_y_ajustar_asientos(filepath: Path, run_logs_dir: Path, timestamp: str) -> Dict[str, Optional[Path]]:
    """
    Verifica asientos, aplica ajustes necesarios y verifica nuevamente.
    
    Returns:
        Diccionario con rutas de logs intermedios y finales
    """
    log_intermedio = run_logs_dir / f"logIntermedio_{timestamp}.txt"
    log_final = run_logs_dir / f"logFinal_{timestamp}.txt"
    
    print(f"\nVerificación intermedia de '{filepath.name}'...")
    
    # Verificación intermedia
    ajustes_necesarios = []
    asientos = parsear_asientos_archivo(filepath)
    
    with open(log_intermedio, 'w', encoding='utf-8') as f_log:
        f_log.write(f"--- Verificación Intermedia de {filepath.name} ---\n\n")
        
        for i, asiento in enumerate(asientos):
            diferencia = verificar_asiento(asiento, i, f_log)
            if diferencia is not None:
                ajustes_necesarios.append((i, diferencia))
        
        f_log.write("\n--- Verificación Intermedia completada ---\n")
    
    print(f"Verificación intermedia completada: '{log_intermedio}'")
    
    # Aplicar ajustes si es necesario
    if ajustes_necesarios:
        print("\nAplicando ajustes para cuadrar asientos...")
        aplicar_ajustes_asientos(filepath, ajustes_necesarios)
        print("Ajustes aplicados.")
    
    # Verificación final
    print(f"\nVerificación final de '{filepath.name}'...")
    asientos = parsear_asientos_archivo(filepath)
    
    with open(log_final, 'w', encoding='utf-8') as f_log:
        f_log.write(f"--- Verificación Final de {filepath.name} ---\n\n")
        
        for i, asiento in enumerate(asientos):
            verificar_asiento(asiento, i, f_log)
        
        f_log.write("\n--- Verificación Final completada ---\n")
    
    print(f"Verificación final completada: '{log_final}'")
    
    return {'intermedio': log_intermedio, 'final': log_final}

# ============================================================================
# LOG RESUMEN
# ============================================================================

def exportar_facturas_pendientes(faltantes: List[Dict], descuadradas: List[Dict], fecha_min: str, fecha_max: str):
    """
    Exporta las transacciones faltantes y descuadradas a un archivo Excel.
    """
    if not faltantes and not descuadradas:
        return
        
    PATHS['facturas_pendientes'].mkdir(parents=True, exist_ok=True)
    filepath = PATHS['facturas_pendientes'] / f"Facturas_Pendientes-{fecha_min}-al-{fecha_max}.xlsx"
    
    print(f"\nGenerando reporte de facturas pendientes en Excel: {filepath.name}")
    
    try:
        # Usar ExcelWriter con openpyxl
        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            if faltantes:
                df_faltantes = pd.DataFrame(faltantes)
                cols = ['id', 'orderid', 'amount', 'time', 'first_name', 'last_name', 'email', 'processor']
                df_faltantes = df_faltantes[[c for c in cols if c in df_faltantes.columns]]
                df_faltantes.to_excel(writer, sheet_name='Facturas Faltantes', index=False)
                
            if descuadradas:
                df_descuadradas = pd.DataFrame(descuadradas)
                cols = ['id', 'orderid', '# Documento', 'monto_pasarela', 'monto_factura', 'diferencia', 'time', 'first_name', 'last_name', 'email', 'processor']
                df_descuadradas = df_descuadradas[[c for c in cols if c in df_descuadradas.columns]]
                df_descuadradas.to_excel(writer, sheet_name='Facturas Descuadradas', index=False)
                
        print(f"Reporte de facturas pendientes creado exitosamente en: {filepath}")
    except Exception as e:
        print(f"Error al generar reporte de facturas pendientes en Excel: {e}")

def generar_log_resumen(
    log_principal: Optional[Path],
    logs_verificacion: Dict,
    run_logs_dir: Path,
    timestamp: str
):
    """Genera log resumen consolidando todos los logs del proceso."""
    if not log_principal:
        print("\nNo se generó log resumen: faltan archivos de log.")
        return
        
    resumen_path = run_logs_dir / f"log_resumen_{timestamp}.txt"
    
    print(f"\nGenerando log resumen: {resumen_path.name}")
    
    try:
        with open(resumen_path, 'w', encoding='utf-8') as f_resumen:
            f_resumen.write(
                f"--- Resumen de Procesamiento - "
                f"{datetime.now().strftime('%Y-%m-%d %H:%M:%S')} ---\n\n"
            )
            
            # 1. Alertas del procesamiento principal
            f_resumen.write("=== 1. ALERTAS Y ADVERTENCIAS ===\n")
            try:
                with open(log_principal, 'r', encoding='utf-8') as f:
                    alertas = [
                        line.strip() for line in f
                        if "ALERTA" in line or "ADVERTENCIA" in line or "ERROR" in line
                    ]
                    if alertas:
                        for alerta in alertas:
                            f_resumen.write(f"• {alerta}\n")
                    else:
                        f_resumen.write("✓ Sin alertas ni advertencias.\n")
            except FileNotFoundError:
                f_resumen.write("✗ ERROR: Log principal no encontrado.\n")
            f_resumen.write("\n")
            
            # 2. Asientos con ajustes
            f_resumen.write("=== 2. ASIENTOS QUE REQUIRIERON AJUSTE ===\n")
            log_intermedio = logs_verificacion.get('intermedio')
            if log_intermedio:
                try:
                    with open(log_intermedio, 'r', encoding='utf-8') as f:
                        errores = []
                        asiento_actual = ""
                        for line in f:
                            if "Asiento #" in line:
                                asiento_actual = line.strip()
                            if "ERROR" in line and "MONTOS NO COINCIDEN" in line:
                                errores.append(asiento_actual)
                        
                        if errores:
                            for error in errores:
                                f_resumen.write(f"• {error}\n")
                        else:
                            f_resumen.write("✓ Todos los asientos balancearon correctamente.\n")
                except FileNotFoundError:
                    f_resumen.write("✗ ERROR: Log intermedio no encontrado.\n")
            else:
                f_resumen.write("✓ No se generó log de ajustes (asiento no creado o omitido).\n")
            f_resumen.write("\n")
            
            # 3. Estado de verificación final
            f_resumen.write("=== 3. VERIFICACIÓN FINAL ===\n")
            log_final = logs_verificacion.get('final')
            if log_final:
                try:
                    with open(log_final, 'r', encoding='utf-8') as f:
                        contenido = f.read()
                        if "ERROR" in contenido and "MONTOS NO COINCIDEN" in contenido:
                            f_resumen.write("✗ ERROR: Persisten errores después de ajustes.\n")
                            errores = []
                            asiento_actual = ""
                            for line in contenido.splitlines():
                                if "Asiento #" in line:
                                    asiento_actual = line.strip()
                                if "ERROR" in line and "MONTOS NO COINCIDEN" in line:
                                    errores.append(asiento_actual)
                            for error in errores:
                                f_resumen.write(f"• {error}\n")
                        else:
                            f_resumen.write("✓ ÉXITO: Todos los asientos cuadrados.\n")
                except FileNotFoundError:
                    f_resumen.write("✗ ERROR: Log final no encontrado.\n")
            else:
                f_resumen.write("✓ No se generó log final (asiento no creado o omitido).\n")
            f_resumen.write("\n")
            
        print(f"Log resumen generado: {resumen_path.name}")
        
    except Exception as e:
        print(f"Error al generar log resumen: {e}")

# ============================================================================
# FUNCIÓN PRINCIPAL
# ============================================================================

def procesar_transacciones(generar: bool = True, verificar: bool = True):
    """
    Función principal del sistema de procesamiento de transacciones.
    
    Flujo completo:
    1. Carga datos de entrada
    2. Filtra transacciones válidas
    3. Agrupa por fecha y afiliado
    4. Valida contra liquidaciones y facturas en Colonizado
    5. Genera archivo BLC
    6. Exporta reporte de facturas pendientes a Excel
    7. Verifica y ajusta asientos contables
    8. Genera logs de auditoría
    
    Args:
        generar: Si True, genera archivo BLC
        verificar: Si True, ejecuta verificaciones y genera logs
    """
    print("=" * 60)
    print("SISTEMA DE PROCESAMIENTO DE TRANSACCIONES (BLC/BL$)")
    print("=" * 60)
    print(f"Modo: {'Generación + ' if generar else ''}{'Verificación' if verificar else ''}")
    print("=" * 60)
    
    # Crear directorios necesarios
    for path in [PATHS['output'], PATHS['logs'], PATHS['facturas_pendientes']]:
        path.mkdir(parents=True, exist_ok=True)
    
    # 1. Cargar datos
    print("\n[1/6] Cargando archivos de entrada...")
    try:
        df_transacciones, df_colonizado, mapa_proyectos = cargar_datos()
        print(f"  [OK] {len(df_transacciones)} transacciones cargadas")
        print(f"  [OK] {len(df_colonizado)} registros en Colonizado")
        print(f"  [OK] {len(mapa_proyectos)} proyectos mapeados desde Auditoría")
    except FileNotFoundError as e:
        print(f"  [ERROR] Archivo no encontrado - {e}")
        return
    
    # 2. Filtrar transacciones válidas
    print("\n[2/6] Filtrando transacciones válidas...")
    df_validas = filtrar_transacciones_validas(df_transacciones)
    
    if df_validas.empty:
        print("  [ERROR] No se encontraron transacciones válidas.")
        return
    
    print(f"  [OK] {len(df_validas)} transacciones válidas encontradas")
    
    # 3. Determinar rango de fechas
    fecha_min = df_validas["time_dt"].min().strftime("%Y%m%d")
    fecha_max = df_validas["time_dt"].max().strftime("%Y%m%d")
    print(f"  [INFO] Período: {fecha_min} al {fecha_max}")
    
    # 4. Preparar archivos de salida
    output_file = None
    log_file = None
    errores_globales = []
    global_faltantes = []
    global_descuadradas = []
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    run_logs_dir = PATHS['logs'] / f"ejecucion_{timestamp}"
    
    if generar:
        output_file = PATHS['output'] / f"BLC-{fecha_min}-al-{fecha_max}.txt"
        print(f"\n[3/6] Archivo BLC: {output_file.name}")
    
    if verificar:
        run_logs_dir.mkdir(parents=True, exist_ok=True)
        log_file = run_logs_dir / f"log_{timestamp}.txt"
        print(f"[3/6] Carpeta de logs: {run_logs_dir.name}")
    
    # 5. Procesar grupos de transacciones
    print("\n[4/6] Procesando transacciones por grupo...")
    grupos = df_validas.groupby(["fecha_dia", "processor"])
    total_grupos = len(grupos)
    
    f_out_context = open(output_file, 'w', encoding='utf-8') if generar else open(os.devnull, 'w')
    f_log_context = open(log_file, 'w', encoding='utf-8') if verificar else open(os.devnull, 'w')
    
    try:
        with f_out_context as f_out, f_log_context as f_log:
            for idx, ((fecha, processor), grupo) in enumerate(grupos, 1):
                print(f"\n  Grupo {idx}/{total_grupos}: {fecha} - Afiliado {processor}")
                
                errores = procesar_grupo_transacciones(
                    fecha=fecha,
                    processor=processor,
                    grupo=grupo,
                    df_colonizado=df_colonizado,
                    mapa_proyectos=mapa_proyectos,
                    f_out=f_out,
                    f_log=f_log,
                    generar=generar,
                    verificar=verificar,
                    global_faltantes=global_faltantes,
                    global_descuadradas=global_descuadradas
                )
                
                errores_globales.extend(errores)
    
    except Exception as e:
        print(f"\n[ERROR] durante procesamiento: {e}")
        import traceback
        traceback.print_exc()
        return
    
    # Exportar reporte Excel de facturas pendientes
    exportar_facturas_pendientes(global_faltantes, global_descuadradas, fecha_min, fecha_max)
    
    # 6. Reportar errores
    if errores_globales:
        print("\n" + "!" * 60)
        print("ERRORES ENCONTRADOS DURANTE LA VERIFICACIÓN:")
        print("!" * 60)
        for error in errores_globales:
            print(f"  * {error}")
    else:
        print("\n[OK] Procesamiento completado sin errores.")
    
    # 7. Verificar y ajustar asientos
    logs_verificacion = {'intermedio': None, 'final': None}
    
    if generar and output_file and output_file.exists():
        print("\n[5/6] Verificando y ajustando asientos contables...")
        logs_verificacion = verificar_y_ajustar_asientos(output_file, run_logs_dir, timestamp)
    
    # 8. Generar log resumen
    if verificar:
        print("\n[6/6] Generando log resumen final...")
        generar_log_resumen(
            log_file,
            logs_verificacion,
            run_logs_dir,
            timestamp
        )
    
    # Resumen final
    print("\n" + "=" * 60)
    print("PROCESAMIENTO FINALIZADO")
    print("=" * 60)
    if generar and output_file:
        print(f"[OK] Archivo BLC generado: {output_file}")
    if verificar and log_file:
        print(f"[OK] Log principal: {log_file}")
        if logs_verificacion['intermedio']:
            print(f"[OK] Log intermedio: {logs_verificacion['intermedio']}")
        if logs_verificacion['final']:
            print(f"[OK] Log final: {logs_verificacion['final']}")
    print("=" * 60)

# ============================================================================
# PUNTO DE ENTRADA
# ============================================================================

if __name__ == "__main__":
    procesar_transacciones(generar=True, verificar=True)