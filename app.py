import base64
import html
import json
import os
import shutil
import time
from datetime import date, datetime, timedelta
import pandas as pd
import streamlit as st

ARCHIVO_DATOS = "inventario_tienda.json"
CARPETA_RESPALDOS = "respaldos"
CARPETA_MEDIA = "media_app"

DIAS_AVISO_VENCIMIENTO_DEF = 5
UMBRAL_STOCK_AMARILLO_DEF = 5.0
UMBRAL_STOCK_ROJO_DEF = 4.0
DIAS_COBERTURA_DEF = 7
TTL_CACHE_NUBE_SEG = 25.0

UNIDADES_MEDIDA_INICIALES = [
    "Unidad",
    "Libra",
    "Paquete",
    "Lata",
    "Bolsa",
    "Caja",
    "Bandeja",
    "Bote",
    "Cartón",
    "Onza",
    "Kilogramo",
    "Litro",
    "Galón",
    "Pieza",
    "Cubeta",
    "Red/Malla",
]
CATEGORIAS_INICIALES = [
    "Pollo fresco",
    "Congelados",
    "Insumos y adobos",
    "Bebidas y empaques",
    "General",
]
TITULOS_PESTANAS_BASE = [
    "➕ Registrar Producto",
    "📋 Inventario",
    "📦 Compra y Reposición",
    "🛒 Registrar Venta",
    "📈 Control de Ventas",
    "📉 Merma y Liquidación",
    "🔔 Notificaciones",
]
PLANTILLA_PRINCIPAL = {
    "nombre": "Plantilla Principal",
    "oscuro": {
        "bg_app": "linear-gradient(180deg, #0D1526 0%, #132038 55%, #172742 100%)",
        "txt_main": "#F1F5F9",
        "h2_color": "#FDE68A",
        "h3_color": "#F8FAFC",
        "strong_color": "#93C5FD",
        "cap_color": "#CBD5E1",
        "metric_bg": "linear-gradient(160deg, #1B2B48 0%, #142138 100%)",
        "metric_bdr": "rgba(125, 165, 224, 0.42)",
        "metric_top": "#FACC15",
        "metric_lbl": "#93C5FD",
        "metric_val": "#F8FAFC",
        "inp_bg": "#213354",
        "inp_bdr": "#38BDF8",
        "form_bg": "#142138",
        "form_bdr": "rgba(125, 165, 224, 0.40)",
        "btn_bg": "linear-gradient(180deg, #1E5FD6 0%, #123F94 100%)",
        "btn_bdr": "#F4B400",
        "banner_bg": "linear-gradient(95deg, #0B3A8D 0%, #1654BE 68%, #F4B400 100%)",
    },
    "claro": {
        "bg_app": "linear-gradient(180deg, #F1F5F9 0%, #FFFFFF 45%, #FFFBEB 100%)",
        "txt_main": "#111827",
        "h2_color": "#072A6E",
        "h3_color": "#111827",
        "strong_color": "#072A6E",
        "cap_color": "#1F2937",
        "metric_bg": "#FFFFFF",
        "metric_bdr": "#111827",
        "metric_top": "#0B3A8D",
        "metric_lbl": "#072A6E",
        "metric_val": "#111827",
        "inp_bg": "#FFFFFF",
        "inp_bdr": "#38BDF8",
        "form_bg": "#FFFFFF",
        "form_bdr": "#38BDF8",
        "btn_bg": "linear-gradient(180deg, #1E5FD6 0%, #123F94 100%)",
        "btn_bdr": "#F4B400",
        "banner_bg": "linear-gradient(95deg, #0B3A8D 0%, #1654BE 68%, #F4B400 100%)",
    },
}

CLAVE_PRINCIPAL = "81754"
CLAVE_EDITOR = "81754"

SECCIONES_CONTRASENA = [
    ("papelera", "Papelera"),
    ("inventario", "Inventario"),
    ("compras", "Compra y Reposición"),
    ("ventas", "Control de Ventas"),
    ("mermas", "Merma y Liquidación"),
    ("notificaciones", "Notificaciones"),
]
OPCIONES_TIEMPO_PAPELERA = {
    "Desactivado": None,
    "1 día": 24.0,
    "3 días": 72.0,
    "7 días": 168.0,
    "15 días": 360.0,
    "30 días": 720.0,
    "Personalizado": "custom",
}
SEGUNDOS_AVISO_RESPALDO = 4


# ==============================================================================
# CONEXIÓN A LA NUBE (GOOGLE SHEETS VÍA SECRETS DE STREAMLIT)
# ==============================================================================
def nube_configurada():
    try:
        nube_cfg = st.secrets.get("nube_sheets", {})
        return bool(
            nube_cfg.get("sheet_id")
            and nube_cfg.get("client_email")
            and nube_cfg.get("private_key")
        )
    except Exception:
        return False


def obtener_cliente_sheets():
    import gspread
    from google.oauth2.service_account import Credentials

    nube_cfg = st.secrets["nube_sheets"]
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    info_cuenta = {
        "type": "service_account",
        "project_id": nube_cfg.get("project_id", ""),
        "private_key_id": nube_cfg.get("private_key_id", ""),
        "private_key": str(nube_cfg["private_key"]).replace("\\n", "\n"),
        "client_email": nube_cfg["client_email"],
        "client_id": nube_cfg.get("client_id", ""),
        "auth_uri": "https://accounts.google.com/o/oauth2/auth",
        "token_uri": "https://oauth2.googleapis.com/token",
    }
    creds = Credentials.from_service_account_info(info_cuenta, scopes=scopes)
    cliente = gspread.authorize(creds)
    hoja = cliente.open_by_key(nube_cfg["sheet_id"]).sheet1
    return hoja


def leer_datos_nube():
    hoja = obtener_cliente_sheets()
    valores = hoja.get_all_values()
    if not valores:
        return None
    fragmentos = [fila[0] for fila in valores if fila and fila[0]]
    texto_json = "".join(fragmentos).strip()
    if not texto_json:
        return None
    return json.loads(texto_json)


def escribir_datos_nube(datos_dict):
    hoja = obtener_cliente_sheets()
    texto_json = json.dumps(datos_dict, ensure_ascii=False)
    tam_bloque = 40000
    bloques = [[texto_json[i:i + tam_bloque]] for i in range(0, len(texto_json), tam_bloque)] or [[""]]
    hoja.clear()
    hoja.update(range_name=f"A1:A{len(bloques)}", values=bloques)


def imagen_a_base64(ruta_imagen):
    if not ruta_imagen or not os.path.exists(ruta_imagen):
        return ""
    with open(ruta_imagen, "rb") as f:
        return base64.b64encode(f.read()).decode("utf-8")


def obtener_ruta_base():
    return os.path.dirname(os.path.abspath(__file__))


def obtener_carpeta_respaldos():
    ruta = os.path.join(obtener_ruta_base(), CARPETA_RESPALDOS)
    os.makedirs(ruta, exist_ok=True)
    return ruta


def obtener_carpeta_media():
    ruta = os.path.join(obtener_ruta_base(), CARPETA_MEDIA)
    os.makedirs(ruta, exist_ok=True)
    return ruta


def crear_respaldo_json():
    carpeta_resp = obtener_carpeta_respaldos()
    sello_tiempo = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    nombre_archivo = f"inventario_respaldo_{sello_tiempo}.json"
    ruta_destino = os.path.join(carpeta_resp, nombre_archivo)

    ruta_origen = os.path.join(obtener_ruta_base(), ARCHIVO_DATOS)
    if os.path.exists(ruta_origen):
        shutil.copy2(ruta_origen, ruta_destino)
    else:
        with open(ruta_destino, "w", encoding="utf-8") as f:
            json.dump(cargar_datos(), f, indent=4, ensure_ascii=False)

    return nombre_archivo, ruta_destino


def obtener_clave_editor(datos):
    val = str(datos.get("clave_editor") or "").strip()
    return val if val else CLAVE_EDITOR


def obtener_clave_seccion(datos, seccion_key):
    claves = datos.get("contrasenas_secciones") or {}
    val = str(claves.get(seccion_key, CLAVE_PRINCIPAL) or "").strip()
    return val if val else CLAVE_PRINCIPAL


def obtener_reglas_inventario(datos):
    cfg = datos.get("config_app") or {}
    reglas = cfg.get("reglas_inventario") or {}
    try:
        dias_aviso = int(reglas.get("dias_aviso_vencimiento", DIAS_AVISO_VENCIMIENTO_DEF))
    except (TypeError, ValueError):
        dias_aviso = DIAS_AVISO_VENCIMIENTO_DEF
    dias_aviso = max(0, dias_aviso)

    try:
        umbral_rojo = float(reglas.get("umbral_stock_rojo", UMBRAL_STOCK_ROJO_DEF))
    except (TypeError, ValueError):
        umbral_rojo = UMBRAL_STOCK_ROJO_DEF
    umbral_rojo = max(0.0, round(umbral_rojo, 2))

    try:
        umbral_amarillo = float(reglas.get("umbral_stock_amarillo", UMBRAL_STOCK_AMARILLO_DEF))
    except (TypeError, ValueError):
        umbral_amarillo = UMBRAL_STOCK_AMARILLO_DEF
    umbral_amarillo = max(umbral_rojo, round(umbral_amarillo, 2))

    try:
        dias_suficiente = int(reglas.get("dias_stock_suficiente", DIAS_COBERTURA_DEF))
    except (TypeError, ValueError):
        dias_suficiente = DIAS_COBERTURA_DEF
    dias_suficiente = max(0, dias_suficiente)

    try:
        dias_surtir = int(reglas.get("dias_aviso_surtir", max(1, dias_suficiente // 2)))
    except (TypeError, ValueError):
        dias_surtir = max(1, dias_suficiente // 2)
    dias_surtir = max(0, dias_surtir)

    try:
        dias_bajo = int(reglas.get("dias_stock_bajo", max(0, dias_surtir - 1)))
    except (TypeError, ValueError):
        dias_bajo = max(0, dias_surtir - 1)
    dias_bajo = max(0, dias_bajo)

    return {
        "dias_aviso_vencimiento": dias_aviso,
        "umbral_stock_rojo": umbral_rojo,
        "umbral_stock_amarillo": umbral_amarillo,
        "dias_stock_suficiente": dias_suficiente,
        "dias_aviso_surtir": dias_surtir,
        "dias_stock_bajo": dias_bajo,
    }


def obtener_regla_producto(prod, reglas_globales):
    umbral_rojo = float(reglas_globales["umbral_stock_rojo"])
    umbral_amarillo = float(reglas_globales["umbral_stock_amarillo"])
    dias_suf = int(reglas_globales["dias_stock_suficiente"])
    dias_sur = int(reglas_globales["dias_aviso_surtir"])
    dias_baj = int(reglas_globales["dias_stock_bajo"])
    forzar_suf = bool(prod.get("forzar_stock_suficiente", False))

    reg_p = prod.get("regla_stock_custom") or {}
    activo_custom = bool(reg_p.get("activo", False))
    if activo_custom:
        try:
            umbral_rojo = max(0.0, round(float(reg_p.get("umbral_rojo", umbral_rojo)), 2))
        except (TypeError, ValueError):
            pass
        try:
            umbral_amarillo = max(umbral_rojo, round(float(reg_p.get("umbral_amarillo", umbral_amarillo)), 2))
        except (TypeError, ValueError):
            pass
        try:
            dias_suf = max(0, int(reg_p.get("dias_suficiente", dias_suf)))
        except (TypeError, ValueError):
            pass
        try:
            dias_sur = max(0, int(reg_p.get("dias_surtir", dias_sur)))
        except (TypeError, ValueError):
            pass
        try:
            dias_baj = max(0, int(reg_p.get("dias_bajo", dias_baj)))
        except (TypeError, ValueError):
            pass

    return {
        "forzar_suficiente": forzar_suf,
        "custom_activo": activo_custom,
        "umbral_rojo": umbral_rojo,
        "umbral_amarillo": umbral_amarillo,
        "dias_suficiente": dias_suf,
        "dias_surtir": dias_sur,
        "dias_stock_bajo": dias_baj,
    }


def preparar_confirmacion_eliminacion(firma_key, sel_valor, conf_key, clave_key, flag_key):
    if st.session_state.get(flag_key):
        st.session_state[conf_key] = False
        st.session_state[clave_key] = ""
        st.session_state[flag_key] = False
        st.session_state[firma_key] = sel_valor
    elif st.session_state.get(firma_key) != sel_valor:
        st.session_state[firma_key] = sel_valor
        st.session_state[conf_key] = False
        st.session_state[clave_key] = ""


def solicitar_limpieza_eliminacion(flag_key):
    st.session_state[flag_key] = True


def mover_a_papelera(datos, tipo_item, item, extra_info=""):
    ahora = datetime.now()
    datos.setdefault("papelera", [])
    datos["papelera"].append({
        "id_papelera": f"pap_{ahora.strftime('%Y%m%d%H%M%S%f')}",
        "tipo": tipo_item,
        "eliminado_en": ahora.strftime("%Y-%m-%d %H:%M"),
        "eliminado_en_iso": ahora.isoformat(),
        "resumen": extra_info,
        "datos_item": item,
    })


def purgar_papelera_vencida(datos):
    cfg_pap = datos.get("papelera_auto_config") or {}
    if not cfg_pap.get("activo", False):
        return 0

    horas_limite = float(cfg_pap.get("horas_limite", 0.0) or 0.0)
    if horas_limite <= 0:
        return 0

    papelera_actual = datos.get("papelera", [])
    if not papelera_actual:
        return 0

    ahora = datetime.now()
    limite_dt = ahora - timedelta(hours=horas_limite)
    conservados = []
    eliminados = 0

    for item in papelera_actual:
        iso_str = item.get("eliminado_en_iso", "")
        dt_item = None
        if iso_str:
            try:
                dt_item = datetime.fromisoformat(str(iso_str))
            except ValueError:
                dt_item = None
        if dt_item is None and item.get("eliminado_en"):
            try:
                dt_item = datetime.strptime(str(item["eliminado_en"])[:16], "%Y-%m-%d %H:%M")
            except ValueError:
                dt_item = None

        if dt_item is not None and dt_item <= limite_dt:
            eliminados += 1
        else:
            conservados.append(item)

    if eliminados > 0:
        datos["papelera"] = conservados
        guardar_datos(datos)

    return eliminados


# ==============================================================================
# SOPORTE DE UNIDADES EQUIVALENTES (PRINCIPAL Y MENOR, EJ. BOLSA <-> LIBRA)
# ==============================================================================
def tiene_equivalencia_activa(prod):
    uni_men = str(prod.get("unidad_menor") or "").strip()
    uni_pri = str(prod.get("unidad") or "").strip()
    try:
        factor = float(prod.get("factor_conversion") or 0.0)
    except (TypeError, ValueError):
        factor = 0.0
    return bool(uni_men and factor > 0 and uni_men.lower() != uni_pri.lower())


def obtener_total_en_unidad_menor(prod):
    if not tiene_equivalencia_activa(prod):
        return None
    normalizar_lotes_producto(prod)
    factor = float(prod.get("factor_conversion") or 0.0)
    cant_pri = sum(
        float(l.get("cantidad", 0.0))
        for l in prod.get("lotes", [])
        if str(l.get("unidad") or prod.get("unidad")).lower() == str(prod.get("unidad")).lower()
    )
    cant_men = sum(
        float(l.get("cantidad", 0.0))
        for l in prod.get("lotes", [])
        if str(l.get("unidad") or "").lower() == str(prod.get("unidad_menor") or "").lower()
    )
    return round(cant_pri * factor + cant_men, 4)


def formatear_cantidad_completa(prod):
    unidad_p = prod.get("unidad", "Unidad")
    cant_num = float(prod.get("cantidad", 0.0))
    base_txt = formatear_cantidad(cant_num, unidad_p)
    if tiene_equivalencia_activa(prod):
        uni_men = prod.get("unidad_menor")
        tot_men = obtener_total_en_unidad_menor(prod)
        if tot_men is not None:
            return f"{base_txt} ({formatear_cantidad(tot_men, uni_men)})"
    return base_txt


def descontar_con_equivalencia(prod, cantidad_pedida, unidad_pedida):
    normalizar_lotes_producto(prod)
    unidad_p = prod.get("unidad", "Unidad")
    uni_men = str(prod.get("unidad_menor") or "").strip()
    try:
        factor = float(prod.get("factor_conversion") or 0.0)
    except (TypeError, ValueError):
        factor = 0.0

    pedida = round(float(cantidad_pedida), 4)
    if pedida <= 0:
        return prod.get("fecha_vencimiento", "") or "Sin fecha"

    es_equiv = tiene_equivalencia_activa(prod)
    u_ped_low = str(unidad_pedida or unidad_p).lower()
    u_pri_low = str(unidad_p).lower()
    u_men_low = uni_men.lower()

    if not es_equiv or u_ped_low == u_pri_low:
        return descontar_de_lotes(prod, pedida)

    restante_men = pedida
    fechas_usadas = []

    lotes_ordenados = sorted(
        prod["lotes"],
        key=lambda l: (
            l.get("fecha_vencimiento") or "9999-12-31",
            l.get("fecha_ingreso") or "",
        )
    )

    for lote in lotes_ordenados:
        if restante_men <= 0:
            break
        if str(lote.get("unidad") or "").lower() == u_men_low:
            disp = round(float(lote.get("cantidad", 0.0)), 4)
            if disp > 0:
                tomado = min(disp, restante_men)
                lote["cantidad"] = round(disp - tomado, 4)
                restante_men = round(restante_men - tomado, 4)
                fechas_usadas.append(lote.get("fecha_vencimiento", "") or "Sin fecha")

    for lote in lotes_ordenados:
        if restante_men <= 0:
            break
        if str(lote.get("unidad") or u_pri_low).lower() == u_pri_low:
            disp_pri = round(float(lote.get("cantidad", 0.0)), 4)
            if disp_pri > 0:
                disp_en_men = round(disp_pri * factor, 4)
                tomado_men = min(disp_en_men, restante_men)
                restante_disp_en_men = round(disp_en_men - tomado_men, 4)
                lote["cantidad"] = round(restante_disp_en_men / factor, 4)
                restante_men = round(restante_men - tomado_men, 4)
                fechas_usadas.append(lote.get("fecha_vencimiento", "") or "Sin fecha")

    prod["lotes"] = [l for l in prod["lotes"] if float(l.get("cantidad", 0.0)) > 0.0001]
    sincronizar_resumen_producto(prod)

    if fechas_usadas:
        unicas = []
        for f in fechas_usadas:
            if f not in unicas:
                unicas.append(f)
        return ", ".join(unicas)
    return prod.get("fecha_vencimiento", "") or "Sin fecha"

def normalizar_lotes_producto(prod):
    unidad = prod.get("unidad", "Unidad")
    cant_total = round(float(prod.get("cantidad", 0.0)), 2)
    fecha_venc = str(prod.get("fecha_vencimiento") or "").strip()
    fecha_reg = prod.get("fecha_registro", date.today().strftime("%Y-%m-%d"))
    estado_prod = prod.get("estado", "Buen estado")
    forzar_suf = bool(prod.get("forzar_stock_suficiente", False))

    lotes = prod.get("lotes")
    if not isinstance(lotes, list):
        lotes = []

    if cant_total <= 0:
        lotes = []
        fecha_venc = ""
    elif not lotes and cant_total > 0:
        lotes = [{
            "id_lote": f"lote_ini_{prod.get('id', datetime.now().strftime('%H%M%S%f'))}",
            "cantidad": cant_total,
            "unidad": unidad,
            "fecha_vencimiento": fecha_venc,
            "fecha_ingreso": fecha_reg,
            "estado": estado_prod,
            "origen": "Inicial",
            "forzar_stock_suficiente": forzar_suf,
        }]
    else:
        for idx, l in enumerate(lotes):
            l.setdefault("id_lote", f"lote_{idx}_{datetime.now().strftime('%H%M%S%f')}")
            l["cantidad"] = round(float(l.get("cantidad", 0.0)), 2)
            l.setdefault("unidad", unidad)
            l["fecha_vencimiento"] = str(l.get("fecha_vencimiento") or "").strip()
            l.setdefault("fecha_ingreso", fecha_reg)
            l.setdefault("estado", estado_prod)
            l.setdefault("origen", "Compra")
            l["forzar_stock_suficiente"] = bool(l.get("forzar_stock_suficiente", forzar_suf))

    prod["fecha_vencimiento"] = fecha_venc
    prod["forzar_stock_suficiente"] = forzar_suf
    prod.setdefault("unidad_menor", "")
    try:
        prod["factor_conversion"] = max(0.0, round(float(prod.get("factor_conversion") or 0.0), 4))
    except (TypeError, ValueError):
        prod["factor_conversion"] = 0.0
    try:
        prod["precio_unidad_menor"] = max(0.0, round(float(prod.get("precio_unidad_menor") or 0.0), 2))
    except (TypeError, ValueError):
        prod["precio_unidad_menor"] = 0.0

    prod.setdefault("regla_stock_custom", {
        "activo": False,
        "umbral_rojo": UMBRAL_STOCK_ROJO_DEF,
        "umbral_amarillo": UMBRAL_STOCK_AMARILLO_DEF,
        "dias_suficiente": DIAS_COBERTURA_DEF,
        "dias_surtir": 3,
        "dias_bajo": 2,
    })
    prod["lotes"] = lotes
    return prod


def sincronizar_resumen_producto(prod):
    normalizar_lotes_producto(prod)
    unidad_p = str(prod.get("unidad", "Unidad")).lower()
    lotes_activos = [l for l in prod["lotes"] if float(l.get("cantidad", 0.0)) > 0]

    total_pri = sum(
        float(l.get("cantidad", 0.0))
        for l in lotes_activos
        if str(l.get("unidad") or unidad_p).lower() == unidad_p
    )
    prod["cantidad"] = round(total_pri, 2)

    if prod["cantidad"] <= 0 and not lotes_activos:
        prod["fecha_vencimiento"] = ""
        prod["estado"] = "Buen estado"
        return

    fechas_validas = [
        str(l.get("fecha_vencimiento") or "").strip()
        for l in lotes_activos
        if str(l.get("fecha_vencimiento") or "").strip()
    ]
    if fechas_validas:
        prod["fecha_vencimiento"] = min(fechas_validas)
    else:
        prod["fecha_vencimiento"] = ""

    if any(l.get("estado") == "Mal estado" for l in lotes_activos):
        prod["estado"] = "Mal estado"
    else:
        prod["estado"] = "Buen estado"


def normalizar_estructura_datos(datos):
    datos.setdefault("productos", [])
    datos.setdefault("compras", [])
    datos.setdefault("ventas", [])
    datos.setdefault("mermas", [])
    datos.setdefault("papelera", [])
    datos.setdefault("papelera_auto_config", {
        "activo": False,
        "modo_etiqueta": "Desactivado",
        "horas_limite": 0.0,
    })
    if not str(datos.get("clave_editor") or "").strip():
        datos["clave_editor"] = CLAVE_EDITOR

    datos.setdefault("contrasenas_secciones", {})
    for k_sec, _ in SECCIONES_CONTRASENA:
        if not str(datos["contrasenas_secciones"].get(k_sec, "")).strip():
            datos["contrasenas_secciones"][k_sec] = CLAVE_PRINCIPAL

    datos.setdefault("categorias", list(CATEGORIAS_INICIALES))
    datos.setdefault("preferencia_tema", "oscuro")
    datos.setdefault("notificaciones_descartadas", [])
    datos.setdefault("config_app", {})

    cfg = datos["config_app"]
    cfg.setdefault("nombre_negocio", "La Casa del Pollo Rey")
    cfg.setdefault("subtitulo_negocio", "Sistema de Inventario · Compras · Ventas")
    cfg.setdefault("ruta_logo", "")
    titulos_cfg = cfg.get("titulos_pestanas")
    if not isinstance(titulos_cfg, list) or len(titulos_cfg) != 7:
        cfg["titulos_pestanas"] = list(TITULOS_PESTANAS_BASE)

    unidades_cfg = cfg.get("unidades_medida")
    if not isinstance(unidades_cfg, list) or not unidades_cfg:
        cfg["unidades_medida"] = list(UNIDADES_MEDIDA_INICIALES)
    else:
        limpias_u = []
        for u in unidades_cfg:
            u_str = str(u or "").strip()
            if u_str and not any(x.lower() == u_str.lower() for x in limpias_u):
                limpias_u.append(u_str)
        cfg["unidades_medida"] = limpias_u or list(UNIDADES_MEDIDA_INICIALES)

    reglas_cfg = cfg.get("reglas_inventario")
    if not isinstance(reglas_cfg, dict):
        reglas_cfg = {}
    reglas_cfg.setdefault("dias_aviso_vencimiento", DIAS_AVISO_VENCIMIENTO_DEF)
    reglas_cfg.setdefault("umbral_stock_rojo", UMBRAL_STOCK_ROJO_DEF)
    reglas_cfg.setdefault("umbral_stock_amarillo", UMBRAL_STOCK_AMARILLO_DEF)
    reglas_cfg.setdefault("dias_stock_suficiente", DIAS_COBERTURA_DEF)
    reglas_cfg.setdefault("dias_aviso_surtir", 3)
    reglas_cfg.setdefault("dias_stock_bajo", 2)
    cfg["reglas_inventario"] = reglas_cfg

    plantillas = cfg.get("plantillas")
    if not isinstance(plantillas, dict) or "Plantilla Principal" not in plantillas:
        plantillas = {"Plantilla Principal": PLANTILLA_PRINCIPAL}
        cfg["plantillas"] = plantillas
    if cfg.get("plantilla_activa") not in plantillas:
        cfg["plantilla_activa"] = "Plantilla Principal"

    if datos["preferencia_tema"] not in ("oscuro", "claro"):
        datos["preferencia_tema"] = "oscuro"

    if not datos["categorias"]:
        datos["categorias"] = ["General"]
    elif "General" not in datos["categorias"]:
        datos["categorias"].append("General")

    for idx, p in enumerate(datos["productos"]):
        if "id" not in p:
            p["id"] = f"prod_leg_{idx}_{datetime.now().strftime('%H%M%S%f')}"
        p.setdefault("unidad", cfg["unidades_medida"][0])
        p.setdefault("estado", "Buen estado")
        p.setdefault("categoria", "General")
        p.setdefault("forzar_stock_suficiente", False)
        p.setdefault("unidad_menor", "")
        p.setdefault("factor_conversion", 0.0)
        p.setdefault("precio_unidad_menor", 0.0)
        p.setdefault("regla_stock_custom", {
            "activo": False,
            "umbral_rojo": reglas_cfg["umbral_stock_rojo"],
            "umbral_amarillo": reglas_cfg["umbral_stock_amarillo"],
            "dias_suficiente": reglas_cfg["dias_stock_suficiente"],
            "dias_surtir": reglas_cfg["dias_aviso_surtir"],
            "dias_bajo": reglas_cfg["dias_stock_bajo"],
        })
        if p["categoria"] not in datos["categorias"]:
            datos["categorias"].append(p["categoria"])
        if p["unidad"] not in cfg["unidades_medida"]:
            cfg["unidades_medida"].append(p["unidad"])
        normalizar_lotes_producto(p)

    for idx, c in enumerate(datos["compras"]):
        if "id" not in c:
            c["id"] = f"comp_leg_{idx}_{datetime.now().strftime('%H%M%S%f')}"
        c.setdefault("unidad", cfg["unidades_medida"][0])
        c.setdefault("categoria", "General")

    for idx, v in enumerate(datos["ventas"]):
        if "id" not in v:
            v["id"] = f"vta_leg_{idx}_{datetime.now().strftime('%H%M%S%f')}"
        v.setdefault("unidad", cfg["unidades_medida"][0])
        v.setdefault("hora", "00:00")
        v.setdefault("caducidad_lote", "Sin registro")

    for idx, m in enumerate(datos["mermas"]):
        if "id" not in m:
            m["id"] = f"merma_leg_{idx}_{datetime.now().strftime('%H%M%S%f')}"
        m.setdefault("tipo_registro", "Merma / Vencido")
        m.setdefault("unidad", cfg["unidades_medida"][0])
        m.setdefault("hora", "00:00")
        m.setdefault("caducidad_lote", "Sin registro")

    return datos


def cargar_datos():
    datos_iniciales = normalizar_estructura_datos({
        "productos": [],
        "compras": [],
        "ventas": [],
        "mermas": [],
        "papelera": [],
        "papelera_auto_config": {
            "activo": False,
            "modo_etiqueta": "Desactivado",
            "horas_limite": 0.0,
        },
        "clave_editor": CLAVE_EDITOR,
        "contrasenas_secciones": {k: CLAVE_PRINCIPAL for k, _ in SECCIONES_CONTRASENA},
        "categorias": list(CATEGORIAS_INICIALES),
        "preferencia_tema": "oscuro",
        "notificaciones_descartadas": [],
        "config_app": {
            "nombre_negocio": "La Casa del Pollo Rey",
            "subtitulo_negocio": "Sistema de Inventario · Compras · Ventas",
            "ruta_logo": "",
            "titulos_pestanas": list(TITULOS_PESTANAS_BASE),
            "unidades_medida": list(UNIDADES_MEDIDA_INICIALES),
            "reglas_inventario": {
                "dias_aviso_vencimiento": DIAS_AVISO_VENCIMIENTO_DEF,
                "umbral_stock_rojo": UMBRAL_STOCK_ROJO_DEF,
                "umbral_stock_amarillo": UMBRAL_STOCK_AMARILLO_DEF,
                "dias_stock_suficiente": DIAS_COBERTURA_DEF,
                "dias_aviso_surtir": 3,
                "dias_stock_bajo": 2,
            },
            "plantilla_activa": "Plantilla Principal",
            "plantillas": {"Plantilla Principal": PLANTILLA_PRINCIPAL},
        },
    })

    if nube_configurada():
        cache_actual = st.session_state.get("cache_datos_nube")
        cache_ts = float(st.session_state.get("cache_datos_nube_ts", 0.0) or 0.0)
        if isinstance(cache_actual, dict) and (time.time() - cache_ts) < TTL_CACHE_NUBE_SEG:
            return cache_actual
        try:
            datos_nube = leer_datos_nube()
            if isinstance(datos_nube, dict):
                normalizados = normalizar_estructura_datos(datos_nube)
                st.session_state["cache_datos_nube"] = normalizados
                st.session_state["cache_datos_nube_ts"] = time.time()
                st.session_state["nube_lectura_ok"] = True
                st.session_state["error_nube_msg"] = ""
                return normalizados

            st.session_state["nube_lectura_ok"] = True
            if isinstance(cache_actual, dict):
                return cache_actual
            if os.path.exists(ARCHIVO_DATOS):
                with open(ARCHIVO_DATOS, "r", encoding="utf-8") as f:
                    return normalizar_estructura_datos(json.load(f))
            return datos_iniciales
        except Exception as e:
            st.session_state["nube_lectura_ok"] = False
            st.session_state["error_nube_msg"] = f"Nube: {e}"
            if isinstance(cache_actual, dict):
                return cache_actual
            if os.path.exists(ARCHIVO_DATOS):
                try:
                    with open(ARCHIVO_DATOS, "r", encoding="utf-8") as f:
                        datos_loc = normalizar_estructura_datos(json.load(f))
                    if datos_loc.get("productos") or datos_loc.get("ventas") or datos_loc.get("compras"):
                        return datos_loc
                except Exception:
                    pass
            return datos_iniciales

    if not os.path.exists(ARCHIVO_DATOS):
        guardar_datos(datos_iniciales)
        return datos_iniciales

    with open(ARCHIVO_DATOS, "r", encoding="utf-8") as f:
        datos = json.load(f)

    return normalizar_estructura_datos(datos)


def guardar_datos(datos):
    normalizar_estructura_datos(datos)
    if nube_configurada():
        if st.session_state.get("nube_lectura_ok", True):
            try:
                escribir_datos_nube(datos)
                st.session_state["cache_datos_nube"] = datos
                st.session_state["cache_datos_nube_ts"] = time.time()
                st.session_state["error_nube_msg"] = ""
            except Exception as e:
                st.session_state["error_nube_msg"] = f"Nube: {e}"
        else:
            st.session_state["error_nube_msg"] = (
                "No se guardó en la nube porque falló la conexión inicial; "
                "revisa Secrets o reinicia la app antes de hacer cambios."
            )
    try:
        with open(ARCHIVO_DATOS, "w", encoding="utf-8") as f:
            json.dump(datos, f, indent=4, ensure_ascii=False)
    except Exception:
        pass


def calcular_dias_restantes(fecha_venc_str):
    if not fecha_venc_str:
        return None
    try:
        fecha_venc = datetime.strptime(str(fecha_venc_str)[:10], "%Y-%m-%d").date()
        return (fecha_venc - date.today()).days
    except ValueError:
        return None


def fmt_num(valor):
    num = round(float(valor), 2)
    if num.is_integer():
        return str(int(num))
    return f"{num:.2f}".rstrip("0").rstrip(".")


def fmt_quetzales(valor):
    return f"Q{float(valor or 0.0):.2f}"


def obtener_paleta_activa(cfg_app, modo_oscuro=True):
    plantillas = cfg_app.get("plantillas") or {"Plantilla Principal": PLANTILLA_PRINCIPAL}
    activa_nombre = cfg_app.get("plantilla_activa", "Plantilla Principal")
    plantilla = plantillas.get(activa_nombre) or plantillas.get("Plantilla Principal") or PLANTILLA_PRINCIPAL
    modo_key = "oscuro" if modo_oscuro else "claro"
    base_modo = PLANTILLA_PRINCIPAL[modo_key]
    merged = dict(base_modo)
    merged.update(plantilla.get(modo_key) or {})
    return merged


def tarjeta_metrica(etiqueta, valor, modo_oscuro=True, paleta=None):
    pal = paleta or obtener_paleta_activa({}, modo_oscuro=modo_oscuro)
    card_bg = pal["metric_bg"]
    card_bdr = pal["metric_bdr"]
    card_top = pal["metric_top"]
    lbl_col = pal["metric_lbl"]
    val_col = pal["metric_val"]

    html_card = f"""
    <div translate="no" class="notranslate" style="background:{card_bg}; border:1.5px solid {card_bdr}; border-top:3.5px solid {card_top}; border-radius:12px; padding:10px 14px; box-shadow:0 6px 16px rgba(0,0,0,0.14); margin-bottom:10px;">
        <div style="color:{lbl_col}; font-family:'Space Grotesk',sans-serif; font-weight:600; font-size:0.84rem; margin-bottom:4px;">{html.escape(str(etiqueta))}</div>
        <div translate="no" class="notranslate" style="color:{val_col}; font-family:'Montserrat',sans-serif; font-weight:700; font-size:1.35rem; line-height:1.2;">{html.escape(str(valor))}</div>
    </div>
    """
    st.markdown(html_card, unsafe_allow_html=True)


def formatear_cantidad(cantidad, unidad):
    return f"{fmt_num(cantidad)} {unidad}"


def clasificar_vencimiento_lote(lote, fallback_estado="Buen estado", dias_aviso=DIAS_AVISO_VENCIMIENTO_DEF):
    if lote.get("estado", fallback_estado) == "Mal estado":
        return "Vencido / Mal estado"
    fecha_str = str(lote.get("fecha_vencimiento") or "").strip()
    if not fecha_str:
        return "Sin fecha"
    dias = calcular_dias_restantes(fecha_str)
    if dias is None:
        return "Sin fecha"
    if dias < 0:
        return "Vencido"
    if dias <= int(dias_aviso):
        return "Próximo a vencer"
    return "Buen estado"


def clasificar_vencimiento(prod, dias_aviso=DIAS_AVISO_VENCIMIENTO_DEF):
    normalizar_lotes_producto(prod)
    lotes_activos = [l for l in prod["lotes"] if float(l.get("cantidad", 0.0)) > 0]
    if not lotes_activos:
        if prod.get("estado") == "Mal estado":
            return "Vencido / Mal estado"
        fecha_str = str(prod.get("fecha_vencimiento") or "").strip()
        if not fecha_str:
            return "Sin fecha"
        dias = calcular_dias_restantes(fecha_str)
        if dias is None:
            return "Sin fecha"
        if dias < 0:
            return "Vencido"
        if dias <= int(dias_aviso):
            return "Próximo a vencer"
        return "Buen estado"

    situaciones = [
        clasificar_vencimiento_lote(l, prod.get("estado", "Buen estado"), dias_aviso=dias_aviso)
        for l in lotes_activos
    ]
    if "Vencido / Mal estado" in situaciones:
        return "Vencido / Mal estado"
    if "Vencido" in situaciones:
        return "Vencido"
    if "Próximo a vencer" in situaciones:
        return "Próximo a vencer"
    if all(s == "Sin fecha" for s in situaciones):
        return "Sin fecha"
    return "Buen estado"


def clasificar_stock(
    cantidad,
    umbral_rojo=UMBRAL_STOCK_ROJO_DEF,
    umbral_amarillo=UMBRAL_STOCK_AMARILLO_DEF,
    forzar_suficiente=False,
    prod=None,
    reglas_globales=None,
):
    if prod is not None and reglas_globales is not None:
        reg_p = obtener_regla_producto(prod, reglas_globales)
        if reg_p["forzar_suficiente"]:
            return "Stock suficiente"
        cant = float(cantidad or 0.0)
        u_rojo = float(reg_p["umbral_rojo"])
        u_amarillo = float(reg_p["umbral_amarillo"])
        if cant <= u_rojo:
            return "Poco producto"
        if cant <= u_amarillo:
            return "Por surtir pronto"
        return "Stock suficiente"

    if bool(forzar_suficiente):
        return "Stock suficiente"
    cant = float(cantidad or 0.0)
    if cant <= float(umbral_rojo):
        return "Poco producto"
    if cant <= float(umbral_amarillo):
        return "Por surtir pronto"
    return "Stock suficiente"


def descontar_de_lotes(prod, cantidad_a_descontar):
    normalizar_lotes_producto(prod)
    unidad_p = prod.get("unidad", "Unidad")
    restante = round(float(cantidad_a_descontar), 2)
    fechas_usadas = []

    lotes_ordenados = sorted(
        prod["lotes"],
        key=lambda l: (
            l.get("fecha_vencimiento") or "9999-12-31",
            l.get("fecha_ingreso") or "",
        )
    )
    for lote in lotes_ordenados:
        if restante <= 0:
            break
        disp_lote = round(float(lote.get("cantidad", 0.0)), 2)
        if disp_lote > 0:
            tomado = min(disp_lote, restante)
            lote["cantidad"] = round(disp_lote - tomado, 2)
            restante = round(restante - tomado, 2)

            cad_lote = lote.get("fecha_vencimiento", "") or "Sin fecha"
            if len(lotes_ordenados) > 1 and tomado < cantidad_a_descontar:
                fechas_usadas.append(f"{cad_lote} {formatear_cantidad(tomado, unidad_p)}")
            else:
                fechas_usadas.append(cad_lote)

    prod["lotes"] = [l for l in prod["lotes"] if float(l.get("cantidad", 0.0)) > 0]
    sincronizar_resumen_producto(prod)

    if fechas_usadas:
        unicas_sin_cant = [f.split(" ")[0] for f in fechas_usadas]
        if len(set(unicas_sin_cant)) == 1 and len(fechas_usadas) == 1:
            return unicas_sin_cant[0]
        return ", ".join(fechas_usadas)
    return prod.get("fecha_vencimiento", "") or "Sin fecha"


def estilo_resaltado_estado(situacion, modo_oscuro=True):
    situacion = str(situacion or "").strip()

    if modo_oscuro:
        if situacion in ("Buen estado", "Stock suficiente", "Reciente", "Buen estado / Rebaja"):
            return "rgba(22, 163, 74, 0.34)", "#F8FAFC"
        if situacion in ("Próximo a vencer", "Por surtir pronto"):
            return "rgba(217, 119, 6, 0.38)", "#FEF9C3"
        if situacion in ("Vencido", "Vencido / Mal estado", "Poco producto", "Merma / Vencido", "Nuevo ingreso en mal estado"):
            return "rgba(220, 38, 38, 0.38)", "#FEF2F2"
        return "rgba(56, 189, 248, 0.14)", "#F1F5F9"

    if situacion in ("Buen estado", "Stock suficiente", "Reciente", "Buen estado / Rebaja"):
        return "#BBF7D0", "#111827"
    if situacion in ("Próximo a vencer", "Por surtir pronto"):
        return "#FEF08A", "#111827"
    if situacion in ("Vencido", "Vencido / Mal estado", "Poco producto", "Merma / Vencido", "Nuevo ingreso en mal estado"):
        return "#FECACA", "#111827"
    return "#F1F5F9", "#111827"


def preparar_df_enumerado(df_visible):
    df_num = df_visible.copy().reset_index(drop=True)
    df_num.insert(0, "#", [str(i + 1) for i in range(len(df_num))])
    return df_num


def renderizar_tabla_moderna(df_visible, modo_oscuro=True, estilos_celdas=None, enumerar=True):
    if df_visible.empty:
        return

    df_tabla = preparar_df_enumerado(df_visible) if enumerar else df_visible.reset_index(drop=True)

    if modo_oscuro:
        wrap_bg = "linear-gradient(180deg, #14233C 0%, #0F1A2E 100%)"
        hdr_bg = "linear-gradient(180deg, #1B2E4E 0%, #14233C 100%)"
        hdr_fg = "#E2E8F0"
        row_bg = "#132138"
        row_alt_bg = "#172742"
        cell_fg = "#F1F5F9"
        num_fg = "#93C5FD"
        bdr_color = "#38BDF8"
    else:
        wrap_bg = "#FFFFFF"
        hdr_bg = "#E2E8F0"
        hdr_fg = "#111827"
        row_bg = "#FFFFFF"
        row_alt_bg = "#F8FAFC"
        cell_fg = "#111827"
        num_fg = "#1E40AF"
        bdr_color = "#38BDF8"

    ths = [
        f"<th translate='no' class='notranslate' style='background:{hdr_bg}; color:{hdr_fg}; border:1px solid {bdr_color}; padding:6px 10px; text-align:left; font-weight:700; font-size:0.82rem; letter-spacing:0.01em; white-space:nowrap;'>{html.escape(str(col))}</th>"
        for col in df_tabla.columns
    ]

    trs = []
    for r_idx, (_, row) in enumerate(df_tabla.iterrows()):
        base_bg = row_bg if r_idx % 2 == 0 else row_alt_bg
        tds = []
        for col in df_tabla.columns:
            val = row[col]
            txt = "" if pd.isna(val) else str(val)
            bg_cell = base_bg
            fg_cell = num_fg if col == "#" else cell_fg
            fw_cell = "600" if col == "#" else "500"

            if (
                estilos_celdas is not None
                and col != "#"
                and r_idx in estilos_celdas.index
                and col in estilos_celdas.columns
            ):
                regla = str(estilos_celdas.loc[r_idx, col] or "")
                if regla:
                    for parte in regla.split(";"):
                        parte = parte.strip()
                        if parte.startswith("background-color:"):
                            bg_cell = parte.split(":", 1)[1].strip()
                        elif parte.startswith("color:"):
                            fg_cell = parte.split(":", 1)[1].strip()
                        elif parte.startswith("font-weight:"):
                            fw_cell = parte.split(":", 1)[1].strip()

            tds.append(
                f"<td translate='no' class='notranslate' style='background:{bg_cell}; color:{fg_cell}; border:1px solid {bdr_color}; padding:6px 10px; font-weight:{fw_cell}; font-size:0.84rem; line-height:1.25; white-space:nowrap;'>{html.escape(txt)}</td>"
            )
        trs.append(f"<tr>{''.join(tds)}</tr>")

    tabla_html = f"""
    <div translate="no" class="notranslate" style="width:100%; overflow-x:auto; background:{wrap_bg}; border:1.5px solid {bdr_color}; border-radius:10px; box-shadow:0 5px 14px rgba(0,0,0,0.14); margin:4px 0 10px 0;">
        <table style="width:100%; border-collapse:collapse; margin:0; font-family:'Inter',sans-serif;">
            <thead><tr>{''.join(ths)}</tr></thead>
            <tbody>{''.join(trs)}</tbody>
        </table>
    </div>
    """
    st.markdown(tabla_html, unsafe_allow_html=True)


def estilizar_celdas_inventario(df_visible, situaciones_cad, niveles_stock, modo_oscuro=True):
    estilos = pd.DataFrame("", index=df_visible.index, columns=df_visible.columns)
    if "Caducidad" in df_visible.columns:
        col_cad = df_visible.columns.get_loc("Caducidad")
        for i, sit in enumerate(situaciones_cad):
            bg, fg = estilo_resaltado_estado(sit, modo_oscuro=modo_oscuro)
            estilos.iloc[i, col_cad] = f"background-color: {bg}; color: {fg}; font-weight: 600;"
    if "Stock" in df_visible.columns:
        col_stk = df_visible.columns.get_loc("Stock")
        for i, niv in enumerate(niveles_stock):
            bg, fg = estilo_resaltado_estado(niv, modo_oscuro=modo_oscuro)
            estilos.iloc[i, col_stk] = f"background-color: {bg}; color: {fg}; font-weight: 600;"
    return estilos


def estilizar_celdas_estado(df_visible, situaciones_cad, niveles_stock, modo_oscuro=True):
    estilos = pd.DataFrame("", index=df_visible.index, columns=df_visible.columns)
    if "Estado" in df_visible.columns:
        col_est = df_visible.columns.get_loc("Estado")
        for i, sit in enumerate(situaciones_cad):
            bg, fg = estilo_resaltado_estado(sit, modo_oscuro=modo_oscuro)
            estilos.iloc[i, col_est] = f"background-color: {bg}; color: {fg}; font-weight: 600;"
    if "Nivel Stock" in df_visible.columns:
        col_ns = df_visible.columns.get_loc("Nivel Stock")
        for i, niv in enumerate(niveles_stock):
            bg, fg = estilo_resaltado_estado(niv, modo_oscuro=modo_oscuro)
            estilos.iloc[i, col_ns] = f"background-color: {bg}; color: {fg}; font-weight: 600;"
    return estilos


def estilizar_tabla_reposicion(df_visible, niveles_stock, modo_oscuro=True):
    estilos = pd.DataFrame("", index=df_visible.index, columns=df_visible.columns)
    for i, niv in enumerate(niveles_stock):
        bg, fg = estilo_resaltado_estado(niv, modo_oscuro=modo_oscuro)
        estilos.iloc[i, :] = f"background-color: {bg}; color: {fg}; font-weight: 600;"
    return estilos


def estilizar_notificaciones(df_visible, prioridades, modo_oscuro=True):
    estilos = pd.DataFrame("", index=df_visible.index, columns=df_visible.columns)
    for i, prio in enumerate(prioridades):
        bg, fg = estilo_resaltado_estado(prio, modo_oscuro=modo_oscuro)
        estilos.iloc[i, :] = f"background-color: {bg}; color: {fg}; font-weight: 600;"
    if "Alerta" in df_visible.columns:
        col_alerta = df_visible.columns.get_loc("Alerta")
        for i, prio in enumerate(prioridades):
            bg, fg = estilo_resaltado_estado(prio, modo_oscuro=modo_oscuro)
            estilos.iloc[i, col_alerta] = f"background-color: {bg}; color: {fg}; font-weight: 700;"
    return estilos


def estilizar_mermas(df_visible, tipos_reg, modo_oscuro=True):
    estilos = pd.DataFrame("", index=df_visible.index, columns=df_visible.columns)
    if "Tipo" in df_visible.columns:
        col_tipo = df_visible.columns.get_loc("Tipo")
        for i, t in enumerate(tipos_reg):
            bg, fg = estilo_resaltado_estado(t, modo_oscuro=modo_oscuro)
            estilos.iloc[i, col_tipo] = f"background-color: {bg}; color: {fg}; font-weight: 700;"
    return estilos


def aplicar_css_tema(modo_oscuro: bool, paleta: dict):
    bg_app = paleta["bg_app"]
    txt_main = paleta["txt_main"]
    h2_color = paleta["h2_color"]
    h3_color = paleta["h3_color"]
    strong_color = paleta["strong_color"]
    cap_color = paleta["cap_color"]
    metric_bg = paleta["metric_bg"]
    metric_bdr = paleta["metric_bdr"]
    metric_top = paleta["metric_top"]
    metric_lbl = paleta["metric_lbl"]
    metric_val = paleta["metric_val"]
    inp_bg = paleta["inp_bg"]
    inp_bdr = paleta["inp_bdr"]
    form_bg = paleta["form_bg"]
    form_bdr = paleta["form_bdr"]
    btn_bg = paleta["btn_bg"]
    btn_bdr = paleta["btn_bdr"]

    if modo_oscuro:
        chip_bg = "linear-gradient(135deg, rgba(30, 58, 138, 0.52), rgba(37, 99, 235, 0.28))"
        chip_txt = "#FDE68A"
        chip_bdr = "rgba(147, 197, 253, 0.55)"
        hueco_bg = "#142138"
        step_bg = "linear-gradient(180deg, #254E8A 0%, #183663 100%)"
        step_fg = "#F8FAFC"
        step_bdr = "#38BDF8"
        vacio_bg = "linear-gradient(160deg, #1A2B47 0%, #132036 100%)"
        vacio_bdr = "#38BDF8"
        vacio_txt = "#F8FAFC"
        vacio_sub = "#E2E8F0"
        sec_pap_bg = "linear-gradient(180deg, #162540 0%, #111D33 100%)"
        sec_pap_bdr = "rgba(56, 189, 248, 0.45)"
    else:
        chip_bg = "#FEF08A"
        chip_txt = "#111827"
        chip_bdr = "#111827"
        hueco_bg = "#FFFFFF"
        step_bg = "linear-gradient(180deg, #E0F2FE 0%, #BAE6FD 100%)"
        step_fg = "#111827"
        step_bdr = "#38BDF8"
        vacio_bg = "#FFFFFF"
        vacio_bdr = "#38BDF8"
        vacio_txt = "#072A6E"
        vacio_sub = "#111827"
        sec_pap_bg = "#F8FAFC"
        sec_pap_bdr = "#38BDF8"

    css = f"""
    <style>
    div[data-testid="InputInstructions"],
    div[data-testid="stNumberInput"] [data-testid="InputInstructions"],
    div[data-testid="stTextInput"] [data-testid="InputInstructions"],
    div[data-testid="stNumberInput"] small,
    div[data-testid="stTextInput"] small {{
        display: none !important;
        visibility: hidden !important;
        height: 0 !important;
        width: 0 !important;
        overflow: hidden !important;
    }}

    .stApp,
    div[data-testid="stAppViewContainer"],
    section.main,
    div.block-container,
    section[data-testid="stSidebar"] > div {{
        background: {bg_app} !important;
        color: {txt_main};
        font-family: 'Inter', sans-serif;
    }}
    h1 {{
        font-family: 'Montserrat', sans-serif !important;
        font-size: 1.55rem !important;
        font-weight: 700 !important;
        color: {metric_val};
        letter-spacing: -0.015em;
        margin-bottom: 0.25rem !important;
    }}
    h2 {{
        font-family: 'Outfit', sans-serif !important;
        font-size: 1.22rem !important;
        font-weight: 600 !important;
        color: {h2_color};
        letter-spacing: -0.01em;
    }}
    h3 {{
        font-family: 'Outfit', sans-serif !important;
        font-size: 1.06rem !important;
        font-weight: 600 !important;
        color: {h3_color};
        letter-spacing: -0.01em;
    }}
    h4, p, span, label, .stMarkdown {{
        font-family: 'Inter', sans-serif;
        color: {txt_main};
    }}
    .stMarkdown strong {{
        font-family: 'Outfit', sans-serif !important;
        font-size: 1.0rem !important;
        font-weight: 600 !important;
        color: {strong_color};
    }}
    .stCaption {{
        color: {cap_color} !important;
        font-size: 0.9rem !important;
        font-family: 'Inter', sans-serif !important;
    }}

    .header-simetrico {{
        display: flex;
        align-items: center;
        gap: 16px;
        min-height: 128px;
        width: 100%;
    }}
    .logo-marco {{
        height: 128px;
        width: 128px;
        min-width: 128px;
        padding: 6px;
        border-radius: 14px;
        border: 2.5px solid #F4B400;
        box-shadow: 0 8px 20px rgba(0, 0, 0, 0.28);
        display: flex;
        align-items: center;
        justify-content: center;
        background-color: #FFFFFF;
        box-sizing: border-box;
    }}
    .logo-marco img {{
        max-height: 100%;
        max-width: 100%;
        width: auto;
        height: auto;
        object-fit: contain;
        image-rendering: auto;
        display: block;
    }}
    .pollo-rey-banner {{
        background: {paleta["banner_bg"]};
        border-radius: 16px;
        padding: 12px 22px;
        border: 2.5px solid #F4B400;
        box-shadow: 0 8px 20px rgba(0, 0, 0, 0.28), inset 0 1px 0 rgba(255, 255, 255, 0.22);
        min-height: 128px;
        flex: 1;
        box-sizing: border-box;
        display: flex;
        flex-direction: column;
        justify-content: center;
    }}
    .pollo-rey-titulo {{
        font-family: 'Montserrat', sans-serif !important;
        font-size: 2.15rem !important;
        font-weight: 800 !important;
        color: #FFFFFF !important;
        margin: 0;
        line-height: 1.08;
        letter-spacing: -0.02em;
        text-shadow: 0 2px 6px rgba(0, 0, 0, 0.30);
    }}
    .pollo-rey-sub {{
        display: inline-block;
        width: fit-content;
        margin-top: 6px;
        background-color: #FFD633;
        color: #0B3A8D !important;
        font-family: 'Space Grotesk', sans-serif !important;
        font-weight: 700;
        font-size: 0.74rem;
        padding: 2px 10px;
        border-radius: 999px;
        border-left: 4px solid #D62828;
    }}

    div.st-key-btn_toggle_sidebar button,
    div.st-key-btn_badge_notif button,
    div.st-key-btn_alternar_tema button,
    div.st-key-btn_actualizar_nube button {{
        min-height: 40px !important;
        height: auto !important;
        max-height: none !important;
        border-radius: 10px !important;
        padding: 0.38rem 0.75rem !important;
        box-shadow: 0 3px 0 rgba(9, 34, 84, 0.75) !important;
    }}
    div.st-key-btn_toggle_sidebar button p,
    div.st-key-btn_toggle_sidebar button span,
    div.st-key-btn_badge_notif button p,
    div.st-key-btn_badge_notif button span,
    div.st-key-btn_alternar_tema button p,
    div.st-key-btn_alternar_tema button span,
    div.st-key-btn_actualizar_nube button p,
    div.st-key-btn_actualizar_nube button span {{
        font-size: 0.86rem !important;
        font-weight: 700 !important;
        line-height: 1.15 !important;
        white-space: nowrap !important;
    }}

    .cuadro-vacio {{
        margin-top: 12px;
        padding: 18px 22px;
        border-radius: 10px;
        background: {vacio_bg};
        border: 1.5px solid {vacio_bdr};
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.14);
    }}
    .cuadro-vacio-titulo {{
        font-family: 'Outfit', sans-serif !important;
        font-size: 1.05rem !important;
        font-weight: 600 !important;
        color: {vacio_txt} !important;
        margin: 0 0 6px 0;
    }}
    .cuadro-vacio-desc {{
        font-family: 'Inter', sans-serif !important;
        font-size: 0.9rem !important;
        font-weight: 400 !important;
        color: {vacio_sub} !important;
        margin: 0;
    }}

    .papelera-seccion-hdr {{
        background: {sec_pap_bg};
        border: 1.5px solid {sec_pap_bdr};
        border-left: 4px solid #F4B400;
        border-radius: 10px;
        padding: 8px 14px;
        margin-top: 14px;
        margin-bottom: 8px;
        font-family: 'Outfit', sans-serif;
        font-weight: 600;
        font-size: 1.0rem;
        color: {h2_color};
    }}

    .cat-chip {{
        display: inline-block;
        font-family: 'Outfit', sans-serif !important;
        font-weight: 600;
        font-size: 0.86rem;
        padding: 4px 12px;
        margin: 2px 5px 4px 0;
        border-radius: 999px;
        background: {chip_bg};
        color: {chip_txt} !important;
        border: 1.5px solid {chip_bdr};
    }}

    div[data-testid="stMetric"],
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] {{
        translate: none !important;
    }}
    div[data-testid="stMetric"] {{
        background: {metric_bg};
        border: 1.5px solid {metric_bdr};
        border-top: 3.5px solid {metric_top};
        border-radius: 12px;
        padding: 10px 14px;
        box-shadow: 0 6px 16px rgba(0, 0, 0, 0.14);
    }}
    div[data-testid="stMetric"] label {{
        color: {metric_lbl} !important;
        font-family: 'Space Grotesk', sans-serif !important;
        font-weight: 600 !important;
        font-size: 0.84rem !important;
    }}
    div[data-testid="stMetric"] div[data-testid="stMetricValue"] {{
        color: {metric_val} !important;
        font-family: 'Montserrat', sans-serif !important;
        font-weight: 700 !important;
        font-size: 1.35rem !important;
    }}

    div[data-testid="stTextInput"],
    div[data-testid="stTextInput"] > div,
    div[data-testid="stDateInput"],
    div[data-testid="stDateInput"] > div,
    div[data-testid="stSelectbox"],
    div[data-testid="stSelectbox"] > div,
    div[data-testid="stMultiSelect"],
    div[data-testid="stMultiSelect"] > div,
    .stButton,
    .stButton > div,
    .stFormSubmitButton,
    .stFormSubmitButton > div {{
        background-color: transparent !important;
        background: transparent !important;
        border: none !important;
        box-shadow: none !important;
        outline: none !important;
    }}

    div[data-testid="stTextInput"] input,
    div[data-testid="stDateInput"] input,
    div[data-testid="stSelectbox"] > div > div,
    div[data-testid="stMultiSelect"] > div > div {{
        background-color: {inp_bg} !important;
        color: {txt_main} !important;
        -webkit-text-fill-color: {txt_main} !important;
        border: 1.5px solid {inp_bdr} !important;
        border-radius: 10px !important;
        font-family: 'Inter', sans-serif !important;
        font-size: 0.94rem !important;
        font-weight: 500 !important;
        min-height: 42px !important;
    }}

    div[data-testid="stNumberInput"],
    div[data-testid="stNumberInput"] > div,
    div[data-testid="stNumberInput"] > div > div,
    div[data-testid="stNumberInput"] [data-baseweb="input"],
    div[data-testid="stNumberInput"] [data-baseweb="base-input"] {{
        background-color: {hueco_bg} !important;
        background: {hueco_bg} !important;
        border: none !important;
        border-color: transparent !important;
        outline: none !important;
        box-shadow: none !important;
        overflow: visible !important;
        gap: 6px !important;
        align-items: center !important;
    }}

    div[data-testid="stNumberInput"] input {{
        background-color: {inp_bg} !important;
        color: {txt_main} !important;
        -webkit-text-fill-color: {txt_main} !important;
        border: 1.5px solid {inp_bdr} !important;
        border-radius: 10px !important;
        font-family: 'Inter', sans-serif !important;
        font-size: 0.94rem !important;
        font-weight: 500 !important;
        min-height: 42px !important;
        padding: 6px 10px !important;
        box-shadow: none !important;
        outline: none !important;
    }}

    div[data-testid="stNumberInput"] [data-baseweb="input"] > div:last-child,
    div[data-testid="stNumberInput"] div:has(> button) {{
        background-color: {hueco_bg} !important;
        background: {hueco_bg} !important;
        border: none !important;
        border-color: transparent !important;
        outline: none !important;
        box-shadow: none !important;
        gap: 6px !important;
        padding: 0 !important;
        align-items: center !important;
    }}
    div[data-testid="stNumberInput"] button {{
        background: {step_bg} !important;
        color: {step_fg} !important;
        border: 1.5px solid {step_bdr} !important;
        border-radius: 9px !important;
        box-shadow: none !important;
        outline: none !important;
        font-weight: 600 !important;
        min-height: 36px !important;
        min-width: 34px !important;
    }}
    div[data-testid="stNumberInput"] button svg {{
        color: {step_fg} !important;
        fill: {step_fg} !important;
    }}

    div[data-testid="stForm"],
    div[data-testid="stForm"] > div,
    div[data-testid="stForm"] div[data-testid="stHorizontalBlock"],
    div[data-testid="stForm"] div[data-testid="stColumn"],
    div[data-testid="stForm"] div[data-testid="stVerticalBlock"] {{
        background: {form_bg} !important;
        background-color: {form_bg} !important;
    }}
    div[data-testid="stForm"] {{
        border: 1.5px solid {form_bdr} !important;
        border-radius: 16px !important;
        padding: 18px !important;
        box-shadow: 0 8px 20px rgba(0, 0, 0, 0.16) !important;
    }}

    .stButton > button[kind="primary"] {{
        background: linear-gradient(180deg, #E13232 0%, #C41E1E 100%) !important;
        border: 1.5px solid #FCA5A5 !important;
        color: #FFFFFF !important;
        font-family: 'Space Grotesk', sans-serif !important;
        font-weight: 700 !important;
        border-radius: 12px !important;
        padding: 0.45rem 1.05rem !important;
        box-shadow: 0 4px 0 #7F1212, 0 6px 12px rgba(0, 0, 0, 0.22) !important;
        transition: all 0.12s ease !important;
    }}
    .stButton > button[kind="primary"] p,
    .stButton > button[kind="primary"] span {{
        color: #FFFFFF !important;
    }}
    .stButton > button[kind="primary"]:hover {{
        transform: translateY(-1px);
    }}
    .stButton > button[kind="primary"]:active {{
        transform: translateY(3px);
        box-shadow: 0 2px 0 #7F1212, 0 4px 8px rgba(0, 0, 0, 0.2) !important;
    }}

    .stButton > button[kind="secondary"],
    .stButton > button,
    .stFormSubmitButton > button {{
        background: {btn_bg} !important;
        border: 1.5px solid {btn_bdr} !important;
        color: #FFFFFF !important;
        font-family: 'Space Grotesk', sans-serif !important;
        font-weight: 700 !important;
        border-radius: 12px !important;
        padding: 0.45rem 1.05rem !important;
        box-shadow: 0 4px 0 #092254, 0 6px 12px rgba(0, 0, 0, 0.22) !important;
        transition: all 0.12s ease !important;
    }}
    .stButton > button[kind="secondary"] p,
    .stButton > button[kind="secondary"] span,
    .stButton > button p,
    .stButton > button span,
    .stFormSubmitButton > button p,
    .stFormSubmitButton > button span {{
        color: #FFFFFF !important;
    }}
    .stButton > button[kind="secondary"]:hover,
    .stButton > button:hover,
    .stFormSubmitButton > button:hover {{
        transform: translateY(-1px);
    }}
    .stButton > button[kind="secondary"]:active,
    .stButton > button:active,
    .stFormSubmitButton > button:active {{
        transform: translateY(3px);
        box-shadow: 0 2px 0 #092254, 0 4px 8px rgba(0, 0, 0, 0.2) !important;
    }}
    </style>
    <script>
    (function() {{
        const doc = window.parent ? window.parent.document : document;
        if (doc.__autoSelectNumBound) return;
        doc.__autoSelectNumBound = true;
        doc.addEventListener("focusin", function(e) {{
            const el = e.target;
            if (el && el.tagName === "INPUT" && el.closest('[data-testid="stNumberInput"]')) {{
                setTimeout(() => {{ try {{ el.select(); }} catch (_) {{}} }}, 0);
            }}
        }}, true);
        doc.addEventListener("click", function(e) {{
            const el = e.target;
            if (el && el.tagName === "INPUT" && el.closest('[data-testid="stNumberInput"]')) {{
                setTimeout(() => {{ try {{ el.select(); }} catch (_) {{}} }}, 0);
            }}
        }}, true);
    }})();
    </script>
    """
    st.markdown(css, unsafe_allow_html=True)


def construir_notificaciones_urgentes(
    productos,
    descartadas=None,
    dias_aviso=DIAS_AVISO_VENCIMIENTO_DEF,
    umbral_rojo=UMBRAL_STOCK_ROJO_DEF,
    umbral_amarillo=UMBRAL_STOCK_AMARILLO_DEF,
    reglas_globales=None,
):
    descartadas_set = set(descartadas or [])
    alertas = []
    for p in productos:
        normalizar_lotes_producto(p)
        prod_id = p.get("id", "")
        unidad_p = p.get("unidad", "Unidad")
        cant_num = float(p.get("cantidad", 0.0))
        reg_p = obtener_regla_producto(p, reglas_globales) if reglas_globales else {
            "forzar_suficiente": bool(p.get("forzar_stock_suficiente", False)),
            "umbral_rojo": umbral_rojo,
            "umbral_amarillo": umbral_amarillo,
        }
        nivel_stk = clasificar_stock(
            cant_num,
            umbral_rojo=reg_p["umbral_rojo"],
            umbral_amarillo=reg_p["umbral_amarillo"],
            forzar_suficiente=reg_p["forzar_suficiente"],
            prod=p,
            reglas_globales=reglas_globales,
        )
        cad_str = p.get("fecha_vencimiento", "") or "Sin fecha"
        dias_rest = calcular_dias_restantes(p.get("fecha_vencimiento", ""))

        lotes_activos = [l for l in p["lotes"] if float(l.get("cantidad", 0.0)) > 0]
        for lote in lotes_activos:
            sit_lote = clasificar_vencimiento_lote(lote, p.get("estado", "Buen estado"), dias_aviso=dias_aviso)
            cad_lote = lote.get("fecha_vencimiento", "") or "Sin fecha"
            dias_lote = calcular_dias_restantes(lote.get("fecha_vencimiento", ""))
            cant_lote = float(lote.get("cantidad", 0.0))
            u_lote = lote.get("unidad", unidad_p)

            if sit_lote in ("Vencido", "Vencido / Mal estado", "Próximo a vencer"):
                clave_cad = f"{prod_id}|cad|{lote.get('id_lote', '')}|{sit_lote}|{cad_lote}"
                if clave_cad not in descartadas_set:
                    if sit_lote == "Próximo a vencer":
                        detalle = (
                            f"Vence en {dias_lote} día(s) {cad_lote}. "
                            f"Cantidad: {formatear_cantidad(cant_lote, u_lote)} / Total: {formatear_cantidad_completa(p)}."
                        )
                        prioridad_estilo = "Próximo a vencer"
                    else:
                        detalle = (
                            f"{sit_lote} {cad_lote}. "
                            f"Cantidad: {formatear_cantidad(cant_lote, u_lote)} / Total: {formatear_cantidad_completa(p)}."
                        )
                        prioridad_estilo = "Vencido"

                    alertas.append({
                        "clave_notif": clave_cad,
                        "Alerta": sit_lote,
                        "Producto": p["nombre"],
                        "Categoría": p.get("categoria", "General"),
                        "Cantidad": formatear_cantidad(cant_lote, u_lote),
                        "Caducidad": cad_lote,
                        "Días": dias_lote,
                        "Detalle": detalle,
                        "_estilo": prioridad_estilo,
                        "_orden": 1 if prioridad_estilo == "Vencido" else 2,
                    })

        if nivel_stk in ("Poco producto", "Por surtir pronto"):
            clave_stk = f"{prod_id}|stock|{nivel_stk}|{fmt_num(cant_num)}"
            if clave_stk not in descartadas_set:
                if nivel_stk == "Poco producto":
                    detalle_stk = (
                        f"Disponible: {formatear_cantidad_completa(p)} / Límite: {fmt_num(reg_p['umbral_rojo'])}."
                    )
                    estilo_stk = "Poco producto"
                    orden_stk = 1
                else:
                    detalle_stk = (
                        f"Disponible: {formatear_cantidad_completa(p)} / Límite: {fmt_num(reg_p['umbral_amarillo'])}."
                    )
                    estilo_stk = "Por surtir pronto"
                    orden_stk = 2

                alertas.append({
                    "clave_notif": clave_stk,
                    "Alerta": nivel_stk,
                    "Producto": p["nombre"],
                    "Categoría": p.get("categoria", "General"),
                    "Cantidad": formatear_cantidad_completa(p),
                    "Caducidad": cad_str,
                    "Días": dias_rest,
                    "Detalle": detalle_stk,
                    "_estilo": estilo_stk,
                    "_orden": orden_stk,
                })

    alertas.sort(key=lambda x: (x["_orden"], x["Producto"].lower()))
    return alertas


# ==============================================================================
# INICIALIZACIÓN DE SESIÓN, ROLES Y DATOS
# ==============================================================================
if "rol_acceso" not in st.session_state:
    st.session_state["rol_acceso"] = "lector"
if "mostrar_login_editor" not in st.session_state:
    st.session_state["mostrar_login_editor"] = False
if "tema_app" not in st.session_state:
    st.session_state["tema_app"] = "oscuro"
if "pestana_activa" not in st.session_state:
    st.session_state["pestana_activa"] = 0
if "barra_lateral_abierta" not in st.session_state:
    st.session_state["barra_lateral_abierta"] = False
if "claves_desbloqueadas" not in st.session_state:
    st.session_state["claves_desbloqueadas"] = False

datos = cargar_datos()
clave_editor_activa = obtener_clave_editor(datos)
es_editor = st.session_state.get("rol_acceso") == "editor"

purgados_inicio = purgar_papelera_vencida(datos) if es_editor else 0
cfg_app = datos["config_app"]
unidades_disponibles = list(cfg_app.get("unidades_medida") or UNIDADES_MEDIDA_INICIALES)
reglas_inv = obtener_reglas_inventario(datos)
dias_aviso_act = reglas_inv["dias_aviso_vencimiento"]
umbral_rojo_act = reglas_inv["umbral_stock_rojo"]
umbral_amarillo_act = reglas_inv["umbral_stock_amarillo"]
dias_suf_act = reglas_inv["dias_stock_suficiente"]
dias_sur_act = reglas_inv["dias_aviso_surtir"]
dias_baj_act = reglas_inv["dias_stock_bajo"]

if "tema_inicializado" not in st.session_state:
    st.session_state["tema_app"] = datos.get("preferencia_tema", "oscuro")
    st.session_state["tema_inicializado"] = True

num_papelera = len(datos.get("papelera", []))
etiqueta_papelera_menu = f"🗑️ Papelera ({num_papelera})"
etiqueta_claves_menu = "🔐 Contraseñas"
etiqueta_ajustes_inv_menu = "🛠️ Ajustes de inventario y alertas"

if es_editor and st.session_state.get("forzar_papelera_lateral"):
    st.session_state["barra_lateral_abierta"] = True
    st.session_state["radio_vista_lateral"] = etiqueta_papelera_menu
    st.session_state["forzar_papelera_lateral"] = False

estado_barra = "expanded" if st.session_state["barra_lateral_abierta"] else "collapsed"
st.set_page_config(
    page_title=cfg_app.get("nombre_negocio", "La Casa del Pollo Rey"),
    layout="wide",
    initial_sidebar_state=estado_barra,
)

modo_oscuro = st.session_state["tema_app"] == "oscuro"
paleta_activa = obtener_paleta_activa(cfg_app, modo_oscuro=modo_oscuro)
aplicar_css_tema(modo_oscuro=modo_oscuro, paleta=paleta_activa)

categorias_disponibles = list(datos["categorias"])
alertas_activas = construir_notificaciones_urgentes(
    datos["productos"],
    descartadas=datos.get("notificaciones_descartadas", []),
    dias_aviso=dias_aviso_act,
    umbral_rojo=umbral_rojo_act,
    umbral_amarillo=umbral_amarillo_act,
    reglas_globales=reglas_inv,
)
num_alertas = len(alertas_activas)

if st.session_state["barra_lateral_abierta"]:
    with st.sidebar:
        st.markdown("### ☰ Menú lateral")
        if st.button("Cerrar menú", key="btn_cerrar_sidebar", use_container_width=True):
            st.session_state["barra_lateral_abierta"] = False
            st.session_state["claves_desbloqueadas"] = False
            st.session_state["mostrar_login_editor"] = False
            st.rerun()

        st.divider()

        if es_editor:
            if st.button("👁️ Pasar a Lector", key="btn_modo_rol", use_container_width=True):
                st.session_state["rol_acceso"] = "lector"
                st.session_state["barra_lateral_abierta"] = False
                st.session_state["claves_desbloqueadas"] = False
                st.session_state["mostrar_login_editor"] = False
                st.rerun()
            if st.button("🔄 Actualizar", key="btn_actualizar_sidebar", use_container_width=True):
                st.session_state["cache_datos_nube_ts"] = 0.0
                st.session_state["ultimo_respaldo_msg"] = "Datos actualizados."
                st.session_state["ultimo_respaldo_ts"] = time.time()
                st.rerun()
            if st.button("💾 Respaldo", key="btn_respaldo_sidebar", use_container_width=True):
                nombre_resp, ruta_resp = crear_respaldo_json()
                st.session_state["ultimo_respaldo_msg"] = f"Respaldo guardado: {nombre_resp}"
                st.session_state["ultimo_respaldo_ts"] = time.time()
                st.rerun()

            st.divider()
            opciones_radio_lat = [
                "Sistema principal",
                "⚙️ Configuración",
                etiqueta_ajustes_inv_menu,
                etiqueta_papelera_menu,
                etiqueta_claves_menu,
            ]
            if st.session_state.get("radio_vista_lateral") not in opciones_radio_lat:
                st.session_state["radio_vista_lateral"] = "Sistema principal"
            vista_lateral = st.radio(
                "Ir a",
                opciones_radio_lat,
                key="radio_vista_lateral",
            )

            st.divider()
            st.caption(f"Plantilla: **{cfg_app.get('plantilla_activa', 'Plantilla Principal')}**")
            st.caption(f"Aviso caducidad: **{dias_aviso_act} días** · Stock bajo: **≤ {fmt_num(umbral_rojo_act)}**")
            st.caption(f"Papelera: **{num_papelera}**")
            cfg_pap_side = datos.get("papelera_auto_config") or {}
            estado_auto_side = cfg_pap_side.get("modo_etiqueta", "Desactivado") if cfg_pap_side.get("activo") else "Desactivado"
            st.caption(f"Autoborrado: **{estado_auto_side}**")
        else:
            vista_lateral = "Sistema principal"
            st.caption("👁️ **Modo Lector**")
            if st.button("✏️ Acceso Editor", key="btn_modo_rol", use_container_width=True):
                st.session_state["mostrar_login_editor"] = not st.session_state.get("mostrar_login_editor", False)
                st.rerun()

            if st.session_state.get("mostrar_login_editor", False):
                with st.form("form_login_editor_sb"):
                    clave_ed_in = st.text_input("Contraseña *", type="password", key="input_clave_editor_acceso")
                    confirmar_ed = st.form_submit_button("Entrar", use_container_width=True)
                    cancelar_ed = st.form_submit_button("Cancelar", use_container_width=True)
                    if confirmar_ed:
                        if clave_ed_in == clave_editor_activa:
                            st.session_state["rol_acceso"] = "editor"
                            st.session_state["mostrar_login_editor"] = False
                            st.session_state["radio_vista_lateral"] = "Sistema principal"
                            st.rerun()
                        else:
                            st.error("Contraseña incorrecta.")
                    elif cancelar_ed:
                        st.session_state["mostrar_login_editor"] = False
                        st.rerun()
else:
    vista_lateral = "Sistema principal"

if not es_editor or not st.session_state["barra_lateral_abierta"] or vista_lateral != etiqueta_claves_menu:
    st.session_state["claves_desbloqueadas"] = False

if es_editor:
    col_menu_izq, _, col_badge_top, col_tema_top = st.columns([1.45, 5.1, 1.95, 1.5], gap="small")
    with col_menu_izq:
        etiqueta_menu_izq = "✕ Menú" if st.session_state["barra_lateral_abierta"] else "☰ Menú"
        if st.button(etiqueta_menu_izq, key="btn_toggle_sidebar", use_container_width=True):
            st.session_state["barra_lateral_abierta"] = not st.session_state["barra_lateral_abierta"]
            st.session_state["claves_desbloqueadas"] = False
            st.rerun()
    with col_badge_top:
        tipo_badge = "primary" if num_alertas > 0 else "secondary"
        etiqueta_badge = f"🔔 Notificaciones ({num_alertas})"
        if st.button(etiqueta_badge, key="btn_badge_notif", type=tipo_badge, use_container_width=True):
            st.session_state["pestana_activa"] = 6
            st.rerun()
    with col_tema_top:
        texto_boton_tema = "☀️ Claro" if modo_oscuro else "🌙 Oscuro"
        if st.button(texto_boton_tema, key="btn_alternar_tema", use_container_width=True):
            nuevo_tema = "claro" if modo_oscuro else "oscuro"
            st.session_state["tema_app"] = nuevo_tema
            datos["preferencia_tema"] = nuevo_tema
            guardar_datos(datos)
            st.rerun()
else:
    col_menu_lec, col_lec_info, col_act_lec, col_tema_lec = st.columns([1.45, 5.1, 1.65, 1.8], gap="small")
    with col_menu_lec:
        etiqueta_menu_lec = "✕ Menú" if st.session_state["barra_lateral_abierta"] else "☰ Menú"
        if st.button(etiqueta_menu_lec, key="btn_toggle_sidebar", use_container_width=True):
            st.session_state["barra_lateral_abierta"] = not st.session_state["barra_lateral_abierta"]
            if not st.session_state["barra_lateral_abierta"]:
                st.session_state["mostrar_login_editor"] = False
            st.rerun()
    with col_lec_info:
        estado_nube_txt = "Nube" if nube_configurada() else "Local"
        st.caption(f"👁️ **Modo Lector** · {estado_nube_txt}")
    with col_act_lec:
        if st.button("🔄 Actualizar", key="btn_actualizar_nube", use_container_width=True):
            st.session_state["cache_datos_nube_ts"] = 0.0
            st.rerun()
    with col_tema_lec:
        texto_boton_tema = "☀️ Claro" if modo_oscuro else "🌙 Oscuro"
        if st.button(texto_boton_tema, key="btn_alternar_tema", use_container_width=True):
            st.session_state["tema_app"] = "claro" if modo_oscuro else "oscuro"
            st.rerun()

if st.session_state.get("error_nube_msg"):
    st.warning(st.session_state["error_nube_msg"])

if purgados_inicio > 0:
    st.info(f"Papelera: {purgados_inicio} elemento(s) eliminados.")

msg_resp = st.session_state.get("ultimo_respaldo_msg")
ts_resp = st.session_state.get("ultimo_respaldo_ts", 0.0)
if msg_resp:
    transcurrido = time.time() - float(ts_resp)
    if transcurrido < SEGUNDOS_AVISO_RESPALDO:
        st.success(msg_resp)
        time.sleep(min(1.0, SEGUNDOS_AVISO_RESPALDO - transcurrido))
        st.rerun()
    else:
        st.session_state["ultimo_respaldo_msg"] = ""
        st.session_state["ultimo_respaldo_ts"] = 0.0

carpeta_actual = obtener_ruta_base()
ruta_logo_cfg = cfg_app.get("ruta_logo", "")
ruta_logo = ruta_logo_cfg if (ruta_logo_cfg and os.path.exists(ruta_logo_cfg)) else os.path.join(carpeta_actual, "logo.jpeg")
logo_b64 = imagen_a_base64(ruta_logo)

nombre_negocio_actual = cfg_app.get("nombre_negocio", "La Casa del Pollo Rey")
subtitulo_negocio_actual = cfg_app.get("subtitulo_negocio", "Sistema de Inventario · Compras · Ventas")

logo_html = (
    f'<div class="logo-marco"><img src="data:image/jpeg;base64,{logo_b64}" alt="{html.escape(nombre_negocio_actual)}"></div>'
    if logo_b64 else ""
)
st.markdown(
    f"""
    <div class="header-simetrico">
        {logo_html}
        <div class="pollo-rey-banner">
            <p class="pollo-rey-titulo">{html.escape(nombre_negocio_actual)}</p>
            <span class="pollo-rey-sub">{html.escape(subtitulo_negocio_actual)}</span>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown("<div style='margin-bottom: 8px;'></div>", unsafe_allow_html=True)

# ==============================================================================
# PANTALLA EXCLUSIVA DE MODO LECTOR
# ==============================================================================
if not es_editor:
    st.subheader("📋 Estado actual de los productos")
    st.caption("Vista de solo lectura.")

    total_prods_lec = len(datos["productos"])
    stock_bajo_lec = sum(
        1 for p in datos["productos"]
        if clasificar_stock(
            float(p.get("cantidad", 0.0)),
            umbral_rojo=umbral_rojo_act,
            umbral_amarillo=umbral_amarillo_act,
            forzar_suficiente=bool(p.get("forzar_stock_suficiente", False)),
            prod=p,
            reglas_globales=reglas_inv,
        ) in ("Poco producto", "Por surtir pronto")
    )
    urgentes_lec = sum(1 for a in alertas_activas if a.get("_orden") == 1)

    rm1, rm2, rm3 = st.columns(3)
    with rm1:
        tarjeta_metrica("Productos registrados", str(total_prods_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
    with rm2:
        tarjeta_metrica("Por reponer / stock bajo", str(stock_bajo_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
    with rm3:
        tarjeta_metrica("Alertas urgentes", str(urgentes_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)

    if datos["productos"]:
        filas_lec = []
        for p in datos["productos"]:
            normalizar_lotes_producto(p)
            cant_num = float(p.get("cantidad", 0.0))
            dias_rest = calcular_dias_restantes(p.get("fecha_vencimiento", ""))
            situacion = clasificar_vencimiento(p, dias_aviso=dias_aviso_act)
            nivel_stk = clasificar_stock(
                cant_num,
                umbral_rojo=umbral_rojo_act,
                umbral_amarillo=umbral_amarillo_act,
                forzar_suficiente=bool(p.get("forzar_stock_suficiente", False)),
                prod=p,
                reglas_globales=reglas_inv,
                )
            filas_lec.append({
                "Producto": p["nombre"],
                "Categoría": p.get("categoria", "General"),
                "Disponible": formatear_cantidad_completa(p),
                "Nivel Stock": nivel_stk,
                "Caducidad": p.get("fecha_vencimiento", "") or "Sin fecha",
                "Días Rest.": dias_rest if dias_rest is not None else "-",
                "Estado": situacion,
                "_situacion": situacion,
                "_nivel_stock": nivel_stk,
            })
        df_lec = pd.DataFrame(filas_lec)

        lf1, lf2, lf3 = st.columns(3)
        sit_lec_sel = lf1.multiselect(
            "Estado / caducidad",
            options=["Buen estado", "Próximo a vencer", "Vencido", "Vencido / Mal estado", "Sin fecha"],
            default=[],
            placeholder="Todos",
            key="filtro_estado_lector",
        )
        stk_lec_sel = lf2.multiselect(
            "Nivel de stock",
            options=["Stock suficiente", "Por surtir pronto", "Poco producto"],
            default=[],
            placeholder="Todos",
            key="filtro_stock_lector",
        )
        cats_lec_lista = sorted(df_lec["Categoría"].unique().tolist())
        cat_lec_sel = lf3.multiselect(
            "Categoría",
            options=cats_lec_lista,
            default=[],
            placeholder="Todas",
            key="filtro_cat_lector",
        )

        m_sit_lec = df_lec["_situacion"].isin(sit_lec_sel) if sit_lec_sel else pd.Series([True] * len(df_lec), index=df_lec.index)
        m_stk_lec = df_lec["_nivel_stock"].isin(stk_lec_sel) if stk_lec_sel else pd.Series([True] * len(df_lec), index=df_lec.index)
        m_cat_lec = df_lec["Categoría"].isin(cat_lec_sel) if cat_lec_sel else pd.Series([True] * len(df_lec), index=df_lec.index)

        df_lec_fil = df_lec[m_sit_lec & m_stk_lec & m_cat_lec].reset_index(drop=True)
        sits_lec = df_lec_fil["_situacion"].tolist()
        stks_lec = df_lec_fil["_nivel_stock"].tolist()
        df_lec_vis = df_lec_fil.drop(columns=["_situacion", "_nivel_stock"])

        if not df_lec_vis.empty:
            renderizar_tabla_moderna(
                df_lec_vis,
                modo_oscuro=modo_oscuro,
                estilos_celdas=estilizar_celdas_estado(df_lec_vis, sits_lec, stks_lec, modo_oscuro=modo_oscuro),
                enumerar=True,
            )
        else:
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin resultados</p>
                    <p class="cuadro-vacio-desc">No hay productos con los filtros seleccionados.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

        # Desplegable en Modo Lector para ver los lotes de un producto
        st.divider()
        st.subheader("Lotes por producto")
        opciones_lotes_lec = {
            f"{p['nombre']} · {formatear_cantidad_completa(p)}": p["id"]
            for p in datos["productos"]
        }
        sel_lote_lec_label = st.selectbox(
            "Seleccionar producto para ver lotes",
            list(opciones_lotes_lec.keys()),
            key="sel_lotes_lector",
        )
        prod_lote_lec = next(p for p in datos["productos"] if p["id"] == opciones_lotes_lec[sel_lote_lec_label])
        normalizar_lotes_producto(prod_lote_lec)
        unidad_lote_lec = prod_lote_lec.get("unidad", unidades_disponibles[0])
        lotes_lote_lec = [l for l in prod_lote_lec["lotes"] if float(l.get("cantidad", 0.0)) > 0]

        fechas_lec_lotes = [l.get("fecha_vencimiento", "") for l in lotes_lote_lec if l.get("fecha_vencimiento")]
        prox_cad_lec = min(fechas_lec_lotes) if fechas_lec_lotes else "Sin fecha"
        ult_ent_lec = max((l.get("fecha_ingreso", "") for l in lotes_lote_lec if l.get("fecha_ingreso")), default=prod_lote_lec.get("fecha_registro", "N/A"))

        ll1, ll2, ll3 = st.columns(3)
        with ll1:
            tarjeta_metrica("Total acumulado", formatear_cantidad_completa(prod_lote_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
        with ll2:
            tarjeta_metrica("Próxima caducidad", prox_cad_lec, modo_oscuro=modo_oscuro, paleta=paleta_activa)
        with ll3:
            tarjeta_metrica("Última entrada", ult_ent_lec, modo_oscuro=modo_oscuro, paleta=paleta_activa)

        if lotes_lote_lec:
            filas_ll = []
            for idx_ll, l in enumerate(
                sorted(lotes_lote_lec, key=lambda x: (x.get("fecha_vencimiento") or "9999-12-31", x.get("fecha_ingreso") or "")),
                start=1,
            ):
                sit_ll = clasificar_vencimiento_lote(l, prod_lote_lec.get("estado", "Buen estado"), dias_aviso=dias_aviso_act)
                dias_ll = calcular_dias_restantes(l.get("fecha_vencimiento", ""))
                filas_ll.append({
                    "Lote": f"Lote #{idx_ll}",
                    "Cantidad": formatear_cantidad(float(l.get("cantidad", 0.0)), l.get("unidad", unidad_lote_lec)),
                    "Entrada": l.get("fecha_ingreso", ""),
                    "Caducidad": l.get("fecha_vencimiento", "") or "Sin fecha",
                    "Días": dias_ll if dias_ll is not None else "-",
                    "Situación": sit_ll,
                })
            renderizar_tabla_moderna(pd.DataFrame(filas_ll), modo_oscuro=modo_oscuro, enumerar=True)
        else:
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin lotes activos</p>
                    <p class="cuadro-vacio-desc">Este producto no tiene existencia ni lotes registrados actualmente.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
    else:
        st.markdown(
            """
            <div class="cuadro-vacio">
                <p class="cuadro-vacio-titulo">Sin productos registrados</p>
                <p class="cuadro-vacio-desc">Aún no hay productos en el sistema.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.divider()
    st.subheader("📈 Control de ventas, compras y balance")
    periodo_lec = st.selectbox(
        "Periodo",
        ["Todo", "Hoy", "Últimos 7 días", "Últimos 30 días"],
        key="filtro_periodo_lector",
    )
    hoy_lec = date.today()

    if datos["ventas"]:
        df_v_lec = pd.DataFrame(datos["ventas"]).copy()
        df_v_lec["fecha_dt"] = pd.to_datetime(df_v_lec["fecha"], errors="coerce")
        df_v_lec = df_v_lec.dropna(subset=["fecha_dt"])
        df_v_lec["total"] = df_v_lec["total"].astype(float)
        if periodo_lec == "Hoy":
            df_v_lec = df_v_lec[df_v_lec["fecha_dt"].dt.date == hoy_lec]
        elif periodo_lec == "Últimos 7 días":
            df_v_lec = df_v_lec[df_v_lec["fecha_dt"].dt.date >= (hoy_lec - timedelta(days=6))]
        elif periodo_lec == "Últimos 30 días":
            df_v_lec = df_v_lec[df_v_lec["fecha_dt"].dt.date >= (hoy_lec - timedelta(days=29))]
        total_v_lec = float(df_v_lec["total"].sum()) if not df_v_lec.empty else 0.0
    else:
        df_v_lec = pd.DataFrame()
        total_v_lec = 0.0

    if datos["compras"]:
        df_c_lec = pd.DataFrame(datos["compras"]).copy()
        df_c_lec["fecha_dt"] = pd.to_datetime(df_c_lec["fecha"], errors="coerce")
        df_c_lec = df_c_lec.dropna(subset=["fecha_dt"])
        df_c_lec["total_gastado"] = df_c_lec["total_gastado"].astype(float)
        if periodo_lec == "Hoy":
            df_c_lec = df_c_lec[df_c_lec["fecha_dt"].dt.date == hoy_lec]
        elif periodo_lec == "Últimos 7 días":
            df_c_lec = df_c_lec[df_c_lec["fecha_dt"].dt.date >= (hoy_lec - timedelta(days=6))]
        elif periodo_lec == "Últimos 30 días":
            df_c_lec = df_c_lec[df_c_lec["fecha_dt"].dt.date >= (hoy_lec - timedelta(days=29))]
        total_c_lec = float(df_c_lec["total_gastado"].sum()) if not df_c_lec.empty else 0.0
    else:
        total_c_lec = 0.0

    perdida_lec = sum(
        float(m.get("perdida_estimada", 0.0))
        for m in datos["mermas"]
        if m.get("tipo_registro") in ("Merma / Vencido", "Nuevo ingreso en mal estado")
    )
    cobrado_liq_lec = sum(
        float(m.get("monto_recuperado", 0.0))
        for m in datos["mermas"]
        if m.get("tipo_registro") == "Buen estado / Rebaja"
    )
    balance_lec = round(total_v_lec - total_c_lec - perdida_lec, 2)

    vm1, vm2, vm3 = st.columns(3)
    with vm1:
        tarjeta_metrica("Total en ventas", fmt_quetzales(total_v_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
    with vm2:
        tarjeta_metrica("Compras / reposición", fmt_quetzales(total_c_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
    with vm3:
        tarjeta_metrica("Balance", fmt_quetzales(balance_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)

    if not df_v_lec.empty:
        filas_v_lec = [
            {
                "Fecha": r["fecha"],
                "Hora": r.get("hora", ""),
                "Producto": r["producto"],
                "Cantidad": formatear_cantidad(r["cantidad"], r.get("unidad", unidades_disponibles[0])),
                "Total": fmt_quetzales(r.get("total", 0.0)),
            }
            for _, r in df_v_lec.sort_values("fecha_dt", ascending=False).iterrows()
        ]
        renderizar_tabla_moderna(pd.DataFrame(filas_v_lec), modo_oscuro=modo_oscuro, enumerar=True)
    else:
        st.markdown(
            """
            <div class="cuadro-vacio">
                <p class="cuadro-vacio-titulo">Sin ventas en este periodo</p>
                <p class="cuadro-vacio-desc">No hay ventas registradas para el periodo elegido.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.divider()
    st.subheader("📉 Merma, desperdicio y liquidación")
    dif_liq_lec = sum(
        float(m.get("perdida_estimada", 0.0))
        for m in datos["mermas"]
        if m.get("tipo_registro") == "Buen estado / Rebaja"
    )
    lm1, lm2, lm3 = st.columns(3)
    with lm1:
        tarjeta_metrica("Desperdicio / pérdida", fmt_quetzales(perdida_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
    with lm2:
        tarjeta_metrica("Cobrado en rebaja", fmt_quetzales(cobrado_liq_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)
    with lm3:
        tarjeta_metrica("Diferencia en rebaja", fmt_quetzales(dif_liq_lec), modo_oscuro=modo_oscuro, paleta=paleta_activa)

    if datos["mermas"]:
        filas_m_lec = []
        tipos_m_lec = []
        for m in reversed(datos["mermas"]):
            t_reg = m.get("tipo_registro", "Merma / Vencido")
            tipos_m_lec.append(t_reg)
            filas_m_lec.append({
                "Fecha": m.get("fecha", ""),
                "Tipo": t_reg,
                "Producto": m.get("producto", ""),
                "Cantidad": formatear_cantidad(m.get("cantidad", 0), m.get("unidad", unidades_disponibles[0])),
                "Cobrado": fmt_quetzales(m.get("monto_recuperado", 0.0)),
                "Pérdida / Dif.": fmt_quetzales(m.get("perdida_estimada", 0.0)),
            })
        df_m_lec_vis = pd.DataFrame(filas_m_lec)
        renderizar_tabla_moderna(
            df_m_lec_vis,
            modo_oscuro=modo_oscuro,
            estilos_celdas=estilizar_mermas(df_m_lec_vis, tipos_m_lec, modo_oscuro=modo_oscuro),
            enumerar=True,
        )
    else:
        st.markdown(
            """
            <div class="cuadro-vacio">
                <p class="cuadro-vacio-titulo">Sin registros de merma o liquidación</p>
                <p class="cuadro-vacio-desc">No hay registros en este apartado.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.divider()
    st.subheader(f"🔔 Alertas y notificaciones ({num_alertas})")
    if alertas_activas:
        df_n_lec = pd.DataFrame(alertas_activas).reset_index(drop=True)
        tipos_lec = sorted(df_n_lec["Alerta"].unique().tolist())
        tipos_sel_lec = st.multiselect(
            "Tipo de alerta",
            options=tipos_lec,
            default=[],
            placeholder="Todos",
            key="filtro_alertas_lector",
        )
        if tipos_sel_lec:
            df_n_lec = df_n_lec[df_n_lec["Alerta"].isin(tipos_sel_lec)].reset_index(drop=True)

        est_n_lec = df_n_lec["_estilo"].tolist()
        df_n_lec_vis = df_n_lec[["Alerta", "Producto", "Categoría", "Cantidad", "Caducidad", "Días", "Detalle"]]
        if not df_n_lec_vis.empty:
            renderizar_tabla_moderna(
                df_n_lec_vis,
                modo_oscuro=modo_oscuro,
                estilos_celdas=estilizar_notificaciones(df_n_lec_vis, est_n_lec, modo_oscuro=modo_oscuro),
                enumerar=True,
            )
    else:
        st.markdown(
            """
            <div class="cuadro-vacio">
                <p class="cuadro-vacio-titulo">Sin alertas pendientes</p>
                <p class="cuadro-vacio-desc">No hay alertas activas en este momento.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

# ==============================================================================
# VISTA 1: CONFIGURACIÓN
# ==============================================================================
elif vista_lateral == "⚙️ Configuración":
    st.header("⚙️ Configuración de la página principal")

    st.subheader("Identidad, logotipo y pestañas")
    with st.form("form_identidad_app"):
        c_id1, c_id2 = st.columns(2)
        nuevo_nombre_neg = c_id1.text_input("Nombre del negocio *", value=nombre_negocio_actual)
        nuevo_sub_neg = c_id2.text_input("Subtítulo", value=subtitulo_negocio_actual)

        archivo_logo = st.file_uploader("Cambiar logotipo", type=["png", "jpg", "jpeg"])

        st.markdown("**Nombres de pestañas**")
        titulos_actuales = cfg_app.get("titulos_pestanas", list(TITULOS_PESTANAS_BASE))
        nuevos_titulos = []
        p_cols = st.columns(2)
        for idx_t, t_act in enumerate(titulos_actuales):
            with p_cols[idx_t % 2]:
                nuevos_titulos.append(st.text_input(f"Pestaña {idx_t + 1}", value=t_act, key=f"cfg_tab_title_{idx_t}"))

        guardar_identidad = st.form_submit_button("Guardar")
        if guardar_identidad:
            if not nuevo_nombre_neg.strip():
                st.warning("El nombre del negocio es obligatorio.")
            else:
                cfg_app["nombre_negocio"] = nuevo_nombre_neg.strip()
                cfg_app["subtitulo_negocio"] = nuevo_sub_neg.strip()
                cfg_app["titulos_pestanas"] = [t.strip() or TITULOS_PESTANAS_BASE[i] for i, t in enumerate(nuevos_titulos)]

                if archivo_logo is not None:
                    ext = os.path.splitext(archivo_logo.name)[1].lower() or ".png"
                    ruta_guardada_logo = os.path.join(obtener_carpeta_media(), f"logo_personalizado{ext}")
                    with open(ruta_guardada_logo, "wb") as f_out:
                        f_out.write(archivo_logo.getbuffer())
                    cfg_app["ruta_logo"] = ruta_guardada_logo

                guardar_datos(datos)
                st.rerun()

    st.divider()
    st.subheader("Plantillas de colores")

    plantillas_dict = cfg_app.get("plantillas", {"Plantilla Principal": PLANTILLA_PRINCIPAL})
    nombres_plantillas = list(plantillas_dict.keys())
    activa_actual = cfg_app.get("plantilla_activa", "Plantilla Principal")
    idx_plat = nombres_plantillas.index(activa_actual) if activa_actual in nombres_plantillas else 0

    col_sel_p, col_btn_p = st.columns([2.5, 1.5])
    plantilla_elegida = col_sel_p.selectbox("Plantilla activa", nombres_plantillas, index=idx_plat, key="sel_plantilla_activa")
    if col_btn_p.button("Aplicar plantilla", key="btn_aplicar_plantilla"):
        cfg_app["plantilla_activa"] = plantilla_elegida
        guardar_datos(datos)
        st.rerun()

    st.markdown("**Nueva plantilla**")
    with st.form("form_nueva_plantilla", clear_on_submit=True):
        nombre_nueva_plat = st.text_input("Nombre de la plantilla *")
        cp1, cp2, cp3, cp4 = st.columns(4)
        col_h2_osc = cp1.color_picker("Títulos oscuro", value="#FDE68A")
        col_card_osc = cp2.color_picker("Cuadros oscuro", value="#1B2B48")
        col_top_osc = cp3.color_picker("Borde superior", value="#FACC15")
        col_btn_osc = cp4.color_picker("Botones", value="#1E5FD6")

        cp5, cp6, cp7, cp8 = st.columns(4)
        col_h2_cla = cp5.color_picker("Títulos claro", value="#072A6E")
        col_card_cla = cp6.color_picker("Cuadros claro", value="#FFFFFF")
        col_top_cla = cp7.color_picker("Borde claro", value="#0B3A8D")
        col_banner_1 = cp8.color_picker("Banner principal", value="#0B3A8D")

        crear_plat = st.form_submit_button("Agregar plantilla")
        if crear_plat:
            if not nombre_nueva_plat.strip():
                st.warning("Escribe un nombre para la plantilla.")
            else:
                nom_p = nombre_nueva_plat.strip()
                nueva_p = {
                    "nombre": nom_p,
                    "oscuro": {
                        "h2_color": col_h2_osc,
                        "metric_bg": col_card_osc,
                        "metric_top": col_top_osc,
                        "btn_bg": col_btn_osc,
                        "banner_bg": f"linear-gradient(95deg, {col_banner_1} 0%, #1654BE 68%, #F4B400 100%)",
                    },
                    "claro": {
                        "h2_color": col_h2_cla,
                        "metric_bg": col_card_cla,
                        "metric_top": col_top_cla,
                        "btn_bg": col_btn_osc,
                        "banner_bg": f"linear-gradient(95deg, {col_banner_1} 0%, #1654BE 68%, #F4B400 100%)",
                    },
                }
                plantillas_dict[nom_p] = nueva_p
                cfg_app["plantillas"] = plantillas_dict
                cfg_app["plantilla_activa"] = nom_p
                guardar_datos(datos)
                st.rerun()

# ==============================================================================
# VISTA 1B: AJUSTES DE INVENTARIO, UNIDADES, STOCK SUFICIENTE Y FECHAS/CANTIDADES
# ==============================================================================
elif vista_lateral == etiqueta_ajustes_inv_menu:
    st.header("🛠️ Ajustes de inventario y alertas")

    if st.session_state.get("msg_ajustes_inv"):
        st.success(st.session_state["msg_ajustes_inv"])
        st.session_state["msg_ajustes_inv"] = ""

    st.subheader("1. Reglas generales")
    with st.form("form_reglas_inventario"):
        r1, r2, r3 = st.columns(3)
        dias_aviso_in = r1.number_input(
            "Días de aviso de vencimiento *",
            min_value=0,
            max_value=365,
            step=1,
            value=int(dias_aviso_act),
        )
        umbral_rojo_in = r2.number_input(
            "Stock bajo *",
            min_value=0.0,
            step=0.5,
            value=float(umbral_rojo_act),
            format="%.2f",
        )
        umbral_amarillo_in = r3.number_input(
            "Por surtir pronto *",
            min_value=0.0,
            step=0.5,
            value=float(umbral_amarillo_act),
            format="%.2f",
        )

        d1, d2, d3 = st.columns(3)
        dias_suf_in = d1.number_input(
            "Días stock suficiente",
            min_value=0,
            max_value=365,
            step=1,
            value=int(dias_suf_act),
        )
        dias_sur_in = d2.number_input(
            "Días aviso para surtir",
            min_value=0,
            max_value=365,
            step=1,
            value=int(dias_sur_act),
        )
        dias_baj_in = d3.number_input(
            "Días stock bajo",
            min_value=0,
            max_value=365,
            step=1,
            value=int(dias_baj_act),
        )

        st.caption(
            f"Actual: Stock bajo ≤ {fmt_num(umbral_rojo_in)} · Por surtir ≤ {fmt_num(umbral_amarillo_in)} · "
            f"Días suficiente > {dias_suf_in} · Aviso {dias_sur_in} · Bajo ≤ {dias_baj_in}"
        )

        guardar_reglas = st.form_submit_button("Guardar reglas generales")
        if guardar_reglas:
            u_rojo_limpio = max(0.0, round(float(umbral_rojo_in), 2))
            u_amarillo_limpio = max(u_rojo_limpio, round(float(umbral_amarillo_in), 2))
            cfg_app["reglas_inventario"] = {
                "dias_aviso_vencimiento": int(dias_aviso_in),
                "umbral_stock_rojo": u_rojo_limpio,
                "umbral_stock_amarillo": u_amarillo_limpio,
                "dias_stock_suficiente": int(dias_suf_in),
                "dias_aviso_surtir": int(dias_sur_in),
                "dias_stock_bajo": int(dias_baj_in),
            }
            guardar_datos(datos)
            st.session_state["msg_ajustes_inv"] = "Reglas generales guardadas."
            st.rerun()

    st.divider()
    st.subheader("2. Unidades de medida")
    chips_uni_html = "".join(f"<span class='cat-chip'>{html.escape(u)}</span>" for u in unidades_disponibles)
    st.markdown(f"<div>{chips_uni_html}</div>", unsafe_allow_html=True)

    if st.session_state.get("limpiar_nueva_unidad"):
        st.session_state["input_nueva_unidad_medida"] = ""
        st.session_state["limpiar_nueva_unidad"] = False

    col_u_add, col_u_del = st.columns(2)
    with col_u_add:
        st.markdown("**Agregar unidad**")
        nueva_uni_txt = st.text_input("Nombre de la unidad *", key="input_nueva_unidad_medida")
        if st.button("Agregar unidad", key="btn_agregar_unidad_medida"):
            u_limpia = nueva_uni_txt.strip()
            if not u_limpia:
                st.warning("Escribe el nombre de la unidad.")
            elif any(x.lower() == u_limpia.lower() for x in unidades_disponibles):
                st.warning("Esa unidad ya existe.")
            else:
                cfg_app["unidades_medida"].append(u_limpia)
                guardar_datos(datos)
                st.session_state["limpiar_nueva_unidad"] = True
                st.session_state["msg_ajustes_inv"] = f"Unidad '{u_limpia}' agregada."
                st.rerun()

    with col_u_del:
        st.markdown("**Eliminar unidad**")
        unidades_eliminables = [u for u in unidades_disponibles if u != "Unidad" and len(unidades_disponibles) > 1]
        if unidades_eliminables:
            uni_a_borrar = st.selectbox("Unidad", unidades_eliminables, key="sel_borrar_unidad_medida")
            if st.button("Eliminar unidad", key="btn_borrar_unidad_medida"):
                cfg_app["unidades_medida"] = [u for u in cfg_app["unidades_medida"] if u != uni_a_borrar]
                unidad_respaldo = cfg_app["unidades_medida"][0]
                for p in datos["productos"]:
                    if p.get("unidad") == uni_a_borrar:
                        p["unidad"] = unidad_respaldo
                    if p.get("unidad_menor") == uni_a_borrar:
                        p["unidad_menor"] = ""
                        p["factor_conversion"] = 0.0
                    for l in p.get("lotes", []):
                        if l.get("unidad") == uni_a_borrar:
                            l["unidad"] = unidad_respaldo
                for c in datos["compras"]:
                    if c.get("unidad") == uni_a_borrar:
                        c["unidad"] = unidad_respaldo
                for v in datos["ventas"]:
                    if v.get("unidad") == uni_a_borrar:
                        v["unidad"] = unidad_respaldo
                for m in datos["mermas"]:
                    if m.get("unidad") == uni_a_borrar:
                        m["unidad"] = unidad_respaldo
                guardar_datos(datos)
                st.session_state["msg_ajustes_inv"] = f"Unidad '{uni_a_borrar}' eliminada."
                st.rerun()
        else:
            st.caption("Debe quedar al menos una unidad.")

    st.divider()
    st.subheader("3. Stock suficiente y regla individual por producto")

    if datos["productos"]:
        opciones_forzar_stk = {
            f"{p['nombre']} · {formatear_cantidad_completa(p)} · {clasificar_stock(float(p.get('cantidad', 0.0)), umbral_rojo=umbral_rojo_act, umbral_amarillo=umbral_amarillo_act, forzar_suficiente=bool(p.get('forzar_stock_suficiente', False)), prod=p, reglas_globales=reglas_inv)}": p["id"]
            for p in datos["productos"]
        }
        sel_forzar_label = st.selectbox(
            "Producto",
            list(opciones_forzar_stk.keys()),
            key="sel_prod_forzar_stock",
        )
        prod_forzar = next(p for p in datos["productos"] if p["id"] == opciones_forzar_stk[sel_forzar_label])
        normalizar_lotes_producto(prod_forzar)
        reg_p_act = obtener_regla_producto(prod_forzar, reglas_inv)

        modo_reg_p = st.radio(
            "Tipo de regla",
            [
                "Marcar como 'Stock suficiente'",
                "Ajuste individual de cantidades y días",
            ],
            index=1 if reg_p_act["custom_activo"] and not reg_p_act["forzar_suficiente"] else 0,
            horizontal=True,
            key=f"rad_reg_p_{prod_forzar['id']}",
        )

        with st.form(f"form_regla_prod_{prod_forzar['id']}"):
            if modo_reg_p.startswith("Marcar"):
                forzar_val = st.checkbox(
                    "Marcar como 'Stock suficiente'",
                    value=bool(reg_p_act["forzar_suficiente"]),
                    key=f"chk_forzar_suf_frm_{prod_forzar['id']}",
                )
                activar_custom_val = bool(reg_p_act["custom_activo"])
                u_rojo_p = float(reg_p_act["umbral_rojo"])
                u_amarillo_p = float(reg_p_act["umbral_amarillo"])
                d_suf_p = int(reg_p_act["dias_suficiente"])
                d_sur_p = int(reg_p_act["dias_surtir"])
                d_baj_p = int(float(reg_p_act.get("días_bajo", reg_p_act.get("dias_bajo", 0)) or 0))
            else:
                forzar_val = False
                activar_custom_val = True
                p_c1, p_c2, p_c3 = st.columns(3)
                u_rojo_p = p_c1.number_input(
                    "Stock bajo",
                    min_value=0.0,
                    step=0.5,
                    value=float(reg_p_act["umbral_rojo"]),
                    format="%.2f",
                    key=f"num_urojo_frm_{prod_forzar['id']}",
                )
                u_amarillo_p = p_c2.number_input(
                    "Por surtir pronto",
                    min_value=0.0,
                    step=0.5,
                    value=float(reg_p_act["umbral_amarillo"]),
                    format="%.2f",
                    key=f"num_uamar_frm_{prod_forzar['id']}",
                )
                d_suf_p = p_c3.number_input(
                    "Días stock suficiente",
                    min_value=0,
                    max_value=365,
                    step=1,
                    value=int(reg_p_act["dias_suficiente"]),
                    key=f"num_dsuf_frm_{prod_forzar['id']}",
                )

                p_d1, p_d2 = st.columns(2)
                d_sur_p = p_d1.number_input(
                    "Días aviso para surtir",
                    min_value=0,
                    max_value=365,
                    step=1,
                    value=int(reg_p_act["dias_surtir"]),
                    key=f"num_dsur_frm_{prod_forzar['id']}",
                )
                d_baj_p = p_d2.number_input(
                    "Días stock bajo",
                    min_value=0,
                    max_value=365,
                    step=1,
                    value=int(reg_p_act["dias_bajo"]),
                    key=f"num_dbaj_frm_{prod_forzar['id']}",
                )

            if st.form_submit_button("Guardar regla del producto"):
                u_r_lim = max(0.0, round(float(u_rojo_p), 2))
                u_a_lim = max(u_r_lim, round(float(u_amarillo_p), 2))
                prod_forzar["forzar_stock_suficiente"] = bool(forzar_val)
                prod_forzar["regla_stock_custom"] = {
                    "activo": bool(activar_custom_val),
                    "umbral_rojo": u_r_lim,
                    "umbral_amarillo": u_a_lim,
                    "dias_suficiente": int(d_suf_p),
                    "dias_surtir": int(d_sur_p),
                    "dias_bajo": int(d_baj_p),
                }
                for l in prod_forzar.get("lotes", []):
                    l["forzar_stock_suficiente"] = bool(forzar_val)
                guardar_datos(datos)
                st.session_state["msg_ajustes_inv"] = f"Regla guardada para {prod_forzar['nombre']}."
                st.rerun()

        st.divider()
        st.subheader("4. Fechas de vencimiento y cantidades por producto")

        prod_fechas_sel = st.selectbox(
            "Seleccionar producto",
            list(opciones_forzar_stk.keys()),
            key="sel_prod_fechas_ajustes",
        )
        prod_f_obj = next(p for p in datos["productos"] if p["id"] == opciones_forzar_stk[prod_fechas_sel])
        normalizar_lotes_producto(prod_f_obj)
        unidad_f = prod_f_obj.get("unidad", unidades_disponibles[0])
        lotes_f_activos = [l for l in prod_f_obj["lotes"] if float(l.get("cantidad", 0.0)) > 0]

        if lotes_f_activos:
            filas_lf = [
                {
                    "Fecha de vencimiento": l.get("fecha_vencimiento", "") or "Sin fecha",
                    "Cantidad": formatear_cantidad(float(l.get("cantidad", 0.0)), l.get("unidad", unidad_f)),
                    "Entrada": l.get("fecha_ingreso", ""),
                }
                for l in sorted(lotes_f_activos, key=lambda x: x.get("fecha_vencimiento") or "9999-12-31")
            ]
            renderizar_tabla_moderna(pd.DataFrame(filas_lf), modo_oscuro=modo_oscuro, enumerar=True)

        activar_fechas_ajustes = st.checkbox(
            "Múltiple selección de fecha de caducidad",
            key=f"chk_multi_fechas_ajustes_{prod_f_obj['id']}",
        )
        if activar_fechas_ajustes:
            af1, af2, af3 = st.columns([1.8, 1.5, 1.2])
            sin_cad_aj = af1.checkbox("Sin fecha de caducidad", key=f"sin_cad_aj_{prod_f_obj['id']}")
            fecha_aj_in = af1.date_input(
                "Fecha de vencimiento",
                value=date.today() + timedelta(days=15),
                key=f"fecha_aj_{prod_f_obj['id']}",
                disabled=sin_cad_aj,
            )
            cant_aj_in = af2.number_input(
                f"Cantidad ({unidad_f})",
                min_value=0.0,
                step=1.0,
                value=0.0,
                format="%.2f",
                key=f"cant_aj_{prod_f_obj['id']}",
            )
            with af3:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                if st.button("Guardar fecha y cantidad", key=f"btn_add_fecha_aj_{prod_f_obj['id']}"):
                    c_aj_lim = round(float(cant_aj_in), 2)
                    if c_aj_lim <= 0:
                        st.warning("La cantidad debe ser mayor a 0.")
                    else:
                        f_aj_str = "" if sin_cad_aj else fecha_aj_in.strftime("%Y-%m-%d")
                        fecha_hoy_str = date.today().strftime("%Y-%m-%d")
                        lote_ex = next(
                            (l for l in prod_f_obj["lotes"] if str(l.get("fecha_vencimiento") or "") == f_aj_str and str(l.get("unidad") or unidad_f).lower() == unidad_f.lower()),
                            None,
                        )
                        if lote_ex:
                            lote_ex["cantidad"] = round(float(lote_ex.get("cantidad", 0.0)) + c_aj_lim, 2)
                            lote_ex["fecha_ingreso"] = fecha_hoy_str
                        else:
                            prod_f_obj["lotes"].append({
                                "id_lote": f"lote_aj_{datetime.now().strftime('%Y%m%d%H%M%S%f')}",
                                "cantidad": c_aj_lim,
                                "unidad": unidad_f,
                                "fecha_vencimiento": f_aj_str,
                                "fecha_ingreso": fecha_hoy_str,
                                "estado": "Buen estado",
                                "origen": "Ajuste",
                                "forzar_stock_suficiente": bool(prod_f_obj.get("forzar_stock_suficiente", False)),
                            })
                        sincronizar_resumen_producto(prod_f_obj)
                        guardar_datos(datos)
                        st.session_state["msg_ajustes_inv"] = f"Agregados {formatear_cantidad(c_aj_lim, unidad_f)} ({f_aj_str or 'Sin fecha'}) a {prod_f_obj['nombre']}."
                        st.rerun()
    else:
        st.info("No hay productos registrados.")

# ==============================================================================
# VISTA 2: PAPELERA
# ==============================================================================
elif vista_lateral.startswith("🗑️ Papelera"):
    st.header("🗑️ Papelera")

    cfg_pap = datos.get("papelera_auto_config") or {
        "activo": False,
        "modo_etiqueta": "Desactivado",
        "horas_limite": 0.0,
    }
    modo_guardado = cfg_pap.get("modo_etiqueta", "Desactivado")
    lista_modos_pap = list(OPCIONES_TIEMPO_PAPELERA.keys())
    idx_modo_pap = lista_modos_pap.index(modo_guardado) if modo_guardado in lista_modos_pap else 0

    with st.expander("⏱️ Borrado automático", expanded=True):
        col_t1, col_t2 = st.columns([2.2, 1.8])
        modo_tiempo_sel = col_t1.selectbox(
            "Tiempo",
            lista_modos_pap,
            index=idx_modo_pap,
            key="sel_tiempo_papelera",
        )
        valor_modo = OPCIONES_TIEMPO_PAPELERA[modo_tiempo_sel]
        horas_finales = 0.0
        activo_final = False
        etiqueta_final = modo_tiempo_sel

        if valor_modo == "custom":
            unidad_custom = col_t2.selectbox("Unidad", ["Días", "Horas"], key="sel_unidad_custom_pap")
            horas_prev = float(cfg_pap.get("horas_limite", 24.0) or 24.0)
            val_def = round(horas_prev / 24.0, 2) if unidad_custom == "Días" else round(horas_prev, 2)
            cant_custom = st.number_input(
                f"{unidad_custom} *",
                min_value=0.5,
                step=1.0,
                value=max(0.5, float(val_def)),
                format="%.1f",
                key="num_custom_tiempo_pap",
            )
            horas_finales = float(cant_custom) * (24.0 if unidad_custom == "Días" else 1.0)
            activo_final = horas_finales > 0
            etiqueta_final = f"{fmt_num(cant_custom)} {unidad_custom}"
        elif isinstance(valor_modo, float):
            horas_finales = valor_modo
            activo_final = True

        estado_actual_txt = etiqueta_final if (cfg_pap.get("activo") and float(cfg_pap.get("horas_limite", 0.0)) > 0) else "Desactivado"
        st.caption(f"Activo: **{estado_actual_txt}**")

        if st.button("Guardar tiempo", key="btn_guardar_tiempo_papelera"):
            datos["papelera_auto_config"] = {
                "activo": activo_final,
                "modo_etiqueta": etiqueta_final,
                "horas_limite": horas_finales,
            }
            purgados_ahora = purgar_papelera_vencida(datos)
            guardar_datos(datos)
            st.session_state["forzar_papelera_lateral"] = True
            if purgados_ahora > 0:
                st.session_state["aviso_purga_pap"] = f"Guardado ({etiqueta_final}) · {purgados_ahora} eliminados."
            else:
                st.session_state["aviso_purga_pap"] = f"Guardado: {etiqueta_final}."
            st.rerun()

    if st.session_state.get("aviso_purga_pap"):
        st.success(st.session_state["aviso_purga_pap"])
        st.session_state["aviso_purga_pap"] = ""

    clave_papelera_req = obtener_clave_seccion(datos, "papelera")
    papelera_items = datos.get("papelera", [])

    if papelera_items:
        secciones_papelera = [
            ("Producto", "📋 Productos", "prod"),
            ("Compra", "📦 Compras", "comp"),
            ("Venta", "📈 Ventas", "vta"),
            ("Merma", "📉 Mermas", "merma"),
        ]

        alguna_seccion_con_datos = False

        for tipo_clave, titulo_sec, prefijo_key in secciones_papelera:
            items_sec = [it for it in reversed(papelera_items) if it.get("tipo") == tipo_clave]
            if not items_sec:
                continue

            alguna_seccion_con_datos = True
            st.markdown(f'<div class="papelera-seccion-hdr">{html.escape(titulo_sec)} ({len(items_sec)})</div>', unsafe_allow_html=True)

            filas_sec = [
                {
                    "Eliminado": it.get("eliminado_en", ""),
                    "Detalle": it.get("resumen", ""),
                }
                for it in items_sec
            ]
            renderizar_tabla_moderna(pd.DataFrame(filas_sec), modo_oscuro=modo_oscuro, enumerar=True)

            mapa_opc_sec = {}
            for idx_i, it in enumerate(items_sec, start=1):
                etiqueta_item = f"#{idx_i} · {it.get('eliminado_en', '')} · {it.get('resumen', '')}"
                mapa_opc_sec[etiqueta_item] = it["id_papelera"]

            lista_opc_sec = list(mapa_opc_sec.keys())

            key_ms = f"pap_ms_{prefijo_key}"
            key_conf = f"pap_conf_{prefijo_key}"
            key_clave = f"pap_clave_{prefijo_key}"
            key_reset = f"pap_reset_{prefijo_key}"

            if st.session_state.get(key_reset):
                st.session_state[key_ms] = []
                st.session_state[key_conf] = False
                st.session_state[key_clave] = ""
                st.session_state[key_reset] = False
            elif key_ms in st.session_state:
                st.session_state[key_ms] = [x for x in st.session_state[key_ms] if x in mapa_opc_sec]

            seleccionados = st.multiselect(
                "Registros",
                options=lista_opc_sec,
                key=key_ms,
                placeholder="Seleccionar",
            )

            col_s_rest, col_s_del = st.columns([1.4, 2.6])

            with col_s_rest:
                if st.button("♻️ Restaurar", key=f"btn_rest_{prefijo_key}", disabled=not seleccionados):
                    ids_rest = {mapa_opc_sec[lbl] for lbl in seleccionados}
                    for it in papelera_items:
                        if it["id_papelera"] in ids_rest:
                            tipo_r = it.get("tipo")
                            obj_r = it.get("datos_item")
                            if tipo_r == "Producto" and isinstance(obj_r, dict):
                                datos["productos"].append(obj_r)
                            elif tipo_r == "Compra" and isinstance(obj_r, dict):
                                datos["compras"].append(obj_r)
                            elif tipo_r == "Venta" and isinstance(obj_r, dict):
                                datos["ventas"].append(obj_r)
                            elif tipo_r == "Merma" and isinstance(obj_r, dict):
                                datos["mermas"].append(obj_r)
                    datos["papelera"] = [x for x in papelera_items if x["id_papelera"] not in ids_rest]
                    guardar_datos(datos)
                    st.session_state[key_reset] = True
                    st.session_state["forzar_papelera_lateral"] = True
                    st.rerun()

            with col_s_del:
                conf_s = st.checkbox("Confirmar eliminación definitiva", key=key_conf)
                clave_s = st.text_input("Contraseña *", type="password", key=key_clave)
                puede_borrar = bool(seleccionados and conf_s)
                if st.button(
                    "Eliminar definitivamente",
                    type="primary",
                    key=f"btn_del_def_{prefijo_key}",
                    disabled=not puede_borrar,
                ):
                    if clave_s == clave_papelera_req:
                        ids_del = {mapa_opc_sec[lbl] for lbl in seleccionados}
                        datos["papelera"] = [x for x in papelera_items if x["id_papelera"] not in ids_del]
                        guardar_datos(datos)
                        st.session_state[key_reset] = True
                        st.session_state["forzar_papelera_lateral"] = True
                        st.rerun()
                    else:
                        st.error("Contraseña incorrecta.")

        if not alguna_seccion_con_datos:
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Papelera vacía</p>
                    <p class="cuadro-vacio-desc">No hay elementos eliminados.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )
    else:
        st.markdown(
            """
            <div class="cuadro-vacio">
                <p class="cuadro-vacio-titulo">Papelera vacía</p>
                <p class="cuadro-vacio-desc">No hay elementos eliminados.</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

# ==============================================================================
# VISTA 3: CONTRASEÑAS POR SECCIÓN
# ==============================================================================
elif vista_lateral == etiqueta_claves_menu:
    st.header("🔐 Contraseñas")

    if not st.session_state.get("claves_desbloqueadas", False):
        with st.form("form_desbloquear_claves"):
            clave_maestra_in = st.text_input("Contraseña principal *", type="password", key="input_clave_maestra_sec")
            entrar_claves = st.form_submit_button("Desbloquear")
            if entrar_claves:
                if clave_maestra_in == CLAVE_PRINCIPAL:
                    st.session_state["claves_desbloqueadas"] = True
                    st.rerun()
                else:
                    st.error("Contraseña incorrecta.")
    else:
        with st.form("form_editar_claves_secciones"):
            st.markdown("**Modo Editor**")
            nueva_clave_editor = st.text_input(
                "Contraseña de Editor *",
                value=clave_editor_activa,
                key="edit_clave_modo_editor",
            )
            st.divider()

            nuevas_claves = {}
            for k_sec, nombre_sec in SECCIONES_CONTRASENA:
                valor_actual_sec = obtener_clave_seccion(datos, k_sec)
                st.markdown(f"**{nombre_sec}**")
                nuevas_claves[k_sec] = st.text_input(
                    f"Contraseña {nombre_sec} *",
                    value=valor_actual_sec,
                    key=f"edit_clave_{k_sec}",
                )

            guardar_claves = st.form_submit_button("Guardar contraseñas")
            if guardar_claves:
                vacias = [nombre_sec for k_sec, nombre_sec in SECCIONES_CONTRASENA if not str(nuevas_claves.get(k_sec, "")).strip()]
                if not str(nueva_clave_editor or "").strip():
                    st.warning("La contraseña de Editor no puede quedar vacía.")
                elif vacias:
                    st.warning(f"Completa: {', '.join(vacias)}.")
                else:
                    datos["clave_editor"] = str(nueva_clave_editor).strip()
                    datos["contrasenas_secciones"] = {
                        k_sec: str(nuevas_claves[k_sec]).strip()
                        for k_sec, _ in SECCIONES_CONTRASENA
                    }
                    guardar_datos(datos)
                    st.success("Contraseñas guardadas.")

# ==============================================================================
# VISTA PRINCIPAL DEL SISTEMA EDITOR (7 PESTAÑAS)
# ==============================================================================
else:
    titulos_cfg = cfg_app.get("titulos_pestanas", list(TITULOS_PESTANAS_BASE))
    etiqueta_notif = f"{titulos_cfg[6]} ({num_alertas})" if num_alertas > 0 else f"{titulos_cfg[6]} (0)"

    titulos_pestanas = [
        titulos_cfg[0],
        titulos_cfg[1],
        titulos_cfg[2],
        titulos_cfg[3],
        titulos_cfg[4],
        titulos_cfg[5],
        etiqueta_notif,
    ]

    colores_pestana = [
        ("linear-gradient(180deg, #1E63E9 0%, #0E3A94 100%)", "#FFD633", "#FFD633", "0 4px 0 #071E4D, 0 8px 16px rgba(30, 99, 233, 0.35)"),
        ("linear-gradient(180deg, #16A34A 0%, #0E6E32 100%)", "#FFD633", "#FFD633", "0 4px 0 #073B1A, 0 8px 16px rgba(22, 163, 74, 0.35)"),
        ("linear-gradient(180deg, #D97706 0%, #92400E 100%)", "#FFD633", "#FFD633", "0 4px 0 #451A03, 0 8px 16px rgba(217, 119, 6, 0.35)"),
        ("linear-gradient(180deg, #E11D48 0%, #9F1239 100%)", "#FFD633", "#FFD633", "0 4px 0 #58081E, 0 8px 16px rgba(225, 29, 72, 0.38)"),
        ("linear-gradient(180deg, #7C3AED 0%, #4C1D95 100%)", "#FFD633", "#FFD633", "0 4px 0 #2E1065, 0 8px 16px rgba(124, 58, 237, 0.38)"),
        ("linear-gradient(180deg, #0D9488 0%, #115E59 100%)", "#FFD633", "#FFD633", "0 4px 0 #042F2E, 0 8px 16px rgba(13, 148, 136, 0.38)"),
        ("linear-gradient(180deg, #DC2626 0%, #7F1D1D 100%)", "#FFD633", "#FFD633", "0 4px 0 #450A0A, 0 8px 16px rgba(220, 38, 38, 0.38)"),
    ]

    idx_act = st.session_state["pestana_activa"]
    if idx_act >= len(titulos_pestanas):
        idx_act = 0
        st.session_state["pestana_activa"] = 0

    bg_act, bdr_act, txt_act, shd_act = colores_pestana[idx_act]

    css_nav = f"""
    <style>
    div[class*="st-key-btn_nav_"],
    div[class*="st-key-btn_nav_"] > div,
    div[class*="st-key-btn_nav_"] button {{
                background-color: transparent !important;
        box-shadow: none !important;
    }}
    div[class*="st-key-btn_nav_"] button {{
        min-height: 42px !important;
        border-radius: 11px !important;
        padding: 0.42rem 0.45rem !important;
        white-space: nowrap !important;
        overflow: hidden !important;
        text-overflow: ellipsis !important;
        transition: transform 0.12s ease, box-shadow 0.12s ease !important;
    }}
    div[class*="st-key-btn_nav_"] button [data-testid="stMarkdownContainer"] p,
    div[class*="st-key-btn_nav_"] button p,
    div[class*="st-key-btn_nav_"] button span,
    div[class*="st-key-btn_nav_"] button div {{
        font-family: 'Outfit', sans-serif !important;
        font-size: 0.84rem !important;
        font-weight: 700 !important;
        line-height: 1.15 !important;
        white-space: nowrap !important;
    }}
    div.st-key-btn_nav_{idx_act} button {{
        background: {bg_act} !important;
        border: 2.5px solid {bdr_act} !important;
        box-shadow: {shd_act} !important;
        transform: translateY(-1px) !important;
    }}
    div.st-key-btn_nav_{idx_act} button [data-testid="stMarkdownContainer"] p,
    div.st-key-btn_nav_{idx_act} button p,
    div.st-key-btn_nav_{idx_act} button span,
    div.st-key-btn_nav_{idx_act} button div {{
        color: {txt_act} !important;
    }}
    </style>
    """
    st.markdown(css_nav, unsafe_allow_html=True)

    cols_nav = st.columns(7, gap="small")
    for i, titulo in enumerate(titulos_pestanas):
        with cols_nav[i]:
            if st.button(titulo, key=f"btn_nav_{i}", use_container_width=True):
                st.session_state["pestana_activa"] = i
                st.rerun()

    st.markdown("<div style='margin-bottom: 8px;'></div>", unsafe_allow_html=True)

    # ==========================================================================
    # SECCIÓN 1: ALTA DE PRODUCTO
    # ==========================================================================
    if idx_act == 0:
        st.header(titulos_cfg[0])

        if st.session_state.get("alta_reset_todo"):
            st.session_state["alta_nombre_txt"] = ""
            st.session_state["alta_cat_sel"] = "General" if "General" in categorias_disponibles else categorias_disponibles[0]
            st.session_state["alta_cant_num"] = 0.0
            st.session_state["alta_uni_sel"] = unidades_disponibles[0]
            st.session_state["alta_precio_num"] = 0.0
            st.session_state["alta_tiene_equiv"] = False
            st.session_state["alta_uni_men_sel"] = "Libra" if "Libra" in unidades_disponibles else unidades_disponibles[0]
            st.session_state["alta_factor_num"] = 1.0
            st.session_state["alta_precio_men_num"] = 0.0
            st.session_state["alta_sin_caducidad"] = False
            st.session_state["alta_fecha_venc"] = date.today() + timedelta(days=15)
            st.session_state["alta_multi_fechas"] = False
            st.session_state["alta_lotes_extra"] = []
            st.session_state["alta_marcar_suf"] = False
            st.session_state["alta_tipo_regla_suf"] = "Marcar como 'Stock suficiente'"
            st.session_state["alta_reset_todo"] = False

        if "alta_lotes_extra" not in st.session_state:
            st.session_state["alta_lotes_extra"] = []

        c1, c2 = st.columns([3, 2])
        nombre = c1.text_input("Nombre del producto *", key="alta_nombre_txt")
        idx_cat_def = categorias_disponibles.index("General") if "General" in categorias_disponibles else 0
        categoria = c2.selectbox("Categoría", categorias_disponibles, index=idx_cat_def, key="alta_cat_sel")

        c3, c4, c5 = st.columns([1.8, 1.5, 2])
        cantidad = c3.number_input("Cantidad *", min_value=0.0, step=1.0, key="alta_cant_num", format="%.2f")
        unidad = c4.selectbox("Unidad *", unidades_disponibles, key="alta_uni_sel")
        precio = c5.number_input("Precio unitario *", min_value=0.0, step=0.5, key="alta_precio_num", format="%.2f")

        tiene_equiv_alta = st.checkbox(
            "Maneja presentación grande y unidad menor (ej. Bolsa y Libra)",
            key="alta_tiene_equiv",
        )
        uni_men_alta = ""
        factor_alta = 0.0
        precio_men_alta = 0.0
        if tiene_equiv_alta:
            eq1, eq2, eq3 = st.columns([1.8, 1.8, 1.8])
            idx_umen_def = unidades_disponibles.index("Libra") if "Libra" in unidades_disponibles else 0
            uni_men_alta = eq1.selectbox("Unidad menor (venta/fracción)", unidades_disponibles, index=idx_umen_def, key="alta_uni_men_sel")
            factor_alta = eq2.number_input(f"¿Cuántas {uni_men_alta} trae 1 {unidad}?", min_value=0.0, step=0.5, key="alta_factor_num", format="%.2f")
            precio_men_alta = eq3.number_input(f"Precio por {uni_men_alta} (opcional)", min_value=0.0, step=0.5, key="alta_precio_men_num", format="%.2f")

        sin_existencia_previa_alta = round(float(cantidad), 2) <= 0 and not (
            st.session_state.get("alta_multi_fechas")
            and sum(float(x.get("cantidad", 0.0)) for x in st.session_state.get("alta_lotes_extra", [])) > 0
        )

        if sin_existencia_previa_alta:
            sin_caducidad_alta = True
            st.caption("Sin existencia inicial (cantidad 0): no se asigna fecha de caducidad hasta que tenga existencia.")
            fecha_venc = st.date_input("Fecha de caducidad", value=date.today() + timedelta(days=15), key="alta_fecha_venc", disabled=True)
        else:
            sin_caducidad_alta = st.checkbox("Sin fecha de caducidad", key="alta_sin_caducidad")
            fecha_venc = st.date_input(
                "Fecha de caducidad",
                value=date.today() + timedelta(days=15),
                key="alta_fecha_venc",
                disabled=sin_caducidad_alta,
            )

        multi_fechas_alta = st.checkbox(
            "Múltiple selección de fecha de caducidad",
            key="alta_multi_fechas",
        )
        if multi_fechas_alta:
            col_le1, col_le2, col_le3 = st.columns([1.8, 1.5, 1.2])
            fecha_extra_in = col_le1.date_input("Fecha de caducidad", value=date.today() + timedelta(days=30), key="alta_extra_fecha_in", disabled=sin_caducidad_alta)
            cant_extra_in = col_le2.number_input("Cantidad", min_value=0.0, step=1.0, value=0.0, format="%.2f", key="alta_extra_cant_in")
            with col_le3:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                if st.button("Agregar fecha", key="btn_alta_add_lote"):
                    if float(cant_extra_in) > 0:
                        st.session_state["alta_lotes_extra"].append({
                            "cantidad": round(float(cant_extra_in), 2),
                            "fecha_vencimiento": "" if sin_caducidad_alta else fecha_extra_in.strftime("%Y-%m-%d"),
                        })
                        st.rerun()
                    else:
                        st.warning("La cantidad debe ser mayor a 0.")

            if st.session_state["alta_lotes_extra"]:
                for idx_ex, lex in enumerate(st.session_state["alta_lotes_extra"]):
                    col_ex_txt, col_ex_btn = st.columns([3.5, 1.0])
                    col_ex_txt.caption(
                        f"{lex['fecha_vencimiento'] or 'Sin fecha'} · {formatear_cantidad(lex['cantidad'], unidad)}"
                    )
                    if col_ex_btn.button("Quitar", key=f"btn_quitar_alta_lote_{idx_ex}"):
                        st.session_state["alta_lotes_extra"].pop(idx_ex)
                        st.rerun()

        marcar_suf_alta = st.checkbox("Marcar como 'Stock suficiente'", key="alta_marcar_suf")

        tipo_regla_alta = "Marcar como 'Stock suficiente'"
        u_rojo_alta = float(umbral_rojo_act)
        u_amarillo_alta = float(umbral_amarillo_act)
        d_suf_alta = int(dias_suf_act)
        d_sur_alta = int(dias_sur_act)
        d_baj_alta = int(dias_baj_act)
        activar_custom_alta = False

        if marcar_suf_alta:
            tipo_regla_alta = st.radio(
                "Ajuste",
                [
                    "Marcar como 'Stock suficiente'",
                    "Ajuste individual de cantidades y días",
                ],
                key="alta_tipo_regla_suf",
            )
            if tipo_regla_alta.startswith("Ajuste"):
                activar_custom_alta = True
                ar1, ar2, ar3 = st.columns(3)
                u_rojo_alta = ar1.number_input("Stock bajo", min_value=0.0, step=0.5, value=float(umbral_rojo_act), format="%.2f", key="alta_urojo_num")
                u_amarillo_alta = ar2.number_input("Por surtir pronto", min_value=0.0, step=0.5, value=float(umbral_amarillo_act), format="%.2f", key="alta_uamar_num")
                d_suf_alta = ar3.number_input("Días stock suficiente", min_value=0, max_value=365, step=1, value=int(dias_suf_act), key="alta_dsuf_num")

                ad1, ad2 = st.columns(2)
                d_sur_alta = ad1.number_input("Días aviso para surtir", min_value=0, max_value=365, step=1, value=int(dias_sur_act), key="alta_dsur_num")
                d_baj_alta = ad2.number_input("Días stock bajo", min_value=0, max_value=365, step=1, value=int(dias_baj_act), key="alta_dbaj_num")

        if st.button("Guardar producto", type="primary", key="btn_guardar_producto_alta"):
            lotes_extra_validos = list(st.session_state.get("alta_lotes_extra", [])) if multi_fechas_alta else []
            cant_1 = round(float(cantidad), 2)
            cant_extras_sum = round(sum(float(x.get("cantidad", 0.0)) for x in lotes_extra_validos), 2)
            cant_total_alta = round(cant_1 + cant_extras_sum, 2)

            if not nombre.strip():
                st.warning("El nombre del producto es obligatorio.")
            elif cant_total_alta < 0:
                st.warning("La cantidad no puede ser negativa.")
            elif float(precio) <= 0:
                st.warning("El precio unitario debe ser mayor a 0.")
            elif tiene_equiv_alta and (not uni_men_alta or uni_men_alta.lower() == unidad.lower() or float(factor_alta) <= 0):
                st.warning("Selecciona una unidad menor distinta a la principal y una equivalencia mayor a 0.")
            else:
                cat_final = categoria if categoria in categorias_disponibles else "General"
                precio_limpio = float(precio)
                fecha_hoy_str = date.today().strftime("%Y-%m-%d")
                prod_id = datetime.now().strftime("%Y%m%d%H%M%S%f")

                sin_existencia_alta = cant_total_alta <= 0
                sin_fecha_efectiva = sin_existencia_alta or bool(sin_caducidad_alta)
                fecha_venc_1_str = "" if sin_fecha_efectiva else fecha_venc.strftime("%Y-%m-%d")

                forzar_final_alta = bool(marcar_suf_alta and not activar_custom_alta)
                u_r_lim = max(0.0, round(float(u_rojo_alta), 2))
                u_a_lim = max(u_r_lim, round(float(u_amarillo_alta), 2))

                lotes_lista = []
                if not sin_existencia_alta:
                    if cant_1 > 0:
                        lotes_lista.append({
                            "id_lote": f"lote_{prod_id}_1",
                            "cantidad": cant_1,
                            "unidad": unidad,
                            "fecha_vencimiento": fecha_venc_1_str,
                            "fecha_ingreso": fecha_hoy_str,
                            "estado": "Buen estado",
                            "origen": "Inicial",
                            "forzar_stock_suficiente": forzar_final_alta,
                        })
                    for idx_ex, lex in enumerate(lotes_extra_validos, start=2):
                        lotes_lista.append({
                            "id_lote": f"lote_{prod_id}_{idx_ex}",
                            "cantidad": round(float(lex["cantidad"]), 2),
                            "unidad": unidad,
                            "fecha_vencimiento": "" if sin_caducidad_alta else str(lex.get("fecha_vencimiento") or "").strip(),
                            "fecha_ingreso": fecha_hoy_str,
                            "estado": "Buen estado",
                            "origen": "Inicial",
                            "forzar_stock_suficiente": forzar_final_alta,
                        })

                fechas_todas = [l["fecha_vencimiento"] for l in lotes_lista if l.get("fecha_vencimiento")]
                fecha_venc_resumen = min(fechas_todas) if fechas_todas else ""

                datos["productos"].append({
                    "id": prod_id,
                    "nombre": nombre.strip(),
                    "categoria": cat_final,
                    "cantidad": cant_total_alta,
                    "unidad": unidad,
                    "precio_unitario": precio_limpio,
                    "unidad_menor": uni_men_alta if tiene_equiv_alta else "",
                    "factor_conversion": round(float(factor_alta), 4) if tiene_equiv_alta else 0.0,
                    "precio_unidad_menor": round(float(precio_men_alta), 2) if tiene_equiv_alta else 0.0,
                    "fecha_vencimiento": fecha_venc_resumen,
                    "estado": "Buen estado",
                    "fecha_registro": fecha_hoy_str,
                    "forzar_stock_suficiente": forzar_final_alta,
                    "regla_stock_custom": {
                        "activo": bool(activar_custom_alta),
                        "umbral_rojo": u_r_lim,
                        "umbral_amarillo": u_a_lim,
                        "dias_suficiente": int(d_suf_alta),
                        "dias_surtir": int(d_sur_alta),
                        "dias_bajo": int(d_baj_alta),
                    },
                    "lotes": lotes_lista,
                })
                guardar_datos(datos)
                st.session_state["alta_reset_todo"] = True
                st.rerun()

        st.divider()
        st.subheader("Categorías")
        chips_html = "".join(f"<span class='cat-chip'>{html.escape(cat)}</span>" for cat in categorias_disponibles)
        st.markdown(f"<div>{chips_html}</div>", unsafe_allow_html=True)

        if st.session_state.get("limpiar_nueva_categoria"):
            st.session_state["nueva_cat_input"] = ""
            st.session_state["limpiar_nueva_categoria"] = False

        col_add, col_ren, col_del = st.columns(3)

        with col_add:
            st.markdown("**Agregar categoría**")
            nueva_cat = st.text_input("Nombre *", key="nueva_cat_input")
            if st.button("Agregar categoría", key="btn_agregar_cat"):
                nombre_cat = nueva_cat.strip()
                if not nombre_cat:
                    st.warning("Escribe el nombre de la categoría.")
                elif not any(c.lower() == nombre_cat.lower() for c in datos["categorias"]):
                    datos["categorias"].append(nombre_cat)
                    guardar_datos(datos)
                    st.session_state["limpiar_nueva_categoria"] = True
                    st.rerun()
                else:
                    st.warning("Esa categoría ya existe.")

        with col_ren:
            st.markdown("**Renombrar categoría**")
            cat_a_editar = st.selectbox("Categoría", categorias_disponibles, key="sel_cat_editar")
            nuevo_nombre_cat = st.text_input("Nuevo nombre *", value=cat_a_editar, key="input_nuevo_nombre_cat")
            if st.button("Guardar nombre", key="btn_editar_cat"):
                limpio = nuevo_nombre_cat.strip()
                if not limpio:
                    st.warning("El nuevo nombre es obligatorio.")
                elif not (limpio.lower() != cat_a_editar.lower() and any(c.lower() == limpio.lower() for c in datos["categorias"])):
                    datos["categorias"] = [limpio if c == cat_a_editar else c for c in datos["categorias"]]
                    for p in datos["productos"]:
                        if p.get("categoria") == cat_a_editar:
                            p["categoria"] = limpio
                    for comp in datos["compras"]:
                        if comp.get("categoria") == cat_a_editar:
                            comp["categoria"] = limpio
                    guardar_datos(datos)
                    st.rerun()

        with col_del:
            st.markdown("**Eliminar categoría**")
            cats_eliminables = [c for c in categorias_disponibles if c != "General"]
            if cats_eliminables:
                cat_a_borrar = st.selectbox("Categoría", cats_eliminables, key="sel_cat_borrar")
                if st.button("Eliminar categoría", key="btn_borrar_cat"):
                    datos["categorias"] = [c for c in datos["categorias"] if c != cat_a_borrar]
                    for p in datos["productos"]:
                        if p.get("categoria") == cat_a_borrar:
                            p["categoria"] = "General"
                    for comp in datos["compras"]:
                        if comp.get("categoria") == cat_a_borrar:
                            comp["categoria"] = "General"
                    guardar_datos(datos)
                    st.rerun()

        if datos["productos"]:
            st.markdown("**Cambiar categoría de producto**")
            opciones_prod_cat = {
                f"{p['nombre']} · {formatear_cantidad_completa(p)} · {p.get('categoria', 'General')}": p["id"]
                for p in datos["productos"]
            }
            prod_sel_cat_label = st.selectbox("Producto", list(opciones_prod_cat.keys()), key="sel_prod_cambiar_cat")
            prod_obj_cat = next(p for p in datos["productos"] if p["id"] == opciones_prod_cat[prod_sel_cat_label])
            cat_actual_prod = prod_obj_cat.get("categoria", "General")
            idx_cat = categorias_disponibles.index(cat_actual_prod) if cat_actual_prod in categorias_disponibles else 0
            nueva_cat_prod = st.selectbox("Nueva categoría", categorias_disponibles, index=idx_cat, key="sel_nueva_cat_prod")
            if st.button("Asignar categoría", key="btn_asignar_cat_prod"):
                prod_obj_cat["categoria"] = nueva_cat_prod
                guardar_datos(datos)
                st.rerun()

    # ==========================================================================
    # SECCIÓN 2: INVENTARIO
    # ==========================================================================
    elif idx_act == 1:
        st.header(titulos_cfg[1])

        if datos["productos"]:
            st.subheader("Listado de productos")

            buscar_prod = st.text_input(
                "🔍 Buscar producto",
                placeholder="Buscar",
                key="buscador_prod_inv",
            ).strip().lower()

            filas_detalle = []
            for p in datos["productos"]:
                normalizar_lotes_producto(p)
                unidad_p = p.get("unidad", unidades_disponibles[0])
                cant_num = float(p.get("cantidad", 0.0))
                situacion = clasificar_vencimiento(p, dias_aviso=dias_aviso_act)
                nivel_stk = clasificar_stock(
                    cant_num,
                    umbral_rojo=umbral_rojo_act,
                    umbral_amarillo=umbral_amarillo_act,
                    forzar_suficiente=bool(p.get("forzar_stock_suficiente", False)),
                    prod=p,
                    reglas_globales=reglas_inv,
                )
                filas_detalle.append({
                    "ID": p["id"],
                    "Producto": p["nombre"],
                    "Categoría": p.get("categoria", "General"),
                    "Cantidad": formatear_cantidad_completa(p),
                    "Unidad": unidad_p,
                    "Precio": fmt_quetzales(p.get("precio_unitario", 0.0)),
                    "Stock": nivel_stk,
                    "Caducidad": p.get("fecha_vencimiento", "") or "Sin fecha",
                    "_situacion": situacion,
                    "_nivel_stock": nivel_stk,
                })

            df_det = pd.DataFrame(filas_detalle)

            f_col1, f_col2, f_col3 = st.columns(3)
            situaciones_filtro = f_col1.multiselect(
                "Caducidad",
                options=["Buen estado", "Próximo a vencer", "Vencido", "Vencido / Mal estado", "Sin fecha"],
                default=[],
                placeholder="Todos",
            )
            niveles_filtro = f_col2.multiselect(
                "Nivel de stock",
                options=["Stock suficiente", "Por surtir pronto", "Poco producto"],
                default=[],
                placeholder="Todos",
            )
            cats_en_uso = sorted(df_det["Categoría"].unique().tolist())
            categorias_filtro = f_col3.multiselect(
                "Categoría",
                options=cats_en_uso,
                default=[],
                placeholder="Todas",
            )

            mascara_busqueda = (
                df_det["Producto"].str.lower().str.contains(buscar_prod, na=False)
                | df_det["Categoría"].str.lower().str.contains(buscar_prod, na=False)
            ) if buscar_prod else pd.Series([True] * len(df_det), index=df_det.index)

            mascara_cad = df_det["_situacion"].isin(situaciones_filtro) if situaciones_filtro else pd.Series([True] * len(df_det), index=df_det.index)
            mascara_stk = df_det["_nivel_stock"].isin(niveles_filtro) if niveles_filtro else pd.Series([True] * len(df_det), index=df_det.index)
            mascara_cat = df_det["Categoría"].isin(categorias_filtro) if categorias_filtro else pd.Series([True] * len(df_det), index=df_det.index)

            df_filtrado = df_det[
                mascara_cad
                & mascara_stk
                & mascara_cat
                & mascara_busqueda
            ].drop(columns=["ID"]).reset_index(drop=True)

            situaciones_det = df_filtrado["_situacion"].tolist()
            niveles_det = df_filtrado["_nivel_stock"].tolist()
            df_mostrar_visible = df_filtrado.drop(columns=["_situacion", "_nivel_stock"])

            renderizar_tabla_moderna(
                df_mostrar_visible,
                modo_oscuro=modo_oscuro,
                estilos_celdas=estilizar_celdas_inventario(
                    df_mostrar_visible, situaciones_det, niveles_det, modo_oscuro=modo_oscuro
                ),
                enumerar=True,
            )

            st.divider()
            st.subheader("✏️ Editar producto")

            if st.session_state.get("msg_editar_prod_inv"):
                st.success(st.session_state["msg_editar_prod_inv"])
                st.session_state["msg_editar_prod_inv"] = ""

            opciones_editar_prod = {
                f"{p['nombre']} · {p.get('categoria', 'General')} · {formatear_cantidad_completa(p)} · {fmt_quetzales(p.get('precio_unitario', 0.0))}": p["id"]
                for p in datos["productos"]
            }
            sel_edit_label = st.selectbox(
                "Seleccionar producto a editar",
                list(opciones_editar_prod.keys()),
                key="sel_prod_editar_inv",
            )
            prod_edit = next(p for p in datos["productos"] if p["id"] == opciones_editar_prod[sel_edit_label])
            normalizar_lotes_producto(prod_edit)

            idx_cat_ed = categorias_disponibles.index(prod_edit.get("categoria", "General")) if prod_edit.get("categoria", "General") in categorias_disponibles else 0
            idx_uni_ed = unidades_disponibles.index(prod_edit.get("unidad", unidades_disponibles[0])) if prod_edit.get("unidad", unidades_disponibles[0]) in unidades_disponibles else 0

            fecha_venc_ed_def = date.today() + timedelta(days=15)
            sin_cad_ed_def = not bool(str(prod_edit.get("fecha_vencimiento") or "").strip())
            if prod_edit.get("fecha_vencimiento"):
                try:
                    fecha_venc_ed_def = datetime.strptime(str(prod_edit["fecha_vencimiento"])[:10], "%Y-%m-%d").date()
                except ValueError:
                    pass

            with st.form(f"form_editar_prod_{prod_edit['id']}"):
                ec1, ec2 = st.columns([3, 2])
                nuevo_nom_ed = ec1.text_input("Nombre del producto *", value=prod_edit.get("nombre", ""), key=f"ed_nom_{prod_edit['id']}")
                nueva_cat_ed = ec2.selectbox("Categoría *", categorias_disponibles, index=idx_cat_ed, key=f"ed_cat_{prod_edit['id']}")

                ec3, ec4, ec5, ec6 = st.columns([1.6, 1.5, 1.7, 1.8])
                nueva_cant_ed = ec3.number_input(
                    "Cantidad *",
                    min_value=0.0,
                    step=1.0,
                    value=float(prod_edit.get("cantidad", 0.0)),
                    format="%.2f",
                    key=f"ed_cant_{prod_edit['id']}",
                )
                nueva_uni_ed = ec4.selectbox(
                    "Unidad *",
                    unidades_disponibles,
                    index=idx_uni_ed,
                    key=f"ed_uni_{prod_edit['id']}",
                )
                nuevo_precio_ed = ec5.number_input(
                    "Precio unitario *",
                    min_value=0.0,
                    step=0.5,
                    value=float(prod_edit.get("precio_unitario", 0.0)),
                    format="%.2f",
                    key=f"ed_precio_{prod_edit['id']}",
                )
                sin_cad_ed_chk = ec6.checkbox(
                    "Sin fecha de caducidad",
                    value=sin_cad_ed_def,
                    key=f"ed_sincad_{prod_edit['id']}",
                )
                nueva_cad_ed = ec6.date_input(
                    "Fecha de caducidad",
                    value=fecha_venc_ed_def,
                    key=f"ed_cad_{prod_edit['id']}",
                )

                tiene_eq_ed_act = tiene_equivalencia_activa(prod_edit)
                eq_ed_chk = st.checkbox(
                    "Configurar unidad menor y equivalencia (ej. Bolsa -> Libra)",
                    value=tiene_eq_ed_act,
                    key=f"ed_eq_chk_{prod_edit['id']}",
                )
                eq_c1, eq_c2, eq_c3 = st.columns([1.8, 1.8, 1.8])
                uni_men_act_val = prod_edit.get("unidad_menor") if prod_edit.get("unidad_menor") in unidades_disponibles else ("Libra" if "Libra" in unidades_disponibles else unidades_disponibles[0])
                idx_umen_ed = unidades_disponibles.index(uni_men_act_val)
                nuevo_uni_men_ed = eq_c1.selectbox("Unidad menor", unidades_disponibles, index=idx_umen_ed, key=f"ed_umen_{prod_edit['id']}")
                nuevo_factor_ed = eq_c2.number_input(
                    "Equivalencia (unidades menores por unidad principal)",
                    min_value=0.0,
                    step=0.5,
                    value=float(prod_edit.get("factor_conversion") or 0.0),
                    format="%.2f",
                    key=f"ed_fac_{prod_edit['id']}",
                )
                nuevo_precio_men_ed = eq_c3.number_input(
                    "Precio por unidad menor (opcional)",
                    min_value=0.0,
                    step=0.5,
                    value=float(prod_edit.get("precio_unidad_menor") or 0.0),
                    format="%.2f",
                    key=f"ed_pmen_{prod_edit['id']}",
                )

                if st.form_submit_button("Guardar cambios del producto"):
                    if not nuevo_nom_ed.strip():
                        st.warning("El nombre del producto es obligatorio.")
                    elif float(nuevo_precio_ed) <= 0:
                        st.warning("El precio unitario debe ser mayor a 0.")
                    elif eq_ed_chk and (nuevo_uni_men_ed.lower() == nueva_uni_ed.lower() or float(nuevo_factor_ed) <= 0):
                        st.warning("Para usar unidad menor, elige una unidad distinta a la principal y una equivalencia mayor a 0.")
                    else:
                        nombre_anterior = prod_edit.get("nombre", "")
                        cant_limpia_ed = round(float(nueva_cant_ed), 2)
                        sin_cad_efectiva_ed = (cant_limpia_ed <= 0) or bool(sin_cad_ed_chk)
                        cad_str_ed = "" if sin_cad_efectiva_ed else nueva_cad_ed.strftime("%Y-%m-%d")

                        prod_edit["nombre"] = nuevo_nom_ed.strip()
                        prod_edit["categoria"] = nueva_cat_ed
                        prod_edit["unidad"] = nueva_uni_ed
                        prod_edit["precio_unitario"] = float(nuevo_precio_ed)
                        prod_edit["fecha_vencimiento"] = cad_str_ed

                        if eq_ed_chk:
                            prod_edit["unidad_menor"] = nuevo_uni_men_ed
                            prod_edit["factor_conversion"] = round(float(nuevo_factor_ed), 4)
                            prod_edit["precio_unidad_menor"] = round(float(nuevo_precio_men_ed), 2)
                        else:
                            prod_edit["unidad_menor"] = ""
                            prod_edit["factor_conversion"] = 0.0
                            prod_edit["precio_unidad_menor"] = 0.0

                        if cant_limpia_ed <= 0:
                            prod_edit["lotes"] = []
                            prod_edit["cantidad"] = 0.0
                            prod_edit["fecha_vencimiento"] = ""
                        else:
                            lotes_pri = [
                                l for l in prod_edit.get("lotes", [])
                                if str(l.get("unidad") or nueva_uni_ed).lower() == nueva_uni_ed.lower()
                            ]
                            if not lotes_pri:
                                lotes_pri = [{
                                    "id_lote": f"lote_ed_{datetime.now().strftime('%Y%m%d%H%M%S%f')}",
                                    "cantidad": cant_limpia_ed,
                                    "unidad": nueva_uni_ed,
                                    "fecha_vencimiento": cad_str_ed,
                                    "fecha_ingreso": prod_edit.get("fecha_registro", date.today().strftime("%Y-%m-%d")),
                                    "estado": prod_edit.get("estado", "Buen estado"),
                                    "origen": "Edición",
                                    "forzar_stock_suficiente": bool(prod_edit.get("forzar_stock_suficiente", False)),
                                }]
                            else:
                                lotes_pri = sorted(
                                    lotes_pri,
                                    key=lambda l: (l.get("fecha_vencimiento") or "9999-12-31", l.get("fecha_ingreso") or "")
                                )
                                lotes_pri[0]["cantidad"] = cant_limpia_ed
                                lotes_pri[0]["unidad"] = nueva_uni_ed
                                lotes_pri[0]["fecha_vencimiento"] = cad_str_ed
                                for extra_l in lotes_pri[1:]:
                                    extra_l["cantidad"] = 0.0
                                    extra_l["unidad"] = nueva_uni_ed
                            prod_edit["lotes"] = [l for l in lotes_pri if float(l.get("cantidad", 0.0)) > 0]
                            sincronizar_resumen_producto(prod_edit)

                        if nombre_anterior and nombre_anterior != prod_edit["nombre"]:
                            for c in datos.get("compras", []):
                                if c.get("producto") == nombre_anterior:
                                    c["producto"] = prod_edit["nombre"]
                            for v in datos.get("ventas", []):
                                if v.get("producto") == nombre_anterior:
                                    v["producto"] = prod_edit["nombre"]

                        guardar_datos(datos)
                        st.session_state["msg_editar_prod_inv"] = f"Producto '{prod_edit['nombre']}' actualizado."
                        st.rerun()

            st.divider()
            st.subheader("Lotes por producto")

            opciones_subcuadro = {
                f"{p['nombre']} · {formatear_cantidad_completa(p)}": p["id"]
                for p in datos["productos"]
            }
            sel_sub_label = st.selectbox(
                "Producto",
                list(opciones_subcuadro.keys()),
                key="sel_subcuadro_producto",
            )
            prod_sub = next(p for p in datos["productos"] if p["id"] == opciones_subcuadro[sel_sub_label])
            normalizar_lotes_producto(prod_sub)
            unidad_sub = prod_sub.get("unidad", unidades_disponibles[0])
            lotes_sub = [l for l in prod_sub["lotes"] if float(l.get("cantidad", 0.0)) > 0]

            fechas_lotes = [l.get("fecha_vencimiento", "") for l in lotes_sub if l.get("fecha_vencimiento")]
            proxima_fecha = min(fechas_lotes) if fechas_lotes else "Sin fecha"
            ultimo_ingreso = max((l.get("fecha_ingreso", "") for l in lotes_sub if l.get("fecha_ingreso")), default=prod_sub.get("fecha_registro", "N/A"))

            m_sub1, m_sub2, m_sub3 = st.columns(3)
            with m_sub1:
                tarjeta_metrica("Total acumulado", formatear_cantidad_completa(prod_sub), modo_oscuro=modo_oscuro, paleta=paleta_activa)
            with m_sub2:
                tarjeta_metrica("Próxima caducidad", proxima_fecha, modo_oscuro=modo_oscuro, paleta=paleta_activa)
            with m_sub3:
                tarjeta_metrica("Última entrada", ultimo_ingreso, modo_oscuro=modo_oscuro, paleta=paleta_activa)

            if lotes_sub:
                filas_lotes_sub = []
                for idx_l, l in enumerate(
                    sorted(lotes_sub, key=lambda x: (x.get("fecha_vencimiento") or "9999-12-31", x.get("fecha_ingreso") or "")),
                    start=1,
                ):
                    sit_l = clasificar_vencimiento_lote(l, prod_sub.get("estado", "Buen estado"), dias_aviso=dias_aviso_act)
                    dias_l = calcular_dias_restantes(l.get("fecha_vencimiento", ""))
                    es_reciente = "Sí" if l.get("fecha_ingreso") == ultimo_ingreso else "No"
                    filas_lotes_sub.append({
                        "Lote": f"Lote #{idx_l}",
                        "Cantidad": formatear_cantidad(float(l.get("cantidad", 0.0)), l.get("unidad", unidad_sub)),
                        "Entrada": l.get("fecha_ingreso", ""),
                        "Caducidad": l.get("fecha_vencimiento", "") or "Sin fecha",
                        "Días": dias_l if dias_l is not None else "-",
                        "Situación": sit_l,
                        "Reciente": es_reciente,
                    })
                renderizar_tabla_moderna(pd.DataFrame(filas_lotes_sub), modo_oscuro=modo_oscuro, enumerar=True)

            st.divider()
            st.subheader("Estado por producto")

            filas_estado = []
            for p in datos["productos"]:
                normalizar_lotes_producto(p)
                cant_num = float(p.get("cantidad", 0.0))
                dias_rest = calcular_dias_restantes(p.get("fecha_vencimiento", ""))
                situacion = clasificar_vencimiento(p, dias_aviso=dias_aviso_act)
                nivel_stk = clasificar_stock(
                    cant_num,
                    umbral_rojo=umbral_rojo_act,
                    umbral_amarillo=umbral_amarillo_act,
                    forzar_suficiente=bool(p.get("forzar_stock_suficiente", False)),
                    prod=p,
                    reglas_globales=reglas_inv,
                )
                filas_estado.append({
                    "Producto": p["nombre"],
                    "Categoría": p.get("categoria", "General"),
                    "Cantidad": formatear_cantidad_completa(p),
                    "Nivel Stock": nivel_stk,
                    "Caducidad": p.get("fecha_vencimiento", "") or "Sin fecha",
                    "Días": dias_rest if dias_rest is not None else "-",
                    "Estado": situacion,
                    "_situacion": situacion,
                    "_nivel_stock": nivel_stk,
                })

            df_estado = pd.DataFrame(filas_estado)
            if buscar_prod:
                df_estado = df_estado[
                    df_estado["Producto"].str.lower().str.contains(buscar_prod, na=False)
                    | df_estado["Categoría"].str.lower().str.contains(buscar_prod, na=False)
                ]
            mascara_cad_est = df_estado["_situacion"].isin(situaciones_filtro) if situaciones_filtro else pd.Series([True] * len(df_estado), index=df_estado.index)
            mascara_stk_est = df_estado["_nivel_stock"].isin(niveles_filtro) if niveles_filtro else pd.Series([True] * len(df_estado), index=df_estado.index)
            mascara_cat_est = df_estado["Categoría"].isin(categorias_filtro) if categorias_filtro else pd.Series([True] * len(df_estado), index=df_estado.index)

            df_estado = df_estado[mascara_cad_est & mascara_stk_est & mascara_cat_est].drop(columns=["Categoría"]).reset_index(drop=True)
            situaciones_est = df_estado["_situacion"].tolist()
            niveles_est = df_estado["_nivel_stock"].tolist()
            df_estado_visible = df_estado.drop(columns=["_situacion", "_nivel_stock"])

            renderizar_tabla_moderna(
                df_estado_visible,
                modo_oscuro=modo_oscuro,
                estilos_celdas=estilizar_celdas_estado(
                    df_estado_visible, situaciones_est, niveles_est, modo_oscuro=modo_oscuro
                ),
                enumerar=True,
            )

            st.divider()
            st.subheader("🔒 Eliminar registro")
            clave_inv_req = obtener_clave_seccion(datos, "inventario")
            opciones_eliminar = {
                f"{p['nombre']} · {p.get('categoria', 'General')} · {formatear_cantidad_completa(p)} · {fmt_quetzales(p.get('precio_unitario', 0.0))} · {p.get('fecha_vencimiento') or 'Sin fecha'}": p["id"]
                for p in datos["productos"]
            }
            sel_elim_label = st.selectbox("Producto", list(opciones_eliminar.keys()), key="sel_inv_borrar")
            preparar_confirmacion_eliminacion("inv_ultimo_sel_borrar", sel_elim_label, "conf_inv_borrar", "clave_elim_inv", "inv_limpiar_next")

            confirmar = st.checkbox("Confirmar eliminación", key="conf_inv_borrar")
            clave_inv = st.text_input("Contraseña *", type="password", key="clave_elim_inv")

            if st.button("Eliminar registro", type="primary", key="btn_elim_inv", disabled=not confirmar):
                if confirmar and clave_inv == clave_inv_req:
                    id_borrar = opciones_eliminar[sel_elim_label]
                    prod_obj = next((p for p in datos["productos"] if p["id"] == id_borrar), None)
                    if prod_obj:
                        mover_a_papelera(
                            datos,
                            "Producto",
                            prod_obj,
                            f"{prod_obj.get('nombre', '')} · {formatear_cantidad_completa(prod_obj)}",
                        )
                    datos["productos"] = [p for p in datos["productos"] if p["id"] != id_borrar]
                    guardar_datos(datos)
                    solicitar_limpieza_eliminacion("inv_limpiar_next")
                    st.rerun()
                elif confirmar:
                    st.error("Contraseña incorrecta.")
        else:
            st.session_state["conf_inv_borrar"] = False
            st.session_state["clave_elim_inv"] = ""
            st.session_state["inv_ultimo_sel_borrar"] = ""
            st.session_state["inv_limpiar_next"] = False
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin productos en inventario</p>
                    <p class="cuadro-vacio-desc">No hay productos registrados todavía.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # ==========================================================================
    # SECCIÓN 3: COMPRA Y REPOSICIÓN
    # ==========================================================================
    elif idx_act == 2:
        st.header(titulos_cfg[2])

        if "comp_lotes_extra" not in st.session_state:
            st.session_state["comp_lotes_extra"] = []

        if st.session_state.get("comp_reset_todo", False):
            st.session_state["comp_sel_producto_existente"] = "— Otro producto —"
            st.session_state["comp_input_nombre_nuevo"] = ""
            st.session_state["comp_sel_categoria"] = "General" if "General" in categorias_disponibles else categorias_disponibles[0]
            st.session_state["comp_input_cant"] = 0.0
            st.session_state["comp_sel_unidad"] = unidades_disponibles[0]
            st.session_state["comp_input_precio"] = 0.0
            st.session_state["comp_input_gasto"] = 0.0
            st.session_state["comp_sin_caducidad"] = False
            st.session_state["comp_fecha_cad"] = date.today() + timedelta(days=15)
            st.session_state["comp_multi_fechas"] = False
            st.session_state["comp_lotes_extra"] = []
            st.session_state["comp_forzar_suf"] = False
            st.session_state["comp_firma_seleccion"] = "— Otro producto —"
            st.session_state["comp_reset_todo"] = False

        productos_por_reponer = []
        if datos["productos"]:
            filas_alerta_rep = []
            for p in datos["productos"]:
                normalizar_lotes_producto(p)
                cant_num = float(p.get("cantidad", 0.0))
                nivel_stk = clasificar_stock(
                    cant_num,
                    umbral_rojo=umbral_rojo_act,
                    umbral_amarillo=umbral_amarillo_act,
                    forzar_suficiente=bool(p.get("forzar_stock_suficiente", False)),
                    prod=p,
                    reglas_globales=reglas_inv,
                )
                if nivel_stk in ("Poco producto", "Por surtir pronto"):
                    productos_por_reponer.append(p["nombre"])
                    filas_alerta_rep.append({
                        "Producto": p["nombre"],
                        "Categoría": p.get("categoria", "General"),
                        "Disponible": formatear_cantidad_completa(p),
                        "Stock": nivel_stk,
                        "Caducidad": p.get("fecha_vencimiento", "") or "Sin fecha",
                        "_cant_num": cant_num,
                        "_nivel_stock": nivel_stk,
                    })

            total_criticos = sum(1 for r in filas_alerta_rep if r["_nivel_stock"] == "Poco producto")
            total_preventivos = sum(1 for r in filas_alerta_rep if r["_nivel_stock"] == "Por surtir pronto")

            st.subheader("Por reponer")
            m_rep1, m_rep2 = st.columns(2)
            with m_rep1:
                tarjeta_metrica("Poco producto", str(total_criticos), modo_oscuro=modo_oscuro, paleta=paleta_activa)
            with m_rep2:
                tarjeta_metrica("Por surtir pronto", str(total_preventivos), modo_oscuro=modo_oscuro, paleta=paleta_activa)

            if filas_alerta_rep:
                df_rep = pd.DataFrame(filas_alerta_rep).sort_values("_cant_num", ascending=True).reset_index(drop=True)
                niveles_rep = df_rep["_nivel_stock"].tolist()
                df_rep_visible = df_rep.drop(columns=["_cant_num", "_nivel_stock"])
                renderizar_tabla_moderna(
                    df_rep_visible,
                    modo_oscuro=modo_oscuro,
                    estilos_celdas=estilizar_tabla_reposicion(df_rep_visible, niveles_rep, modo_oscuro=modo_oscuro),
                    enumerar=True,
                )

                col_rap1, col_rap2 = st.columns([2.5, 1.5])
                prod_rapido = col_rap1.selectbox(
                    "Producto",
                    sorted(set(productos_por_reponer)),
                    key="sel_reponer_ahora",
                )
                if col_rap2.button("Reponer ahora", key="btn_reponer_ahora"):
                    st.session_state["comp_sel_producto_existente"] = prod_rapido
                    st.session_state["comp_firma_seleccion"] = ""
                    st.rerun()
            st.divider()

        mapa_prod_existente = {}
        for p in datos["productos"]:
            clave_nom = p["nombre"].strip().lower()
            if clave_nom not in mapa_prod_existente:
                mapa_prod_existente[clave_nom] = p

        nombres_existentes = sorted({p["nombre"] for p in datos["productos"]})
        opciones_prod_comp = ["— Otro producto —"] + nombres_existentes

        if st.session_state.get("comp_sel_producto_existente") not in opciones_prod_comp:
            st.session_state["comp_sel_producto_existente"] = "— Otro producto —"

        c1, c2 = st.columns([2.2, 1.8])
        producto_elegido = c1.selectbox(
            "Producto existente",
            opciones_prod_comp,
            key="comp_sel_producto_existente",
        )
        nombre_nuevo = c2.text_input(
            "Nombre del producto *",
            key="comp_input_nombre_nuevo",
            disabled=(producto_elegido != "— Otro producto —"),
        )

        nombre_previo = "" if producto_elegido == "— Otro producto —" else producto_elegido
        prod_ref = mapa_prod_existente.get(nombre_previo.strip().lower()) if nombre_previo else None

        unidades_compra_opc = list(unidades_disponibles)
        if prod_ref and tiene_equivalencia_activa(prod_ref):
            u_pri_ref = prod_ref.get("unidad", unidades_disponibles[0])
            u_men_ref = prod_ref.get("unidad_menor")
            unidades_compra_opc = [u for u in [u_pri_ref, u_men_ref] if u]
            st.caption(
                f"Equivalencia activa: 1 {u_pri_ref} = {fmt_num(prod_ref.get('factor_conversion'))} {u_men_ref} · "
                f"Disponible actual: {formatear_cantidad_completa(prod_ref)}"
            )

        if st.session_state.get("comp_firma_seleccion") != producto_elegido:
            st.session_state["comp_firma_seleccion"] = producto_elegido
            st.session_state["comp_lotes_extra"] = []
            if prod_ref:
                normalizar_lotes_producto(prod_ref)
                cat_def = prod_ref.get("categoria", "General")
                if cat_def not in categorias_disponibles:
                    cat_def = "General" if "General" in categorias_disponibles else categorias_disponibles[0]
                uni_def = prod_ref.get("unidad", unidades_disponibles[0])
                if uni_def not in unidades_disponibles:
                    uni_def = unidades_disponibles[0]
                precio_def = float(prod_ref.get("precio_unitario", 0.0))

                fecha_cad_sugerida = date.today() + timedelta(days=15)
                fecha_venc_ref = prod_ref.get("fecha_vencimiento", "")
                fecha_reg_ref = prod_ref.get("fecha_registro", "")
                if fecha_venc_ref and fecha_reg_ref:
                    try:
                        d_v = datetime.strptime(str(fecha_venc_ref)[:10], "%Y-%m-%d").date()
                        d_r = datetime.strptime(str(fecha_reg_ref)[:10], "%Y-%m-%d").date()
                        margen_dias = max(0, (d_v - d_r).days)
                        fecha_cad_sugerida = date.today() + timedelta(days=margen_dias)
                    except ValueError:
                        fecha_cad_sugerida = date.today() + timedelta(days=15)

                st.session_state["comp_sel_categoria"] = cat_def
                st.session_state["comp_sel_unidad"] = uni_def
                st.session_state["comp_input_precio"] = precio_def
                st.session_state["comp_input_cant"] = 0.0
                st.session_state["comp_input_gasto"] = 0.0
                st.session_state["comp_sin_caducidad"] = False
                st.session_state["comp_fecha_cad"] = fecha_cad_sugerida
                st.session_state["comp_forzar_suf"] = bool(prod_ref.get("forzar_stock_suficiente", False))
            else:
                st.session_state["comp_sel_categoria"] = "General" if "General" in categorias_disponibles else categorias_disponibles[0]
                st.session_state["comp_sel_unidad"] = unidades_disponibles[0]
                st.session_state["comp_input_precio"] = 0.0
                st.session_state["comp_input_cant"] = 0.0
                st.session_state["comp_input_gasto"] = 0.0
                st.session_state["comp_sin_caducidad"] = False
                st.session_state["comp_fecha_cad"] = date.today() + timedelta(days=15)
                st.session_state["comp_forzar_suf"] = False

        if st.session_state.get("comp_sel_unidad") not in unidades_compra_opc:
            st.session_state["comp_sel_unidad"] = unidades_compra_opc[0]
        if "comp_input_cant" not in st.session_state:
            st.session_state["comp_input_cant"] = 0.0
        if "comp_input_gasto" not in st.session_state:
            st.session_state["comp_input_gasto"] = 0.0
        if "comp_sin_caducidad" not in st.session_state:
            st.session_state["comp_sin_caducidad"] = False
        if "comp_fecha_cad" not in st.session_state:
            st.session_state["comp_fecha_cad"] = date.today() + timedelta(days=15)
        if "comp_forzar_suf" not in st.session_state:
            st.session_state["comp_forzar_suf"] = False

        c3, c4, c5, c6 = st.columns([1.8, 1.7, 1.5, 2.0])
        categoria_compra = c3.selectbox("Categoría", categorias_disponibles, key="comp_sel_categoria")
        cant_comprada = c4.number_input("Cantidad *", min_value=0.0, step=1.0, key="comp_input_cant", format="%.2f")
        unidad_compra = c5.selectbox("Unidad *", unidades_compra_opc, key="comp_sel_unidad")
        precio_compra = c6.number_input("Precio unitario *", min_value=0.0, step=0.5, key="comp_input_precio", format="%.2f")

        sin_existencia_previa_comp = round(float(cant_comprada), 2) <= 0 and not (
            st.session_state.get("comp_multi_fechas")
            and sum(float(x.get("cantidad", 0.0)) for x in st.session_state.get("comp_lotes_extra", [])) > 0
        )

        c7, c8, c9 = st.columns([1.8, 2.2, 2.0])
        gasto_total = c7.number_input("Total gastado *", min_value=0.0, step=1.0, key="comp_input_gasto", format="%.2f")
        if sin_existencia_previa_comp:
            sin_caducidad_comp = True
            c8.caption("Cantidad 0: sin fecha de caducidad.")
            fecha_cad_nueva = c8.date_input("Fecha de caducidad", key="comp_fecha_cad", disabled=True)
        else:
            sin_caducidad_comp = c8.checkbox("Sin fecha de caducidad", key="comp_sin_caducidad")
            fecha_cad_nueva = c8.date_input("Fecha de caducidad", key="comp_fecha_cad", disabled=sin_caducidad_comp)
        forzar_suf_comp = c9.checkbox("Marcar como 'Stock suficiente'", key="comp_forzar_suf")

        multi_fechas_comp = st.checkbox("Múltiple selección de fecha de caducidad", key="comp_multi_fechas")
        if multi_fechas_comp:
            col_ce1, col_ce2, col_ce3 = st.columns([1.8, 1.5, 1.2])
            fecha_ce_in = col_ce1.date_input("Fecha de caducidad", value=date.today() + timedelta(days=30), key="comp_extra_fecha_in", disabled=sin_caducidad_comp)
            cant_ce_in = col_ce2.number_input("Cantidad", min_value=0.0, step=1.0, value=0.0, format="%.2f", key="comp_extra_cant_in")
            with col_ce3:
                st.markdown("<div style='height: 28px;'></div>", unsafe_allow_html=True)
                if st.button("Agregar fecha", key="btn_comp_add_lote"):
                    if float(cant_ce_in) > 0:
                        st.session_state["comp_lotes_extra"].append({
                            "cantidad": round(float(cant_ce_in), 2),
                            "fecha_vencimiento": "" if sin_caducidad_comp else fecha_ce_in.strftime("%Y-%m-%d"),
                        })
                        st.rerun()
                    else:
                        st.warning("La cantidad debe ser mayor a 0.")

            if st.session_state["comp_lotes_extra"]:
                for idx_ce, lce in enumerate(st.session_state["comp_lotes_extra"]):
                    col_cet, col_ceb = st.columns([3.5, 1.0])
                    col_cet.caption(
                        f"{lce['fecha_vencimiento'] or 'Sin fecha'} · {formatear_cantidad(lce['cantidad'], unidad_compra)}"
                    )
                    if col_ceb.button("Quitar", key=f"btn_quitar_comp_lote_{idx_ce}"):
                        st.session_state["comp_lotes_extra"].pop(idx_ce)
                        st.rerun()

        if st.button("Registrar compra", type="primary", key="btn_registrar_compra"):
            nombre_final = nombre_nuevo.strip() if producto_elegido == "— Otro producto —" else producto_elegido
            lotes_extra_comp = list(st.session_state.get("comp_lotes_extra", [])) if multi_fechas_comp else []
            cant_1_c = round(float(cant_comprada), 2)
            cant_extra_c = round(sum(float(x.get("cantidad", 0.0)) for x in lotes_extra_comp), 2)
            cant_c = round(cant_1_c + cant_extra_c, 2)
            gasto_c = round(float(gasto_total), 2)
            precio_in = float(precio_compra)

            if not nombre_final:
                st.warning("El nombre del producto es obligatorio.")
            elif cant_c < 0:
                st.warning("La cantidad no puede ser negativa.")
            elif cant_c > 0 and precio_in <= 0 and gasto_c <= 0:
                st.warning("Ingresa el precio unitario o el total gastado.")
            else:
                precio_c = precio_in if precio_in > 0 else (round(gasto_c / cant_c, 2) if cant_c > 0 else 0.0)
                if gasto_c == 0 and precio_c > 0 and cant_c > 0:
                    gasto_c = round(cant_c * precio_c, 2)

                cat_final_c = categoria_compra if categoria_compra in categorias_disponibles else "General"
                fecha_hoy_str = date.today().strftime("%Y-%m-%d")

                sin_existencia_comp = cant_c <= 0
                sin_fecha_efectiva_comp = sin_existencia_comp or bool(sin_caducidad_comp)
                fecha_cad_1_str = "" if sin_fecha_efectiva_comp else fecha_cad_nueva.strftime("%Y-%m-%d")
                
                lotes_a_sumar = []
                if not sin_existencia_comp:
                    if cant_1_c > 0:
                        lotes_a_sumar.append((cant_1_c, fecha_cad_1_str))
                    for lce in lotes_extra_comp:
                        lotes_a_sumar.append((
                            round(float(lce["cantidad"]), 2),
                            "" if sin_caducidad_comp else str(lce.get("fecha_vencimiento") or "").strip(),
                        ))
                lote_igual = next(
                    (p for p in datos["productos"]
                     if p["nombre"].lower() == nombre_final.lower()
                     and p.get("estado") == "Buen estado"),
                    None
                )

                if lote_igual:
                    normalizar_lotes_producto(lote_igual)
                    lote_igual["categoria"] = cat_final_c
                    lote_igual["forzar_stock_suficiente"] = bool(forzar_suf_comp)
                    if precio_c > 0:
                        if str(unidad_compra).lower() == str(lote_igual.get("unidad", "")).lower():
                            lote_igual["precio_unitario"] = precio_c
                        elif str(unidad_compra).lower() == str(lote_igual.get("unidad_menor", "")).lower():
                            lote_igual["precio_unidad_menor"] = precio_c

                    for cant_l, f_cad_l in lotes_a_sumar:
                        lote_misma_fecha = next(
                            (l for l in lote_igual["lotes"]
                             if str(l.get("fecha_vencimiento") or "") == f_cad_l
                             and str(l.get("unidad") or lote_igual.get("unidad")).lower() == str(unidad_compra).lower()
                             and l.get("estado", "Buen estado") == "Buen estado"),
                            None
                        )
                        if lote_misma_fecha:
                            lote_misma_fecha["cantidad"] = round(float(lote_misma_fecha["cantidad"]) + cant_l, 2)
                            lote_misma_fecha["fecha_ingreso"] = fecha_hoy_str
                            lote_misma_fecha["forzar_stock_suficiente"] = bool(forzar_suf_comp)
                        else:
                            lote_igual["lotes"].append({
                                "id_lote": f"lote_{datetime.now().strftime('%Y%m%d%H%M%S%f')}",
                                "cantidad": cant_l,
                                "unidad": unidad_compra,
                                "fecha_vencimiento": f_cad_l,
                                "fecha_ingreso": fecha_hoy_str,
                                "estado": "Buen estado",
                                "origen": "Compra",
                                "forzar_stock_suficiente": bool(forzar_suf_comp),
                            })
                    sincronizar_resumen_producto(lote_igual)
                else:
                    prod_id = datetime.now().strftime("%Y%m%d%H%M%S%f")
                    lotes_nuevos_prod = [
                        {
                            "id_lote": f"lote_{prod_id}_{idx_n}",
                            "cantidad": cant_l,
                            "unidad": unidad_compra,
                            "fecha_vencimiento": f_cad_l,
                            "fecha_ingreso": fecha_hoy_str,
                            "estado": "Buen estado",
                            "origen": "Compra",
                            "forzar_stock_suficiente": bool(forzar_suf_comp),
                        }
                        for idx_n, (cant_l, f_cad_l) in enumerate(lotes_a_sumar, start=1)
                    ]
                    fechas_n = [x[1] for x in lotes_a_sumar if x[1]]
                    datos["productos"].append({
                        "id": prod_id,
                        "nombre": nombre_final,
                        "categoria": cat_final_c,
                        "cantidad": cant_c,
                        "unidad": unidad_compra,
                        "precio_unitario": precio_c,
                        "unidad_menor": "",
                        "factor_conversion": 0.0,
                        "precio_unidad_menor": 0.0,
                        "fecha_vencimiento": min(fechas_n) if fechas_n else "",
                        "estado": "Buen estado",
                        "fecha_registro": fecha_hoy_str,
                        "forzar_stock_suficiente": bool(forzar_suf_comp),
                        "regla_stock_custom": {
                            "activo": False,
                            "umbral_rojo": umbral_rojo_act,
                            "umbral_amarillo": umbral_amarillo_act,
                            "dias_suficiente": dias_suf_act,
                            "dias_surtir": dias_sur_act,
                            "dias_bajo": dias_baj_act,
                        },
                        "lotes": lotes_nuevos_prod,
                    })

                if cant_c > 0 or gasto_c > 0:
                    fechas_unicas_comp = []
                    for _, f_cad_l in lotes_a_sumar:
                        etq_f = f_cad_l or "Sin fecha"
                        if etq_f not in fechas_unicas_comp:
                            fechas_unicas_comp.append(etq_f)
                    cad_hist_comp = ", ".join(fechas_unicas_comp) if fechas_unicas_comp else "Sin fecha"

                    datos["compras"].append({
                        "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                        "fecha": fecha_hoy_str,
                        "producto": nombre_final,
                        "categoria": cat_final_c,
                        "cantidad": cant_c,
                        "unidad": unidad_compra,
                        "caducidad": cad_hist_comp,
                        "total_gastado": gasto_c
                    })

                guardar_datos(datos)
                st.session_state["comp_reset_todo"] = True
                st.rerun()

        st.divider()
        st.subheader("Historial de compras")
        if datos["compras"]:
            total_invertido = sum(float(c.get("total_gastado", 0.0)) for c in datos["compras"])
            tarjeta_metrica("Total gastado en compras", fmt_quetzales(total_invertido), modo_oscuro=modo_oscuro, paleta=paleta_activa)

            filas_compras = [
                {
                    "Fecha": c.get("fecha", ""),
                    "Producto": c.get("producto", ""),
                    "Categoría": c.get("categoria", "General"),
                    "Cantidad": formatear_cantidad(c.get("cantidad", 0), c.get("unidad", unidades_disponibles[0])),
                    "Caducidad": c.get("caducidad", "") or "Sin fecha",
                    "Total": fmt_quetzales(c.get("total_gastado", 0.0))
                }
                for c in reversed(datos["compras"])
            ]
            renderizar_tabla_moderna(pd.DataFrame(filas_compras), modo_oscuro=modo_oscuro, enumerar=True)

            st.divider()
            st.subheader("🔒 Eliminar compra")
            clave_comp_req = obtener_clave_seccion(datos, "compras")
            opciones_comp_elim = {
                f"{c.get('fecha', '')} · {c.get('producto', '')} · {formatear_cantidad(c.get('cantidad', 0), c.get('unidad', unidades_disponibles[0]))} · {c.get('caducidad', 'N/A')} · {fmt_quetzales(c.get('total_gastado', 0.0))}": c["id"]
                for c in reversed(datos["compras"])
            }
            sel_comp_borrar = st.selectbox(
                "Compra",
                list(opciones_comp_elim.keys()),
                key="sel_comp_borrar"
            )
            preparar_confirmacion_eliminacion("comp_ultimo_sel_borrar", sel_comp_borrar, "conf_comp_borrar", "clave_elim_comp", "comp_limpiar_next")

            restar_stock_comp = st.checkbox(
                "Descontar del inventario",
                value=False,
                key="restar_stock_comp"
            )
            confirmar_comp = st.checkbox(
                "Confirmar eliminación",
                key="conf_comp_borrar"
            )
            clave_comp = st.text_input(
                "Contraseña *",
                type="password",
                key="clave_elim_comp"
            )

            if st.button("Eliminar compra", type="primary", key="btn_elim_comp", disabled=not confirmar_comp):
                if confirmar_comp and clave_comp == clave_comp_req:
                    id_comp_borrar = opciones_comp_elim[sel_comp_borrar]
                    compra_obj = next((c for c in datos["compras"] if c["id"] == id_comp_borrar), None)

                    if compra_obj:
                        mover_a_papelera(
                            datos,
                            "Compra",
                            compra_obj,
                            f"{compra_obj.get('producto', '')} · {formatear_cantidad(compra_obj.get('cantidad', 0), compra_obj.get('unidad', unidades_disponibles[0]))} · {fmt_quetzales(compra_obj.get('total_gastado', 0.0))}",
                        )
                        if restar_stock_comp:
                            cant_restar = float(compra_obj.get("cantidad", 0.0))
                            prod_nom = str(compra_obj.get("producto", "")).lower()
                            prod_uni = str(compra_obj.get("unidad", unidades_disponibles[0])).lower()

                            lote_obj = next(
                                (p for p in datos["productos"]
                                 if p["nombre"].lower() == prod_nom
                                 and p.get("estado") == "Buen estado"),
                                None
                            )
                            if lote_obj:
                                normalizar_lotes_producto(lote_obj)
                                descontar_con_equivalencia(lote_obj, cant_restar, prod_uni)

                    datos["compras"] = [c for c in datos["compras"] if c["id"] != id_comp_borrar]
                    guardar_datos(datos)
                    solicitar_limpieza_eliminacion("comp_limpiar_next")
                    st.rerun()
                elif confirmar_comp:
                    st.error("Contraseña incorrecta.")
        else:
            st.session_state["conf_comp_borrar"] = False
            st.session_state["clave_elim_comp"] = ""
            st.session_state["comp_ultimo_sel_borrar"] = ""
            st.session_state["comp_limpiar_next"] = False

    # ==========================================================================
    # SECCIÓN 4: REGISTRAR VENTA
    # ==========================================================================
    elif idx_act == 3:
        st.header(titulos_cfg[3])

        disponibles_venta = []
        for p in datos["productos"]:
            normalizar_lotes_producto(p)
            if p.get("estado") != "Buen estado":
                continue
            if float(p.get("cantidad", 0.0)) > 0 or (tiene_equivalencia_activa(p) and (obtener_total_en_unidad_menor(p) or 0.0) > 0):
                disponibles_venta.append(p)

        if disponibles_venta:
            if st.session_state.get("vta_reset_todo", False):
                st.session_state["sel_vta_label"] = "— Seleccionar —"
                st.session_state["vta_prod_id"] = ""
                st.session_state["vta_cant_acum"] = 0.0
                st.session_state["vta_input_cant"] = 0.0
                st.session_state["vta_precio_unit"] = 0.0
                st.session_state["vta_reset_todo"] = False

            opciones_vta = {
                f"{p['nombre']} · {p.get('categoria', 'General')} · {formatear_cantidad_completa(p)} · {p.get('fecha_vencimiento') or 'Sin fecha'} · {fmt_quetzales(p.get('precio_unitario', 0.0))}": p["id"]
                for p in disponibles_venta
            }
            lista_opciones_vta = ["— Seleccionar —"] + list(opciones_vta.keys())
            if st.session_state.get("sel_vta_label") not in lista_opciones_vta:
                st.session_state["sel_vta_label"] = "— Seleccionar —"

            sel_vta_label = st.selectbox("Producto *", lista_opciones_vta, key="sel_vta_label")

            if sel_vta_label == "— Seleccionar —":
                st.session_state["vta_prod_id"] = ""
                st.session_state["vta_input_cant"] = 0.0
                st.session_state["vta_precio_unit"] = 0.0

                with st.form("form_solo_venta_vacio", clear_on_submit=False):
                    v1, v2, v3 = st.columns(3)
                    v1.number_input("Cantidad *", min_value=0.0, step=1.0, key="vta_input_cant", format="%.2f", disabled=True)
                    v2.number_input("Precio unitario *", min_value=0.0, step=0.5, key="vta_precio_unit", format="%.2f", disabled=True)
                    with v3:
                        tarjeta_metrica("Total", fmt_quetzales(0.0), modo_oscuro=modo_oscuro, paleta=paleta_activa)
                    st.form_submit_button("Confirmar venta", disabled=True)
            else:
                prod_v = next(p for p in datos["productos"] if p["id"] == opciones_vta[sel_vta_label])
                normalizar_lotes_producto(prod_v)
                unidad_pri_v = prod_v.get("unidad", unidades_disponibles[0])
                es_eq_v = tiene_equivalencia_activa(prod_v)
                uni_men_v = prod_v.get("unidad_menor", "")

                if es_eq_v:
                    unidad_v = st.selectbox(
                        "Vender en unidad",
                        [unidad_pri_v, uni_men_v],
                        key=f"sel_uni_vta_{prod_v['id']}",
                    )
                else:
                    unidad_v = unidad_pri_v

                if str(unidad_v).lower() == str(uni_men_v).lower() and es_eq_v:
                    max_v = float(obtener_total_en_unidad_menor(prod_v) or 0.0)
                    precio_def_v = float(prod_v.get("precio_unidad_menor") or 0.0)
                    if precio_def_v <= 0 and float(prod_v.get("factor_conversion") or 0.0) > 0:
                        precio_def_v = round(float(prod_v.get("precio_unitario", 0.0)) / float(prod_v["factor_conversion"]), 2)
                else:
                    max_v = float(prod_v["cantidad"])
                    precio_def_v = float(prod_v["precio_unitario"])

                min_v = 0.0
                paso_v = 1.0 if max_v >= 1.0 else max(0.01, round(max_v / 4, 2))

                firma_vta_actual = f"{prod_v['id']}_{unidad_v}"
                if st.session_state.get("vta_prod_id") != firma_vta_actual:
                    st.session_state["vta_prod_id"] = firma_vta_actual
                    st.session_state["vta_cant_acum"] = 0.0
                    st.session_state["vta_input_cant"] = 0.0
                    st.session_state["vta_precio_unit"] = precio_def_v

                cant_actual_ses = min(max_v, max(0.0, round(float(st.session_state.get("vta_cant_acum", 0.0)), 2)))
                st.session_state["vta_cant_acum"] = cant_actual_ses
                if "vta_input_cant" not in st.session_state or float(st.session_state["vta_input_cant"]) > max_v:
                    st.session_state["vta_input_cant"] = cant_actual_ses

                col_r1, col_r2, col_r3 = st.columns([1.5, 1.5, 1.5])
                with col_r1:
                    if st.button(f"+1 {unidad_v}", key="btn_vta_mas_uno"):
                        nueva_c = min(max_v, round(float(st.session_state["vta_input_cant"]) + 1.0, 2))
                        st.session_state["vta_cant_acum"] = nueva_c
                        st.session_state["vta_input_cant"] = nueva_c
                        st.rerun()
                with col_r2:
                    if st.button(f"-1 {unidad_v}", key="btn_vta_menos_uno"):
                        nueva_c = max(0.0, round(float(st.session_state["vta_input_cant"]) - 1.0, 2))
                        st.session_state["vta_cant_acum"] = nueva_c
                        st.session_state["vta_input_cant"] = nueva_c
                        st.rerun()
                with col_r3:
                    if st.button("Reiniciar", key="btn_vta_reset"):
                        st.session_state["vta_cant_acum"] = 0.0
                        st.session_state["vta_input_cant"] = 0.0
                        st.rerun()

                with st.form("form_solo_venta", clear_on_submit=False):
                    v1, v2, v3 = st.columns(3)
                    cant_v = v1.number_input(
                        f"Cantidad {unidad_v} *",
                        min_value=min_v,
                        max_value=max_v,
                        step=paso_v,
                        key="vta_input_cant",
                        format="%.2f"
                    )
                    precio_v = v2.number_input(
                        "Precio unitario *",
                        min_value=0.0,
                        step=0.5,
                        key="vta_precio_unit",
                        format="%.2f"
                    )
                    total_ingreso_venta = round(float(cant_v) * float(precio_v), 2)
                    with v3:
                        tarjeta_metrica("Total", fmt_quetzales(total_ingreso_venta), modo_oscuro=modo_oscuro, paleta=paleta_activa)

                    registrar_vta = st.form_submit_button("Confirmar venta")

                    if registrar_vta:
                        cant_limpia = round(float(cant_v), 2)
                        if cant_limpia <= 0:
                            st.warning("La cantidad debe ser mayor a 0.")
                        elif float(precio_v) <= 0:
                            st.warning("El precio unitario debe ser mayor a 0.")
                        else:
                            total_limpio = round(cant_limpia * float(precio_v), 2)
                            caducidad_vendida = descontar_con_equivalencia(prod_v, cant_limpia, unidad_v)

                            datos["ventas"].append({
                                "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                                "fecha": date.today().strftime("%Y-%m-%d"),
                                "hora": datetime.now().strftime("%H:%M"),
                                "producto": prod_v["nombre"],
                                "cantidad": cant_limpia,
                                "unidad": unidad_v,
                                "caducidad_lote": caducidad_vendida,
                                "precio_unitario": float(precio_v),
                                "total": total_limpio
                            })

                            guardar_datos(datos)
                            st.session_state["vta_reset_todo"] = True
                            st.rerun()
        else:
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin productos disponibles para vender</p>
                    <p class="cuadro-vacio-desc">No hay existencias en buen estado.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

        total_ingresos_ventas = sum(float(v.get("total", 0.0)) for v in datos["ventas"])
        st.divider()
        tarjeta_metrica("Total acumulado de ventas", fmt_quetzales(total_ingresos_ventas), modo_oscuro=modo_oscuro, paleta=paleta_activa)

    # ==========================================================================
    # SECCIÓN 5: CONTROL DE VENTAS
    # ==========================================================================
    elif idx_act == 4:
        st.header(titulos_cfg[4])

        if datos["ventas"]:
            df_ventas = pd.DataFrame(datos["ventas"]).copy()
            df_ventas["fecha_dt"] = pd.to_datetime(df_ventas["fecha"], errors="coerce")
            df_ventas = df_ventas.dropna(subset=["fecha_dt"])
            df_ventas["total"] = df_ventas["total"].astype(float)
            if "caducidad_lote" not in df_ventas.columns:
                df_ventas["caducidad_lote"] = "Sin registro"
            else:
                df_ventas["caducidad_lote"] = df_ventas["caducidad_lote"].fillna("Sin registro").replace("", "Sin registro")

            f_v1, f_v2, f_v3 = st.columns(3)
            rango_rapido = f_v1.selectbox(
                "Periodo",
                ["Todo", "Hoy", "Últimos 7 días", "Últimos 30 días", "Personalizado"],
                key="filtro_periodo_ventas",
            )
            prods_venta_lista = sorted(df_ventas["producto"].dropna().unique().tolist())
            prods_venta_sel = f_v2.multiselect(
                "Producto",
                options=prods_venta_lista,
                default=[],
                placeholder="Todos",
                key="filtro_prod_ventas",
            )
            if rango_rapido == "Personalizado":
                fecha_min_d = df_ventas["fecha_dt"].min().date()
                fecha_max_d = max(df_ventas["fecha_dt"].max().date(), date.today())
                rango_fechas = f_v3.date_input(
                    "Fechas",
                    value=(fecha_min_d, fecha_max_d),
                    key="filtro_rango_fechas_ventas",
                )
            else:
                rango_fechas = None
                f_v3.empty()

            df_vf = df_ventas.copy()
            hoy_d = date.today()
            if rango_rapido == "Hoy":
                df_vf = df_vf[df_vf["fecha_dt"].dt.date == hoy_d]
            elif rango_rapido == "Últimos 7 días":
                df_vf = df_vf[df_vf["fecha_dt"].dt.date >= (hoy_d - timedelta(days=6))]
            elif rango_rapido == "Últimos 30 días":
                df_vf = df_vf[df_vf["fecha_dt"].dt.date >= (hoy_d - timedelta(days=29))]
            elif rango_rapido == "Personalizado" and isinstance(rango_fechas, (tuple, list)) and len(rango_fechas) == 2:
                d_ini, d_fin = rango_fechas
                df_vf = df_vf[(df_vf["fecha_dt"].dt.date >= d_ini) & (df_vf["fecha_dt"].dt.date <= d_fin)]

            if prods_venta_sel:
                df_vf = df_vf[df_vf["producto"].isin(prods_venta_sel)]

            total_general = float(df_vf["total"].sum()) if not df_vf.empty else 0.0
            num_ventas = len(df_vf)
            promedio_venta = float(df_vf["total"].mean()) if not df_vf.empty else 0.0

            df_compras_all = pd.DataFrame(datos["compras"]) if datos["compras"] else pd.DataFrame(columns=["fecha", "producto", "total_gastado"])
            if not df_compras_all.empty:
                df_compras_all["fecha_dt"] = pd.to_datetime(df_compras_all["fecha"], errors="coerce")
                df_compras_all["total_gastado"] = df_compras_all["total_gastado"].astype(float)
                df_cf = df_compras_all.dropna(subset=["fecha_dt"]).copy()
                if rango_rapido == "Hoy":
                    df_cf = df_cf[df_cf["fecha_dt"].dt.date == hoy_d]
                elif rango_rapido == "Últimos 7 días":
                    df_cf = df_cf[df_cf["fecha_dt"].dt.date >= (hoy_d - timedelta(days=6))]
                elif rango_rapido == "Últimos 30 días":
                    df_cf = df_cf[df_cf["fecha_dt"].dt.date >= (hoy_d - timedelta(days=29))]
                elif rango_rapido == "Personalizado" and isinstance(rango_fechas, (tuple, list)) and len(rango_fechas) == 2:
                    d_ini, d_fin = rango_fechas
                    df_cf = df_cf[(df_cf["fecha_dt"].dt.date >= d_ini) & (df_cf["fecha_dt"].dt.date <= d_fin)]
                if prods_venta_sel and "producto" in df_cf.columns:
                    df_cf = df_cf[df_cf["producto"].isin(prods_venta_sel)]
                total_compras_periodo = float(df_cf["total_gastado"].sum()) if not df_cf.empty else 0.0
            else:
                total_compras_periodo = 0.0

            balance_neto = round(total_general - total_compras_periodo, 2)

            m1, m2, m3, m4 = st.columns(4)
            with m1:
                tarjeta_metrica("Total en ventas", fmt_quetzales(total_general), modo_oscuro=modo_oscuro, paleta=paleta_activa)
            with m2:
                tarjeta_metrica("Compras", fmt_quetzales(total_compras_periodo), modo_oscuro=modo_oscuro, paleta=paleta_activa)
            with m3:
                tarjeta_metrica("Balance", fmt_quetzales(balance_neto), modo_oscuro=modo_oscuro, paleta=paleta_activa)
            with m4:
                tarjeta_metrica("Ventas / Promedio", f"{num_ventas} · {fmt_quetzales(promedio_venta)}", modo_oscuro=modo_oscuro, paleta=paleta_activa)

            st.divider()
            st.subheader("Historial de ventas")
            if not df_vf.empty:
                filas_hist = [
                    {
                        "Fecha": row["fecha"],
                        "Hora": row.get("hora", ""),
                        "Producto": row["producto"],
                        "Cantidad": formatear_cantidad(row["cantidad"], row.get("unidad", unidades_disponibles[0])),
                        "Caducidad": row.get("caducidad_lote", "Sin registro"),
                        "Precio": fmt_quetzales(row.get("precio_unitario", 0.0)),
                        "Total": fmt_quetzales(row.get("total", 0.0))
                    }
                    for _, row in df_vf.sort_values("fecha_dt", ascending=False).iterrows()
                ]
                renderizar_tabla_moderna(pd.DataFrame(filas_hist), modo_oscuro=modo_oscuro, enumerar=True)
            else:
                st.markdown(
                    """
                    <div class="cuadro-vacio">
                        <p class="cuadro-vacio-titulo">Sin ventas en este filtro</p>
                        <p class="cuadro-vacio-desc">No hay ventas para el filtro seleccionado.</p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

            st.divider()
            st.subheader("🔒 Eliminar venta")
            clave_vta_req = obtener_clave_seccion(datos, "ventas")
            opciones_vta_elim = {
                f"{v.get('fecha', '')} {v.get('hora', '')} · {v.get('producto', '')} · {formatear_cantidad(v.get('cantidad', 0), v.get('unidad', unidades_disponibles[0]))} · {v.get('caducidad_lote', 'Sin registro')} · {fmt_quetzales(v.get('total', 0.0))}": v["id"]
                for v in reversed(datos["ventas"])
            }
            sel_vta_borrar = st.selectbox("Venta", list(opciones_vta_elim.keys()), key="sel_vta_borrar")
            preparar_confirmacion_eliminacion("vta_ultimo_sel_borrar", sel_vta_borrar, "conf_vta_borrar", "clave_elim_vta", "vta_limpiar_next")

            confirmar_vta = st.checkbox("Confirmar eliminación", key="conf_vta_borrar")
            clave_vta = st.text_input("Contraseña *", type="password", key="clave_elim_vta")
            if st.button("Eliminar venta", type="primary", key="btn_elim_vta", disabled=not confirmar_vta):
                if confirmar_vta and clave_vta == clave_vta_req:
                    id_vta_borrar = opciones_vta_elim[sel_vta_borrar]
                    vta_obj = next((v for v in datos["ventas"] if v["id"] == id_vta_borrar), None)
                    if vta_obj:
                        mover_a_papelera(
                            datos,
                            "Venta",
                            vta_obj,
                            f"{vta_obj.get('producto', '')} · {formatear_cantidad(vta_obj.get('cantidad', 0), vta_obj.get('unidad', unidades_disponibles[0]))} · {fmt_quetzales(vta_obj.get('total', 0.0))}",
                        )
                    datos["ventas"] = [v for v in datos["ventas"] if v["id"] != id_vta_borrar]
                    guardar_datos(datos)
                    solicitar_limpieza_eliminacion("vta_limpiar_next")
                    st.rerun()
                elif confirmar_vta:
                    st.error("Contraseña incorrecta.")

            if not df_vf.empty:
                st.divider()
                st.subheader("Gráficas de ventas")

                st.subheader("Ventas por Día")
                serie_dia = (
                    df_vf.groupby(df_vf["fecha_dt"].dt.strftime("%Y-%m-%d"))["total"]
                    .sum()
                    .sort_index()
                )
                st.line_chart(serie_dia)

                st.subheader("Ventas por Semana")
                df_vf["inicio_semana"] = df_vf["fecha_dt"].dt.to_period("W-SUN").apply(lambda p: p.start_time.strftime("%Y-%m-%d"))
                serie_semana = (
                    df_vf.groupby("inicio_semana")["total"]
                    .sum()
                    .sort_index()
                )
                st.line_chart(serie_semana)

                st.subheader("Ventas por Mes")
                serie_mes = (
                    df_vf.groupby(df_vf["fecha_dt"].dt.to_period("M").astype(str))["total"]
                    .sum()
                    .sort_index()
                )
                st.line_chart(serie_mes)

                st.subheader("Ventas por Año")
                serie_anio = (
                    df_vf.groupby(df_vf["fecha_dt"].dt.year.astype(str))["total"]
                    .sum()
                    .sort_index()
                )
                st.line_chart(serie_anio)
        else:
            st.session_state["conf_vta_borrar"] = False
            st.session_state["clave_elim_vta"] = ""
            st.session_state["vta_ultimo_sel_borrar"] = ""
            st.session_state["vta_limpiar_next"] = False
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin ventas registradas</p>
                    <p class="cuadro-vacio-desc">No hay ventas en el historial.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # ==========================================================================
    # SECCIÓN 6: MERMA Y LIQUIDACIÓN
    # ==========================================================================
    elif idx_act == 5:
        st.header(titulos_cfg[5])

        tipo_mov = st.radio(
            "Tipo",
            [
                "Merma / Vencido",
                "Nuevo ingreso en mal estado",
                "Buen estado / Rebaja",
            ],
            horizontal=True,
            key="tipo_mov_merma",
        )

        if tipo_mov == "Merma / Vencido":
            productos_venc_o_por_vencer = [
                p for p in datos["productos"]
                if float(p.get("cantidad", 0.0)) > 0
                and clasificar_vencimiento(p, dias_aviso=dias_aviso_act) in ("Vencido", "Próximo a vencer", "Vencido / Mal estado")
            ]

            if productos_venc_o_por_vencer:
                opciones_m = {
                    f"{p['nombre']} · {clasificar_vencimiento(p, dias_aviso=dias_aviso_act)} · {formatear_cantidad_completa(p)} · {p.get('fecha_vencimiento') or 'Sin fecha'} · {fmt_quetzales(p.get('precio_unitario', 0.0))}": p["id"]
                    for p in productos_venc_o_por_vencer
                }
                sel_m_label = st.selectbox(
                    "Producto *",
                    list(opciones_m.keys()),
                    key="sel_prod_merma_venc",
                )
                prod_m = next(p for p in datos["productos"] if p["id"] == opciones_m[sel_m_label])
                normalizar_lotes_producto(prod_m)
                unidad_m = prod_m.get("unidad", unidades_disponibles[0])
                max_m = float(prod_m["cantidad"])
                precio_base_m = float(prod_m.get("precio_unitario", 0.0))
                paso_m = 1.0 if max_m >= 1.0 else max(0.01, round(max_m / 4, 2))

                with st.form("form_merma_perdida", clear_on_submit=True):
                    c_m1, c_m2, c_m3 = st.columns(3)
                    cant_m = c_m1.number_input(
                        f"Cantidad {unidad_m} *",
                        min_value=0.0,
                        max_value=max_m,
                        step=paso_m,
                        value=0.0,
                        format="%.2f",
                    )
                    costo_unit_m = c_m2.number_input(
                        "Costo unitario *",
                        min_value=0.0,
                        step=0.5,
                        value=precio_base_m,
                        format="%.2f",
                    )
                    motivo_m = c_m3.selectbox(
                        "Motivo",
                        ["Vencido", "Próximo a vencer", "Descarte"],
                    )
                    perdida_calc = round(float(cant_m) * float(costo_unit_m), 2)
                    tarjeta_metrica("Pérdida estimada", fmt_quetzales(perdida_calc), modo_oscuro=modo_oscuro, paleta=paleta_activa)

                    guardar_m = st.form_submit_button("Registrar merma")
                    if guardar_m:
                        cant_limpia = round(float(cant_m), 2)
                        if cant_limpia <= 0:
                            st.warning("La cantidad debe ser mayor a 0.")
                        elif float(costo_unit_m) <= 0:
                            st.warning("El costo unitario debe ser mayor a 0.")
                        else:
                            perdida_limpia = round(cant_limpia * float(costo_unit_m), 2)
                            cad_descontada = descontar_de_lotes(prod_m, cant_limpia)
                            datos["mermas"].append({
                                "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                                "fecha": date.today().strftime("%Y-%m-%d"),
                                "hora": datetime.now().strftime("%H:%M"),
                                "tipo_registro": "Merma / Vencido",
                                "producto": prod_m["nombre"],
                                "cantidad": cant_limpia,
                                "unidad": unidad_m,
                                "caducidad_lote": cad_descontada,
                                "motivo": motivo_m,
                                "precio_original": float(costo_unit_m),
                                "precio_aplicado": 0.0,
                                "descuento_pct": 100.0,
                                "monto_recuperado": 0.0,
                                "perdida_estimada": perdida_limpia,
                            })
                            guardar_datos(datos)
                            st.rerun()
            else:
                st.markdown(
                    """
                    <div class="cuadro-vacio">
                        <p class="cuadro-vacio-titulo">Sin productos vencidos o próximos a vencer</p>
                        <p class="cuadro-vacio-desc">No hay productos en este estado.</p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        elif tipo_mov == "Nuevo ingreso en mal estado":
            productos_disponibles_mal = [
                p for p in datos["productos"]
                if float(p.get("cantidad", 0.0)) > 0
            ]

            if productos_disponibles_mal:
                opciones_ni = {
                    f"{p['nombre']} · {p.get('categoria', 'General')} · {formatear_cantidad_completa(p)} · {p.get('fecha_registro', 'N/A')} · {p.get('fecha_vencimiento') or 'Sin fecha'}": p["id"]
                    for p in productos_disponibles_mal
                }
                sel_ni_label = st.selectbox(
                    "Producto *",
                    list(opciones_ni.keys()),
                    key="sel_prod_nuevo_mal",
                )
                prod_ni = next(p for p in datos["productos"] if p["id"] == opciones_ni[sel_ni_label])
                normalizar_lotes_producto(prod_ni)
                unidad_ni = prod_ni.get("unidad", unidades_disponibles[0])
                max_ni = float(prod_ni["cantidad"])
                precio_base_ni = float(prod_ni.get("precio_unitario", 0.0))
                paso_ni = 1.0 if max_ni >= 1.0 else max(0.01, round(max_ni / 4, 2))

                with st.form("form_nuevo_ingreso_mal_estado", clear_on_submit=True):
                    c_n1, c_n2, c_n3 = st.columns(3)
                    cant_ni = c_n1.number_input(
                        f"Cantidad {unidad_ni} *",
                        min_value=0.0,
                        max_value=max_ni,
                        step=paso_ni,
                        value=0.0,
                        format="%.2f",
                    )
                    costo_unit_ni = c_n2.number_input(
                        "Costo unitario *",
                        min_value=0.0,
                        step=0.5,
                        value=precio_base_ni,
                        format="%.2f",
                    )
                    motivo_ni = c_n3.selectbox(
                        "Motivo",
                        [
                            "Nuevo ingreso en mal estado",
                            "Mal estado",
                            "Lote defectuoso",
                            "Descarte",
                        ],
                    )
                    perdida_ni_calc = round(float(cant_ni) * float(costo_unit_ni), 2)
                    tarjeta_metrica("Pérdida estimada", fmt_quetzales(perdida_ni_calc), modo_oscuro=modo_oscuro, paleta=paleta_activa)

                    guardar_ni = st.form_submit_button("Registrar mal estado")
                    if guardar_ni:
                        cant_limpia = round(float(cant_ni), 2)
                        if cant_limpia <= 0:
                            st.warning("La cantidad debe ser mayor a 0.")
                        elif float(costo_unit_ni) <= 0:
                            st.warning("El costo unitario debe ser mayor a 0.")
                        else:
                            perdida_ni_limpia = round(cant_limpia * float(costo_unit_ni), 2)
                            cad_descontada = descontar_de_lotes(prod_ni, cant_limpia)
                            datos["mermas"].append({
                                "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                                "fecha": date.today().strftime("%Y-%m-%d"),
                                "hora": datetime.now().strftime("%H:%M"),
                                "tipo_registro": "Nuevo ingreso en mal estado",
                                "producto": prod_ni["nombre"],
                                "cantidad": cant_limpia,
                                "unidad": unidad_ni,
                                "caducidad_lote": cad_descontada,
                                "motivo": motivo_ni,
                                "precio_original": float(costo_unit_ni),
                                "precio_aplicado": 0.0,
                                "descuento_pct": 100.0,
                                "monto_recuperado": 0.0,
                                "perdida_estimada": perdida_ni_limpia,
                            })
                            guardar_datos(datos)
                            st.rerun()
            else:
                st.markdown(
                    """
                    <div class="cuadro-vacio">
                        <p class="cuadro-vacio-titulo">Sin productos en inventario</p>
                        <p class="cuadro-vacio-desc">No hay productos registrados.</p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        else:
            productos_disponibles_rebaja = [
                p for p in datos["productos"]
                if float(p.get("cantidad", 0.0)) > 0
            ]

            if productos_disponibles_rebaja:
                opciones_r = {
                    f"{p['nombre']} · {p.get('categoria', 'General')} · {formatear_cantidad_completa(p)} · {p.get('fecha_vencimiento') or 'Sin fecha'} · {fmt_quetzales(p.get('precio_unitario', 0.0))}": p["id"]
                    for p in productos_disponibles_rebaja
                }
                sel_r_label = st.selectbox(
                    "Producto *",
                    list(opciones_r.keys()),
                    key="sel_prod_rebaja",
                )
                prod_r = next(p for p in datos["productos"] if p["id"] == opciones_r[sel_r_label])
                normalizar_lotes_producto(prod_r)
                unidad_r = prod_r.get("unidad", unidades_disponibles[0])
                max_r = float(prod_r["cantidad"])
                precio_orig_r = float(prod_r.get("precio_unitario", 0.0))
                paso_r = 1.0 if max_r >= 1.0 else max(0.01, round(max_r / 4, 2))

                with st.form("form_rebaja_liquidacion", clear_on_submit=True):
                    r1, r2, r3 = st.columns(3)
                    cant_r = r1.number_input(
                        f"Cantidad {unidad_r} *",
                        min_value=0.0,
                        max_value=max_r,
                        step=paso_r,
                        value=0.0,
                        format="%.2f",
                    )
                    precio_rebaja_r = r2.number_input(
                        "Precio con rebaja *",
                        min_value=0.0,
                        step=0.5,
                        value=round(precio_orig_r * 0.8, 2) if precio_orig_r > 0 else 0.0,
                        format="%.2f",
                    )
                    motivo_r = r3.selectbox(
                        "Motivo",
                        ["Próximo a vencer", "Promoción / Liquidación", "Rebaja por cierre"],
                    )

                    monto_rec_calc = round(float(cant_r) * float(precio_rebaja_r), 2)
                    monto_orig_calc = round(float(cant_r) * precio_orig_r, 2)
                    dif_rebaja_calc = round(max(0.0, monto_orig_calc - monto_rec_calc), 2)
                    pct_desc = round(((precio_orig_r - float(precio_rebaja_r)) / precio_orig_r) * 100, 1) if precio_orig_r > 0 else 0.0

                    rm1, rm2 = st.columns(2)
                    with rm1:
                        tarjeta_metrica("Total a cobrar", fmt_quetzales(monto_rec_calc), modo_oscuro=modo_oscuro, paleta=paleta_activa)
                    with rm2:
                        tarjeta_metrica("Diferencia", fmt_quetzales(dif_rebaja_calc), modo_oscuro=modo_oscuro, paleta=paleta_activa)

                    guardar_r = st.form_submit_button("Registrar rebaja")
                    if guardar_r:
                        cant_limpia = round(float(cant_r), 2)
                        if cant_limpia <= 0:
                            st.warning("La cantidad debe ser mayor a 0.")
                        elif float(precio_rebaja_r) <= 0:
                            st.warning("El precio con rebaja debe ser mayor a 0.")
                        else:
                            monto_rec_limpio = round(cant_limpia * float(precio_rebaja_r), 2)
                            monto_orig_limpio = round(cant_limpia * precio_orig_r, 2)
                            dif_rebaja_limpia = round(max(0.0, monto_orig_limpio - monto_rec_limpio), 2)
                            cad_descontada = descontar_de_lotes(prod_r, cant_limpia)

                            datos["mermas"].append({
                                "id": datetime.now().strftime("%Y%m%d%H%M%S%f"),
                                "fecha": date.today().strftime("%Y-%m-%d"),
                                "hora": datetime.now().strftime("%H:%M"),
                                "tipo_registro": "Buen estado / Rebaja",
                                "producto": prod_r["nombre"],
                                "cantidad": cant_limpia,
                                "unidad": unidad_r,
                                "caducidad_lote": cad_descontada,
                                "motivo": motivo_r,
                                "precio_original": precio_orig_r,
                                "precio_aplicado": float(precio_rebaja_r),
                                "descuento_pct": pct_desc,
                                "monto_recuperado": monto_rec_limpio,
                                "perdida_estimada": dif_rebaja_limpia,
                            })
                            guardar_datos(datos)
                            st.rerun()
            else:
                st.markdown(
                    """
                    <div class="cuadro-vacio">
                        <p class="cuadro-vacio-titulo">Sin productos en inventario</p>
                        <p class="cuadro-vacio-desc">No hay productos disponibles.</p>
                    </div>
                    """,
                    unsafe_allow_html=True,
                )

        st.divider()
        st.subheader("Historial de merma y liquidación")

        total_merma_venc = sum(
            float(m.get("perdida_estimada", 0.0))
            for m in datos["mermas"]
            if m.get("tipo_registro") in ("Merma / Vencido", "Nuevo ingreso en mal estado")
        )
        total_rebaja_cobrado = sum(
            float(m.get("monto_recuperado", 0.0))
            for m in datos["mermas"]
            if m.get("tipo_registro") == "Buen estado / Rebaja"
        )
        total_rebaja_diferencia = sum(
            float(m.get("perdida_estimada", 0.0))
            for m in datos["mermas"]
            if m.get("tipo_registro") == "Buen estado / Rebaja"
        )

        k1, k2, k3 = st.columns(3)
        with k1:
            tarjeta_metrica("Desperdicio / pérdida", fmt_quetzales(total_merma_venc), modo_oscuro=modo_oscuro, paleta=paleta_activa)
        with k2:
            tarjeta_metrica("Cobrado en rebaja", fmt_quetzales(total_rebaja_cobrado), modo_oscuro=modo_oscuro, paleta=paleta_activa)
        with k3:
            tarjeta_metrica("Diferencia en rebaja", fmt_quetzales(total_rebaja_diferencia), modo_oscuro=modo_oscuro, paleta=paleta_activa)

        if datos["mermas"]:
            filas_mermas = []
            tipos_mermas = []
            for m in reversed(datos["mermas"]):
                t_reg = m.get("tipo_registro", "Merma / Vencido")
                tipos_mermas.append(t_reg)
                filas_mermas.append({
                    "Fecha": m.get("fecha", ""),
                    "Tipo": t_reg,
                    "Producto": m.get("producto", ""),
                    "Cantidad": formatear_cantidad(m.get("cantidad", 0), m.get("unidad", unidades_disponibles[0])),
                    "Caducidad": m.get("caducidad_lote", "Sin registro"),
                    "Motivo": m.get("motivo", ""),
                    "Cobrado": fmt_quetzales(m.get("monto_recuperado", 0.0)),
                    "Pérdida / Dif.": fmt_quetzales(m.get("perdida_estimada", 0.0)),
                })
            df_mermas_vis = pd.DataFrame(filas_mermas)
            renderizar_tabla_moderna(
                df_mermas_vis,
                modo_oscuro=modo_oscuro,
                estilos_celdas=estilizar_mermas(df_mermas_vis, tipos_mermas, modo_oscuro=modo_oscuro),
                enumerar=True,
            )

            st.divider()
            st.subheader("🔒 Eliminar registro")
            clave_merma_req = obtener_clave_seccion(datos, "mermas")
            opciones_merma_elim = {
                f"{m.get('fecha', '')} · {m.get('tipo_registro', 'Merma / Vencido')} · {m.get('producto', '')} · {formatear_cantidad(m.get('cantidad', 0), m.get('unidad', unidades_disponibles[0]))} · {m.get('caducidad_lote', 'Sin registro')} · {fmt_quetzales(m.get('perdida_estimada', 0.0))}": m["id"]
                for m in reversed(datos["mermas"])
            }
            sel_merma_borrar = st.selectbox("Registro", list(opciones_merma_elim.keys()), key="sel_merma_borrar")
            preparar_confirmacion_eliminacion("merma_ultimo_sel_borrar", sel_merma_borrar, "conf_merma_borrar", "clave_elim_merma", "merma_limpiar_next")

            confirmar_merma = st.checkbox("Confirmar eliminación", key="conf_merma_borrar")
            clave_merma = st.text_input("Contraseña *", type="password", key="clave_elim_merma")

            if st.button("Eliminar registro", type="primary", key="btn_elim_merma", disabled=not confirmar_merma):
                if confirmar_merma and clave_merma == clave_merma_req:
                    id_merma_borrar = opciones_merma_elim[sel_merma_borrar]
                    merma_obj = next((m for m in datos["mermas"] if m["id"] == id_merma_borrar), None)
                    if merma_obj:
                        mover_a_papelera(
                            datos,
                            "Merma",
                            merma_obj,
                            f"{merma_obj.get('producto', '')} · {formatear_cantidad(merma_obj.get('cantidad', 0), merma_obj.get('unidad', unidades_disponibles[0]))} · {merma_obj.get('tipo_registro', '')}",
                        )
                    datos["mermas"] = [m for m in datos["mermas"] if m["id"] != id_merma_borrar]
                    guardar_datos(datos)
                    solicitar_limpieza_eliminacion("merma_limpiar_next")
                    st.rerun()
                elif confirmar_merma:
                    st.error("Contraseña incorrecta.")
        else:
            st.session_state["conf_merma_borrar"] = False
            st.session_state["clave_elim_merma"] = ""
            st.session_state["merma_ultimo_sel_borrar"] = ""
            st.session_state["merma_limpiar_next"] = False
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin registros de merma o liquidación</p>
                    <p class="cuadro-vacio-desc">No hay registros todavía.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

    # ==========================================================================
    # SECCIÓN 7: NOTIFICACIONES URGENTES
    # ==========================================================================
    else:
        st.header(titulos_cfg[6])

        total_urgentes = sum(1 for a in alertas_activas if a.get("_orden") == 1)
        total_preventivas_n = sum(1 for a in alertas_activas if a.get("_orden") == 2)
        descartadas_actuales = datos.get("notificaciones_descartadas", [])

        n1, n2, n3 = st.columns(3)
        with n1:
            tarjeta_metrica("Alertas urgentes", str(total_urgentes), modo_oscuro=modo_oscuro, paleta=paleta_activa)
        with n2:
            tarjeta_metrica("Avisos preventivos", str(total_preventivas_n), modo_oscuro=modo_oscuro, paleta=paleta_activa)
        with n3:
            tarjeta_metrica("Ocultas", str(len(descartadas_actuales)), modo_oscuro=modo_oscuro, paleta=paleta_activa)

        st.divider()

        if alertas_activas:
            df_notif = pd.DataFrame(alertas_activas).reset_index(drop=True)
            tipos_notif_lista = sorted(df_notif["Alerta"].unique().tolist())
            tipos_notif_sel = st.multiselect(
                "Tipo de alerta",
                options=tipos_notif_lista,
                default=[],
                placeholder="Todos",
                key="filtro_tipo_notif",
            )
            if tipos_notif_sel:
                df_notif = df_notif[df_notif["Alerta"].isin(tipos_notif_sel)].reset_index(drop=True)

            estilos_notif = df_notif["_estilo"].tolist()
            df_notif_visible = df_notif[["Alerta", "Producto", "Categoría", "Cantidad", "Caducidad", "Días", "Detalle"]]

            renderizar_tabla_moderna(
                df_notif_visible,
                modo_oscuro=modo_oscuro,
                estilos_celdas=estilizar_notificaciones(df_notif_visible, estilos_notif, modo_oscuro=modo_oscuro),
                enumerar=True,
                            )
            st.divider()
            st.subheader("Ocultar notificación")
            clave_notif_req = obtener_clave_seccion(datos, "notificaciones")
            opciones_ocultar = {
                f"{a['Alerta']} · {a['Producto']} · {a['Detalle']}": a["clave_notif"]
                for a in alertas_activas
            }
            sel_notif_ocultar = st.selectbox(
                "Notificación",
                list(opciones_ocultar.keys()),
                key="sel_notif_ocultar",
            )
            clave_notif_in = st.text_input(
                "Contraseña *",
                type="password",
                key="clave_ocultar_notif",
            )
            if st.button("Ocultar notificación", key="btn_ocultar_notif"):
                if clave_notif_in == clave_notif_req:
                    c_notif = opciones_ocultar[sel_notif_ocultar]
                    datos.setdefault("notificaciones_descartadas", [])
                    if c_notif not in datos["notificaciones_descartadas"]:
                        datos["notificaciones_descartadas"].append(c_notif)
                        guardar_datos(datos)
                    st.rerun()
                else:
                    st.error("Contraseña incorrecta.")
        else:
            st.markdown(
                """
                <div class="cuadro-vacio">
                    <p class="cuadro-vacio-titulo">Sin alertas pendientes</p>
                    <p class="cuadro-vacio-desc">Todo está al día.</p>
                </div>
                """,
                unsafe_allow_html=True,
            )

        if descartadas_actuales:
            st.divider()
            st.subheader("Notificaciones ocultas")
            clave_notif_req = obtener_clave_seccion(datos, "notificaciones")
            clave_rest_notif = st.text_input(
                "Contraseña *",
                type="password",
                key="clave_rest_notif",
            )
            if st.button("Restaurar alertas ocultas", key="btn_rest_notif"):
                if clave_rest_notif == clave_notif_req:
                    datos["notificaciones_descartadas"] = []
                    guardar_datos(datos)
                    st.rerun()
                else:
                    st.error("Contraseña incorrecta.")
