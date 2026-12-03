"""
engine.py - Motor integrado de Don Belisario (Bots 1 a 4)

Reproduce, regla por regla, la lógica de las 4 automatizaciones OpenRPA originales:
  Bot 1  Conciliación  : ventas x recetas vs stock  -> consumo_consolidado.xlsx
  Bot 2  Reporte KPI   : indicadores ejecutivos por correo
  Bot 3  Caducidad FEFO: lotes a 72h / 48h / 24h / vencidos -> alertas_caducidad.xlsx
  Bot 4  Compras       : orden sugerida (colchón 15 %) con aprobación humana -> orden_compra.xlsx

No necesita OpenRPA ni Microsoft Excel (usa openpyxl), por eso puede correr en
cualquier tienda dentro de la interfaz gráfica (app.py) o desde la línea de comandos.
"""
from __future__ import annotations

import csv
import smtplib
import ssl
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable, Optional

import openpyxl
from email.message import EmailMessage
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

LogFn = Callable[[str], None]

# ----------------------------------------------------------------------------
# Contrato de archivos (idéntico al de los bots originales)
# ----------------------------------------------------------------------------
COLUMNAS = {
    "ventas.xlsx": ["Local", "Producto", "Cantidad"],
    "receta.xlsx": ["Producto", "Insumo", "CantidadPorUnidad"],
    "stock.xlsx": ["Local", "Insumo", "StockActual"],
    "lotes.xlsx": ["Local", "Insumo", "Lote", "FechaVencimiento", "CantidadLote"],
}
COLUMNAS_STOCK_COMPRA = ["ConsumoRequerido", "PrecioUnitario_PEN", "TiendaProveedor"]
ENCABEZADOS_PLANTILLA = {
    "ventas.xlsx": (["Fecha", "Local", "Producto", "Cantidad"], [["20/11/2026", "Miraflores", "1/4 Pollo", 42]]),
    "receta.xlsx": (["Producto", "Insumo", "CantidadPorUnidad"], [["1/4 Pollo", "Pollo entero (kg)", 0.45]]),
    "stock.xlsx": (
        ["Local", "Insumo", "StockActual", "ConsumoRequerido", "PrecioUnitario_PEN", "TiendaProveedor"],
        [["Miraflores", "Pollo entero (kg)", 95, 130, 14.5, "San Fernando"]],
    ),
    "lotes.xlsx": (
        ["Local", "Insumo", "Lote", "FechaVencimiento", "CantidadLote"],
        [["Miraflores", "Pollo entero (kg)", "LOT-MF-001", "22/11/2026", 18]],
    ),
}

NIVELES = [  # (límite de días, nivel, acción sugerida) - textos tal cual los bots originales
    (-1, "VENCIDO", "Registrar merma de inmediato"),
    (1, "24h", "Usar hoy (FEFO) o activar promocion"),
    (2, "48h", "Priorizar su uso en el menu de manana"),
    (3, "72h", "Revisar consumo planificado"),
]
FORMATOS_FECHA = ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"]


# ----------------------------------------------------------------------------
# Configuración (config.ini: mismo archivo para la app y para OpenRPA)
# ----------------------------------------------------------------------------
@dataclass
class Config:
    base: Path
    smtp_host: str = "smtp.gmail.com"
    smtp_port: int = 587
    smtp_user: str = ""
    smtp_password: str = ""
    mail_to: str = ""
    margen: float = 1.15            # colchón de seguridad del Bot 4
    fuente_consumo: str = "columna"  # "columna" (original) | "bot1" (integrado)
    modo_correo: str = "separado"    # "separado" (3 correos, original) | "unico" (1 consolidado)

    @property
    def logs(self) -> Path:
        return self.base / "Logs"

    def ruta(self, nombre: str) -> Path:
        return self.base / nombre


def cargar_config(base: Path | str) -> Config:
    base = Path(base)
    cfg = Config(base=base)
    ini = base / "config.ini"
    if not ini.exists():
        return cfg
    datos: dict[str, str] = {}
    for linea in ini.read_text(encoding="utf-8-sig").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        k, _, v = linea.partition("=")
        datos[k.strip().upper()] = v.strip()
    cfg.smtp_host = datos.get("SMTP_HOST", cfg.smtp_host)
    cfg.smtp_port = int(datos.get("SMTP_PORT", cfg.smtp_port) or 587)
    cfg.smtp_user = datos.get("SMTP_USER", "")
    cfg.smtp_password = datos.get("SMTP_APP_PASSWORD", "").replace(" ", "")
    cfg.mail_to = datos.get("MAIL_TO", "")
    cfg.margen = float(datos.get("MARGEN_SEGURIDAD", cfg.margen) or 1.15)
    cfg.fuente_consumo = datos.get("FUENTE_CONSUMO", cfg.fuente_consumo).lower()
    cfg.modo_correo = datos.get("MODO_CORREO", cfg.modo_correo).lower()
    return cfg


def guardar_config(cfg: Config) -> None:
    cfg.base.mkdir(parents=True, exist_ok=True)
    texto = (
        "# Configuración de Don Belisario - Control de Inventario\n"
        "# Este archivo lo leen la aplicación de escritorio y el workflow de OpenRPA.\n"
        "# NO lo compartas ni lo subas a ningún repositorio: contiene la clave de aplicación.\n"
        f"SMTP_HOST={cfg.smtp_host}\n"
        f"SMTP_PORT={cfg.smtp_port}\n"
        f"SMTP_USER={cfg.smtp_user}\n"
        f"SMTP_APP_PASSWORD={cfg.smtp_password}\n"
        f"MAIL_TO={cfg.mail_to}\n"
        f"MARGEN_SEGURIDAD={cfg.margen}\n"
        f"FUENTE_CONSUMO={cfg.fuente_consumo}\n"
        f"MODO_CORREO={cfg.modo_correo}\n"
    )
    (cfg.base / "config.ini").write_text(texto, encoding="utf-8")


# ----------------------------------------------------------------------------
# Utilidades
# ----------------------------------------------------------------------------
def fmt_num(x: float) -> str:
    """Igual que double.ToString() de C#: 4.0 -> '4', 5.5 -> '5.5'."""
    return "%.12g" % x


def fmt2(x: float) -> str:
    return f"{x:.2f}"


def parse_num(v) -> Optional[float]:
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(",", ".")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def parse_fecha(v) -> date:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, (int, float)):
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    texto = str(v).strip().split(" ")[0]
    for f in FORMATOS_FECHA:
        try:
            return datetime.strptime(texto, f).date()
        except ValueError:
            continue
    raise ValueError(f"formato de fecha no reconocido: '{v}'")


def limpiar(s) -> str:
    return str(s).replace(";", ",").replace("\r", " ").replace("\n", " ")


def leer_tabla(path: Path, hoja: str | None = None) -> tuple[list[str], list[dict]]:
    """Lee un .xlsx como lista de dicts (primera fila = encabezados, filas vacías ignoradas)."""
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except PermissionError:
        raise PermissionError(f"No se puede abrir '{path.name}'. Ciérralo en Excel e inténtalo de nuevo.")
    try:
        ws = wb[hoja] if hoja and hoja in wb.sheetnames else wb.worksheets[0]
        it = ws.iter_rows(values_only=True)
        cab = next(it, None) or []
        headers = [str(h).strip() if h is not None else "" for h in cab]
        filas = []
        for r in it:
            if r is None or all(v is None or str(v).strip() == "" for v in r):
                continue
            filas.append({h: v for h, v in zip(headers, r) if h})
        return headers, filas
    finally:
        wb.close()


def exigir(headers: list[str], requeridas: list[str], archivo: str) -> None:
    for c in requeridas:
        if c not in headers:
            raise ValueError(f"Falta la columna obligatoria '{c}' en {archivo}.")


def _txt(v, defecto="") -> str:
    return defecto if v is None else str(v).strip()


# ----------------------------------------------------------------------------
# Resultados
# ----------------------------------------------------------------------------
@dataclass
class Mensaje:
    asunto: str
    cuerpo: str
    adjuntos: list[Path] = field(default_factory=list)
    remitente: str = "RPA Don Belisario"


@dataclass
class Res1:
    filas: list[dict]
    ventas_proc: int
    omitidas: int
    sin_receta: list[str]
    alertas: int
    fechas: list[str]


@dataclass
class Res2:
    total: int
    alertas: int
    pct: float
    deficit: float
    critico_fila: str
    critico_acum: str
    por_local: dict[str, int]
    mensaje: Mensaje
    resumen_log: str


@dataclass
class Res3:
    filas: list[dict]
    invalidas: list[str]
    mensaje: Optional[Mensaje]


@dataclass
class Res4:
    filas: list[dict]
    costo_total: float
    invalidas: list[str]
    mensaje: Optional[Mensaje]


@dataclass
class Corrida:
    inicio: datetime
    hoy: date
    enviar: bool
    res1: Optional[Res1] = None
    res2: Optional[Res2] = None
    res3: Optional[Res3] = None
    res4: Optional[Res4] = None
    estado: dict[int, str] = field(default_factory=dict)  # 1..4 -> OK | ERROR | SIMULADO | SIN_DATOS
    errores: dict[int, str] = field(default_factory=dict)
    envio: str = ""


# ----------------------------------------------------------------------------
# Auditoría (mismos CSV y mismas columnas que los bots originales)
# ----------------------------------------------------------------------------
CABECERAS_LOG = {
    1: "Timestamp;EstadoEjecucion;VentasProcesadas;FilasOmitidas;InsumosEvaluados;AlertasQuiebre;ProductosSinReceta",
    2: "Timestamp;EstadoEnvio;Intentos;InsumosEvaluados;AlertasQuiebre;PorcentajeQuiebre;DeficitTotal;Detalle",
    3: "FechaHora;Estado;LotesEnAlerta;Detalle",
    4: "FechaHora;Estado;InsumosOrdenados;Detalle",
}


def _ts() -> str:
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def log_csv(cfg: Config, nombre: str, cabecera: str, linea: str) -> None:
    cfg.logs.mkdir(parents=True, exist_ok=True)
    ruta = cfg.logs / nombre
    nuevo = not ruta.exists()
    with open(ruta, "a", encoding="utf-8-sig" if nuevo else "utf-8", newline="") as f:
        if nuevo:
            f.write(cabecera + "\n")
        f.write(linea + "\n")


def log_bot(cfg: Config, n: int, linea: str) -> None:
    log_csv(cfg, f"auditoria_solucion{n}.csv", CABECERAS_LOG[n], linea)


# ----------------------------------------------------------------------------
# Envío de correo (SMTP + TLS 1.2, hasta 3 reintentos, igual que los bots)
# ----------------------------------------------------------------------------
def enviar_correo(cfg: Config, m: Mensaje, intentos: int = 3, espera: float = 2.0) -> int:
    if not (cfg.smtp_user and cfg.smtp_password and cfg.mail_to):
        raise RuntimeError("Falta configurar el correo (remitente, clave de aplicación y destinatario).")
    msg = EmailMessage()
    msg["From"] = f"{m.remitente} <{cfg.smtp_user}>"
    msg["To"] = cfg.mail_to
    msg["Subject"] = m.asunto
    msg.set_content(m.cuerpo)
    for p in m.adjuntos:
        msg.add_attachment(
            Path(p).read_bytes(), maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet", filename=Path(p).name,
        )
    ctx = ssl.create_default_context()
    ctx.minimum_version = ssl.TLSVersion.TLSv1_2
    for i in range(1, intentos + 1):
        try:
            with smtplib.SMTP(cfg.smtp_host, cfg.smtp_port, timeout=15) as s:
                s.starttls(context=ctx)
                s.login(cfg.smtp_user, cfg.smtp_password)
                s.send_message(msg)
            return i
        except Exception as e:  # noqa: BLE001
            if i == intentos:
                raise RuntimeError(f"Fallo al enviar correo tras {intentos} intentos: {e}")
            time.sleep(espera)
    return intentos


# ----------------------------------------------------------------------------
# BOT 1 - Conciliación: consumo teórico (ventas x receta) vs stock
# ----------------------------------------------------------------------------
def bot1_conciliar(ventas: list[dict], receta: list[dict], stock: list[dict]) -> Res1:
    if not ventas:
        raise ValueError("El archivo ventas.xlsx no contiene registros válidos para procesar.")
    if not receta:
        raise ValueError("El maestro receta.xlsx está vacío.")
    if not stock:
        raise ValueError("El inventario stock.xlsx está vacío.")

    consumo: dict[tuple[str, str], float] = {}
    sin_receta: list[str] = []
    procesadas = omitidas = 0
    fechas: set[str] = set()

    for v in ventas:
        local, prod = _txt(v.get("Local")), _txt(v.get("Producto"))
        if not local or not prod:
            omitidas += 1
            continue
        cant = parse_num(v.get("Cantidad")) or 0.0
        if cant <= 0:
            omitidas += 1
            continue
        procesadas += 1
        if v.get("Fecha") is not None:
            fechas.add(str(v["Fecha"]).split(" ")[0])
        hallada = False
        for r in receta:
            if _txt(r.get("Producto")).lower() == prod.lower():
                hallada = True
                insumo = _txt(r.get("Insumo"))
                cpu = parse_num(r.get("CantidadPorUnidad")) or 0.0
                clave = (local, insumo)
                consumo[clave] = consumo.get(clave, 0.0) + cant * cpu
        if not hallada and prod not in sin_receta:
            sin_receta.append(prod)

    filas: list[dict] = []
    alertas = 0
    for (local, insumo), total in consumo.items():
        teorico = round(total, 2)
        stock_actual, hallado = 0.0, False
        for s in stock:
            if _txt(s.get("Local")).lower() == local.lower() and _txt(s.get("Insumo")).lower() == insumo.lower():
                stock_actual = round(parse_num(s.get("StockActual")) or 0.0, 2)
                hallado = True
                break
        dif = round(stock_actual - teorico, 2)
        if not hallado:
            estado = "ALERTA - Insumo no registrado en stock"
            alertas += 1
        elif dif < 0:
            estado = "ALERTA - posible quiebre"
            alertas += 1
        else:
            estado = "OK"
        filas.append({"Local": local, "Insumo": insumo, "ConsumoTeorico": teorico,
                      "StockActual": stock_actual, "Diferencia": dif, "Estado": estado})
    filas.sort(key=lambda f: (f["Estado"].lower(), f["Diferencia"]))  # alertas primero
    return Res1(filas, procesadas, omitidas, sin_receta, alertas, sorted(fechas))


# ----------------------------------------------------------------------------
# BOT 2 - Indicadores ejecutivos
# ----------------------------------------------------------------------------
def bot2_kpis(filas: list[dict], corte: Optional[datetime] = None, adjunto: Optional[Path] = None) -> Res2:
    if not filas:
        raise ValueError("La hoja 'Consolidado' no contiene registros para generar el reporte.")
    corte = corte or datetime.now()
    total = len(filas)
    alertas = 0
    deficit = 0.0
    por_local: dict[str, int] = {}
    peor, critico = 0.0, "Ninguno"
    acum: dict[str, float] = {}
    for f in filas:
        local = _txt(f.get("Local"), "Sin Local")
        insumo = _txt(f.get("Insumo"), "Sin Nombre")
        estado = _txt(f.get("Estado"))
        dif = parse_num(f.get("Diferencia")) or 0.0
        if estado.upper().startswith("ALERTA"):
            alertas += 1
            deficit += dif
            por_local[local] = por_local.get(local, 0) + 1
            acum[insumo] = acum.get(insumo, 0.0) + dif
            if dif < peor:
                peor = dif
                critico = f"{insumo} ({local}: {fmt2(dif)})"
    pct = alertas * 100.0 / total if total else 0.0
    critico_acum = "Ninguno"
    if acum:
        ins, val = min(acum.items(), key=lambda kv: kv[1])
        if val < 0:
            critico_acum = f"{ins} ({fmt2(val)} acumulado)"

    asunto = f"Reporte de Indicadores de Inventario ({alertas} Alertas) - Don Belisario - {corte:%d/%m/%Y}"
    t = [
        "=" * 58,
        "REPORTE EJECUTIVO DE INDICADORES DE INVENTARIO",
        "Cadena: Don Belisario (NG Restaurants - Intercorp)",
        f"Fecha y hora de corte: {corte:%d/%m/%Y %H:%M}",
        "=" * 58,
        "",
        "1. RESUMEN GLOBAL DE OPERACIÓN:",
        f"   - Total de insumos evaluados: {total}",
        f"   - Insumos en alerta de quiebre: {alertas}",
        f"   - Porcentaje de riesgo de quiebre: {pct:.1f}%",
        f"   - Déficit acumulado en alertas: {fmt2(deficit)} unidades/kg",
        f"   - Insumo más crítico detectado: {critico}",
        f"   - Insumo con mayor déficit acumulado (todos los locales): {critico_acum}",
        "",
        "2. DESGLOSE DE ALERTAS POR LOCAL:",
    ]
    if por_local:
        t += [f"   * {k}: {v} insumo(s) en alerta de quiebre" for k, v in por_local.items()]
    else:
        t.append("   * Todos los locales operan con stock suficiente (0 alertas).")
    t += ["", "Se adjunta el libro Excel (consumo_consolidado.xlsx) con el Dashboard Ejecutivo y la matriz detallada.",
          "Atentamente, Bot RPA de Abastecimiento - Don Belisario."]
    msg = Mensaje(asunto, "\n".join(t), [adjunto] if adjunto else [], "RPA Inventarios - Don Belisario")
    return Res2(total, alertas, pct, deficit, critico, critico_acum, por_local, msg,
                f"{total};{alertas};{pct:.1f}%;{fmt2(deficit)}")


# ----------------------------------------------------------------------------
# BOT 3 - Caducidad FEFO
# ----------------------------------------------------------------------------
def bot3_fefo(lotes: list[dict], hoy: date, adjunto: Optional[Path] = None) -> Res3:
    if not lotes:
        raise ValueError("El archivo lotes.xlsx está vacío o no tiene registros válidos.")
    filas: list[dict] = []
    invalidas: list[str] = []
    for n, l in enumerate(lotes, start=2):
        bruto = l.get("FechaVencimiento")
        if bruto is None or str(bruto).strip() == "":
            continue
        try:
            venc = parse_fecha(bruto)
        except ValueError:
            # Mejora: el bot original abortaba todo; ahora se omite la fila y se informa.
            invalidas.append(f"fila {n} de lotes.xlsx: fecha inválida '{bruto}'")
            continue
        dias = (venc - hoy).days
        nivel = None
        for limite, nom, accion in NIVELES:
            if (limite == -1 and dias < 0) or (limite != -1 and dias <= limite):
                nivel, texto = nom, accion
                break
        if nivel is None:
            continue  # fuera de la ventana crítica de 72 h
        filas.append({
            "Local": _txt(l.get("Local"), "SIN LOCAL") or "SIN LOCAL",
            "Insumo": _txt(l.get("Insumo"), "SIN INSUMO") or "SIN INSUMO",
            "Lote": _txt(l.get("Lote"), "SIN LOTE") or "SIN LOTE",
            "FechaVencimiento": venc.strftime("%d/%m/%Y"),
            "DiasParaVencer": float(dias),
            "CantidadLote": parse_num(l.get("CantidadLote")) or 0.0,
            "Nivel": nivel, "AccionSugerida": texto,
        })
    filas.sort(key=lambda f: f["DiasParaVencer"])
    if not filas:
        return Res3(filas, invalidas, None)
    t = ["ALERTA PREVENTIVA DE CADUCIDAD (REGLA FEFO) - DON BELISARIO",
         f"Fecha y hora de corte: {datetime.now():%d/%m/%Y %H:%M}",
         "-" * 60,
         f"Total de lotes en ventana critica (<= 72h o vencidos): {len(filas)}", ""]
    for f in filas:
        t.append(f"- [{f['Nivel']}] {f['Local']} | {f['Insumo']} (Lote: {f['Lote']} | Cant: {fmt_num(f['CantidadLote'])})"
                 f" -> Vence: {f['FechaVencimiento']} | Accion: {f['AccionSugerida']}")
    t += ["", "Se adjunta el detalle completo formateado en Excel (alertas_caducidad.xlsx)."]
    msg = Mensaje(f"ALERTA de caducidad FEFO - Don Belisario - {hoy:%d/%m/%Y}", "\n".join(t),
                  [adjunto] if adjunto else [], "RPA Control FEFO - Don Belisario")
    return Res3(filas, invalidas, msg)


# ----------------------------------------------------------------------------
# BOT 4 - Orden de compra sugerida (con aprobación humana)
# ----------------------------------------------------------------------------
def bot4_orden(stock: list[dict], margen: float = 1.15, consumo_bot1: Optional[dict] = None,
               hoy: Optional[date] = None, adjunto: Optional[Path] = None) -> Res4:
    if not stock:
        raise ValueError("El archivo stock.xlsx está vacío o no contiene registros.")
    hoy = hoy or date.today()
    filas: list[dict] = []
    invalidas: list[str] = []
    costo_total = 0.0
    for n, s in enumerate(stock, start=2):
        insumo = _txt(s.get("Insumo"))
        if not insumo:
            continue
        local = _txt(s.get("Local"), "SIN LOCAL") or "SIN LOCAL"
        prov = _txt(s.get("TiendaProveedor"), "PROVEEDOR GENERAL") or "PROVEEDOR GENERAL"
        stock_a, consumo, precio = (parse_num(s.get(k)) for k in ("StockActual", "ConsumoRequerido", "PrecioUnitario_PEN"))
        if None in (stock_a, consumo, precio):
            invalidas.append(f"fila {n} de stock.xlsx: valor numérico inválido (Insumo: {insumo})")
            continue
        if consumo_bot1 is not None and (local, insumo) in consumo_bot1:
            consumo = consumo_bot1[(local, insumo)]  # integración: usa el consumo teórico del Bot 1
        if consumo <= 0:
            continue
        objetivo = consumo * margen
        necesidad = objetivo - stock_a
        if necesidad > 0:
            cant = round(necesidad, 2)
            costo = round(cant * precio, 2)
            costo_total += costo
            pct = necesidad / objetivo * 100.0
            filas.append({"Local": local, "Insumo": insumo, "StockActual": stock_a, "ConsumoRequerido": consumo,
                          "CantidadAOrdenar": cant, "PrecioUnitario": precio, "CostoEstimado": costo,
                          "Proveedor": prov, "Prioridad": "ALTA" if pct >= 50.0 else "MEDIA"})
    filas.sort(key=lambda f: f["CostoEstimado"], reverse=True)
    if not filas:
        return Res4(filas, 0.0, invalidas, None)
    t = ["ORDEN DE COMPRA SUGERIDA - DON BELISARIO", f"Fecha y hora de generación: {datetime.now():%d/%m/%Y %H:%M}",
         "-" * 60, f"Insumos a reponer: {len(filas)}", f"Costo estimado total: S/ {fmt2(costo_total)}", ""]
    for f in filas:
        t.append(f"- [{f['Prioridad']}] {f['Local']} / {f['Insumo']}: pedir {fmt2(f['CantidadAOrdenar'])} unid. "
                 f"(S/ {fmt2(f['CostoEstimado'])}) - Proveedor: {f['Proveedor']}")
    t += ["", "GOBERNANZA: Esta orden requiere aprobacion manual antes de enviarse al proveedor. "
              "Se adjunta el detalle formateado en Excel."]
    msg = Mensaje(f"Orden de compra pendiente de aprobacion - Don Belisario - {hoy:%d/%m/%Y}", "\n".join(t),
                  [adjunto] if adjunto else [], "RPA Compras - Don Belisario")
    return Res4(filas, costo_total, invalidas, msg)


# ----------------------------------------------------------------------------
# Escritura de Excel (mismo formato visual que los bots originales, sin Excel instalado)
# ----------------------------------------------------------------------------
BORDO, BORDO2 = "881D2E", "A82338"
_fino = Side(style="thin", color="000000")
_gris = Side(style="thin", color="E1DCDC")
BORDE = Border(left=_fino, right=_fino, top=_fino, bottom=_fino)


def _fill(hexa: str) -> PatternFill:
    return PatternFill("solid", start_color=hexa, end_color=hexa)


def _ajustar(ws, minimo: float, nfilas: int, ncols: int) -> None:
    for c in range(1, ncols + 1):
        ancho = max((len(str(ws.cell(r, c).value if ws.cell(r, c).value is not None else "")) for r in range(1, nfilas + 1)), default=8)
        ws.column_dimensions[get_column_letter(c)].width = max(minimo, ancho * 1.15 + 2)


def _tabla_simple(ws, encabezado: list[str], filas: list[list], azul: str = "4472C4") -> None:
    ws.append(encabezado)
    for f in filas:
        ws.append(f)
    for c in ws[1]:
        c.fill, c.font, c.alignment = _fill(azul), Font(color="FFFFFF", bold=True), Alignment(horizontal="center")


def escribir_consolidado(path: Path, filas: list[dict], corte: datetime) -> None:
    wb = openpyxl.Workbook()
    dash = wb.active
    dash.title = "Dashboard"
    ws = wb.create_sheet("Consolidado")
    cab = ["Local", "Insumo", "ConsumoTeorico", "StockActual", "Diferencia", "Estado"]
    ws.append(cab)
    for f in filas:
        ws.append([f[c] for c in cab])
    n = len(filas) + 1
    for c in ws[1]:
        c.fill, c.font, c.alignment = _fill(BORDO), Font(color="FFFFFF", bold=True), Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24
    for r in range(2, n + 1):
        alerta = str(ws.cell(r, 6).value).startswith("ALERTA")
        for c in range(1, 7):
            cel = ws.cell(r, c)
            cel.alignment = Alignment(horizontal="center")
            cel.border = BORDE
            if c in (3, 4, 5):
                cel.number_format = "#,##0.00"
            if alerta:
                cel.fill, cel.font = _fill("FFC7CE"), Font(color="9C0006", bold=True)
            elif r % 2 == 0:
                cel.fill = _fill("F5F0F0")
    for c in range(1, 7):
        ws.cell(1, c).border = BORDE
    _ajustar(ws, 22, n, 6)
    if n >= 2:
        _dashboard(dash, filas, n, corte)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _celda(ws, rng: str, valor=None, *, fondo=None, color="000000", size=11, bold=False, h="center", fmt=None, merge=False):
    if merge:
        ws.merge_cells(rng)
    a = rng.split(":")[0]
    if valor is not None:
        ws[a] = valor
    for fila in ws[rng] if ":" in rng else [[ws[rng]]]:
        for c in fila:
            if fondo:
                c.fill = _fill(fondo)
            c.font = Font(name="Calibri", color=color, size=size, bold=bold)
            c.alignment = Alignment(horizontal=h, vertical="center", indent=1 if h == "left" else 0)
            if fmt:
                c.number_format = fmt


def _dashboard(d, filas: list[dict], n: int, corte: datetime) -> None:
    d.sheet_view.showGridLines = False
    d.page_setup.orientation = "landscape"          # el dashboard se imprime en una sola hoja
    d.page_setup.fitToWidth = d.page_setup.fitToHeight = 1
    d.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    for fila in d["A1:P44"]:
        for c in fila:
            c.fill = _fill("F6F3F3")
    for col, w in {"A": 3, "B": 22, "C": 16, "D": 16, "E": 14, "F": 3, "P": 3}.items():
        d.column_dimensions[col].width = w
    for col in "GHIJKLMNO":
        d.column_dimensions[col].width = 15
    d.row_dimensions[2].height, d.row_dimensions[3].height = 28, 20
    d.row_dimensions[5].height, d.row_dimensions[6].height = 20, 32
    _celda(d, "B2:O2", "DON BELISARIO — DASHBOARD EJECUTIVO DE CONCILIACIÓN DE INVENTARIO",
           fondo=BORDO, color="FFFFFF", size=15, bold=True, h="left", merge=True)
    _celda(d, "B3:O3", "Automatización integrada (Bots 1-4) | Cruce Ventas POS × Recetas Estandarizadas vs. Stock Actual | "
                       f"Corte: {corte:%d/%m/%Y %H:%M}", fondo=BORDO2, color="F9D8DC", size=10, h="left", merge=True)
    kpis = [("B5:D5", "B6:D6", "INSUMOS EVALUADOS", f"=COUNTA(Consolidado!B2:B{n})", "881D2E", "#,##0"),
            ("G5:I5", "G6:I6", "ALERTAS DE QUIEBRE", f'=COUNTIF(Consolidado!F2:F{n},"ALERTA*")', "E31B3C", "#,##0"),
            ("J5:L5", "J6:L6", "INVENTARIO ÓPTIMO (OK)", f'=COUNTIF(Consolidado!F2:F{n},"OK")', "15803D", "#,##0"),
            ("M5:O5", "M6:O6", "DÉFICIT EN ALERTAS", f'=SUMIF(Consolidado!F2:F{n},"ALERTA*",Consolidado!E2:E{n})', "B45309", "#,##0.00")]
    for top, val, etiqueta, formula, acento, fmt in kpis:
        _celda(d, top, etiqueta, fondo="FFFFFF", color="5A5052", size=9, bold=True, merge=True)
        _celda(d, val, formula, fondo="FFFFFF", color=acento, size=20, bold=True, fmt=fmt, merge=True)
        for c in d[top][0]:
            c.border = Border(top=Side(style="medium", color=acento))
        for c in d[val][0]:
            c.border = Border(bottom=Side(style="thin", color="D7D0D1"))

    locales = list(dict.fromkeys(f["Local"] for f in filas))
    insumos = list(dict.fromkeys(f["Insumo"] for f in filas))

    def encabezado(fila: int, textos: list[str]) -> None:
        for i, t in enumerate(textos):
            _celda(d, f"{get_column_letter(2 + i)}{fila}", t, fondo=BORDO, color="FFFFFF", size=9, bold=True)

    def cuerpo(rng: str, fmts: dict[int, str]) -> None:
        for fila in d[rng]:
            for c in fila:
                c.fill, c.font = _fill("FFFFFF"), Font(name="Calibri", size=9)
                c.border = Border(left=_gris, right=_gris, top=_gris, bottom=_gris)
                if c.column in fmts:
                    c.number_format = fmts[c.column]
                if c.column > 2:
                    c.alignment = Alignment(horizontal="center")

    r0 = 9
    encabezado(r0, ["Local", "Consumo Teórico", "Stock Actual", "Alertas"])
    for i, loc in enumerate(locales):
        r = r0 + 1 + i
        d.cell(r, 2, loc)
        d.cell(r, 3, f"=SUMIF(Consolidado!$A$2:$A${n},B{r},Consolidado!$C$2:$C${n})")
        d.cell(r, 4, f"=SUMIF(Consolidado!$A$2:$A${n},B{r},Consolidado!$D$2:$D${n})")
        d.cell(r, 5, f'=COUNTIFS(Consolidado!$A$2:$A${n},B{r},Consolidado!$F$2:$F${n},"ALERTA*")')
    r0f = r0 + len(locales)
    cuerpo(f"B{r0 + 1}:E{r0f}", {3: "#,##0.0", 4: "#,##0.0", 5: "#,##0"})

    e0 = r0f + 2
    encabezado(e0, ["Estado de Stock", "Registros"])
    d.cell(e0 + 1, 2, "Stock Óptimo (OK)")
    d.cell(e0 + 1, 3, f'=COUNTIF(Consolidado!$F$2:$F${n},"OK")')
    d.cell(e0 + 2, 2, "Alerta de Quiebre")
    d.cell(e0 + 2, 3, f'=COUNTIF(Consolidado!$F$2:$F${n},"ALERTA*")')
    cuerpo(f"B{e0 + 1}:C{e0 + 2}", {})

    i0 = e0 + 4
    encabezado(i0, ["Insumo", "Consumo Teórico", "Stock Actual", "Balance Neto"])
    for i, ins in enumerate(insumos):
        r = i0 + 1 + i
        d.cell(r, 2, ins)
        d.cell(r, 3, f"=SUMIF(Consolidado!$B$2:$B${n},B{r},Consolidado!$C$2:$C${n})")
        d.cell(r, 4, f"=SUMIF(Consolidado!$B$2:$B${n},B{r},Consolidado!$D$2:$D${n})")
        d.cell(r, 5, f"=D{r}-C{r}")
    i0f = i0 + len(insumos)
    cuerpo(f"B{i0 + 1}:E{i0f}", {3: "#,##0.0", 4: "#,##0.0", 5: "+#,##0.0;-#,##0.0;0.0"})

    def pulir(ch, titulo: str, con_ejes: bool = True) -> None:
        ch.title = titulo
        ch.roundedCorners = False
        ch.title.overlay = False
        if ch.legend is not None:
            ch.legend.overlay = False
        if con_ejes:
            ch.x_axis.delete = False
            ch.y_axis.delete = False

    barras = BarChart()
    barras.type = "col"
    barras.add_data(Reference(d, min_col=3, max_col=4, min_row=r0, max_row=r0f), titles_from_data=True)
    barras.set_categories(Reference(d, min_col=2, min_row=r0 + 1, max_row=r0f))
    barras.series[0].graphicalProperties.solidFill = "881D2E"
    barras.series[1].graphicalProperties.solidFill = "15803D"
    pulir(barras, "Consumo Teórico vs. Stock Actual por Local")
    barras.width, barras.height = 14.3, 8.1
    d.add_chart(barras, "G9")

    pastel = PieChart()
    pastel.add_data(Reference(d, min_col=3, min_row=e0, max_row=e0 + 2), titles_from_data=True)
    pastel.set_categories(Reference(d, min_col=2, min_row=e0 + 1, max_row=e0 + 2))
    for idx, color in enumerate(["15803D", "E31B3C"]):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = color
        pastel.series[0].dPt.append(pt)
    pastel.dataLabels = DataLabelList()
    pastel.dataLabels.showVal = True
    pastel.dataLabels.showPercent = pastel.dataLabels.showCatName = False
    pastel.dataLabels.showSerName = pastel.dataLabels.showLegendKey = False
    pulir(pastel, "Salud de Stock (OK vs. Alertas)", con_ejes=False)
    pastel.width, pastel.height = 11.6, 8.1
    d.add_chart(pastel, "L9")

    linea = LineChart()
    linea.add_data(Reference(d, min_col=3, max_col=4, min_row=i0, max_row=i0f), titles_from_data=True)
    linea.set_categories(Reference(d, min_col=2, min_row=i0 + 1, max_row=i0f))
    for s, color in zip(linea.series, ["E31B3C", "15803D"]):
        s.graphicalProperties.line.solidFill = color
        s.smooth = False
        s.marker.symbol = "circle"
        s.marker.graphicalProperties.solidFill = color
        s.marker.graphicalProperties.line.solidFill = color
    pulir(linea, "Curva Comparativa por Insumo: Consumo Teórico vs. Stock Actual")
    linea.width, linea.height = 25.5, 8.3
    d.add_chart(linea, "G25")


SEMAFORO = {"VENCIDO": ("FFC7CE", "9C0006"), "24h": ("F8CBAD", "833C0B"),
            "48h": ("FFEB9C", "7F6000"), "72h": ("C6EFCE", "006100")}


def escribir_alertas(path: Path, filas: list[dict]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Alertas"
    cab = ["Local", "Insumo", "Lote", "FechaVencimiento", "DiasParaVencer", "CantidadLote", "Nivel", "AccionSugerida"]
    _tabla_simple(ws, cab, [[f[c] for c in cab] for f in filas])
    for r in range(2, len(filas) + 2):
        fondo, texto = SEMAFORO[ws.cell(r, 7).value]
        urgente = ws.cell(r, 7).value in ("VENCIDO", "24h")
        for c in range(1, 9):
            cel = ws.cell(r, c)
            cel.alignment, cel.border = Alignment(horizontal="center"), BORDE
            cel.fill, cel.font = _fill(fondo), Font(color=texto, bold=urgente)
    for c in ws[1]:
        c.border = BORDE
    _ajustar(ws, 18, len(filas) + 1, 8)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def escribir_orden(path: Path, filas: list[dict]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "OrdenCompra"
    cab = ["Local", "Insumo", "StockActual", "ConsumoRequerido", "CantidadAOrdenar", "PrecioUnitario",
           "CostoEstimado", "Proveedor", "Prioridad"]
    _tabla_simple(ws, cab, [[f[c] for c in cab] for f in filas])
    for r in range(2, len(filas) + 2):
        alta = ws.cell(r, 9).value == "ALTA"
        for c in range(1, 10):
            cel = ws.cell(r, c)
            cel.alignment, cel.border = Alignment(horizontal="center"), BORDE
            if alta:
                cel.fill, cel.font = _fill("FCE4D6"), Font(bold=True)
            elif r % 2 == 0:
                cel.fill = _fill("DDEBF7")
    for c in ws[1]:
        c.border = BORDE
    _ajustar(ws, 17, len(filas) + 1, 9)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


# ----------------------------------------------------------------------------
# Validación del entorno y plantillas (para tiendas)
# ----------------------------------------------------------------------------
def validar_entorno(base: Path | str) -> list[dict]:
    """Estado de los 4 archivos de entrada: existe, filas, columnas faltantes."""
    base = Path(base)
    out = []
    for nombre, req in COLUMNAS.items():
        item = {"archivo": nombre, "existe": False, "filas": 0, "faltan": [], "error": ""}
        ruta = base / nombre
        if ruta.exists():
            item["existe"] = True
            try:
                headers, filas = leer_tabla(ruta)
                item["filas"] = len(filas)
                item["faltan"] = [c for c in req if c not in headers]
                if nombre == "stock.xlsx":
                    item["compra_ok"] = all(c in headers for c in COLUMNAS_STOCK_COMPRA)
            except Exception as e:  # noqa: BLE001
                item["error"] = str(e)
        out.append(item)
    return out


def crear_plantillas(destino: Path | str) -> list[Path]:
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    creados = []
    for nombre, (cab, ejemplo) in ENCABEZADOS_PLANTILLA.items():
        ruta = destino / nombre
        if ruta.exists():
            continue  # nunca pisa archivos existentes
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = nombre.replace(".xlsx", "").capitalize()
        _tabla_simple(ws, cab, ejemplo)
        _ajustar(ws, 16, 2, len(cab))
        wb.save(ruta)
        creados.append(ruta)
    return creados


# ----------------------------------------------------------------------------
# Flujo integrado 1 -> 2 -> 3 -> 4  (cada bot sigue siendo independiente: si uno falla, los demás continúan)
# ----------------------------------------------------------------------------
def _consumo_desde_consolidado(path: Path) -> Optional[dict]:
    if not path.exists():
        return None
    _, filas = leer_tabla(path, "Consolidado")
    return {(_txt(f.get("Local")), _txt(f.get("Insumo"))): parse_num(f.get("ConsumoTeorico")) or 0.0 for f in filas}


def ejecutar(cfg: Config, pasos=(1, 2, 3, 4), hoy: Optional[date] = None, enviar: bool = False,
             log: LogFn = print) -> Corrida:
    """Ejecuta los bots pedidos en orden. enviar=False = modo sombra (genera todo, no manda correos)."""
    c = Corrida(inicio=datetime.now(), hoy=hoy or date.today(), enviar=enviar)
    pendientes: list[tuple[int, Mensaje]] = []
    f_cons, f_alert, f_orden = (cfg.ruta(n) for n in ("consumo_consolidado.xlsx", "alertas_caducidad.xlsx", "orden_compra.xlsx"))

    def fallo(n: int, e: Exception) -> None:
        c.estado[n], c.errores[n] = "ERROR", str(e)
        log(f"[Bot {n}] ERROR: {e}")
        if n == 1:
            log_bot(cfg, 1, f"{_ts()};ERROR_CRITICO;0;0;0;0;{limpiar(e)}")
        elif n == 2:
            log_bot(cfg, 2, f"{_ts()};ERROR_CRITICO;0;0;0;0%;0;{limpiar(e)}")
        else:
            log_bot(cfg, n, f"{_ts()};ERROR;0;{limpiar(e)}")

    def despachar(n: int, m: Mensaje) -> int:
        """Envía (o simula) el correo del bot n. Devuelve los intentos usados (0 = no se envió)."""
        if cfg.modo_correo == "unico":
            pendientes.append((n, m))
            return 0
        if not enviar:
            c.estado[n] = "SIMULADO"
            return 0
        intentos = enviar_correo(cfg, m, 3, 5.0 if n == 2 else 2.0)
        log(f"[Bot {n}] Correo enviado a {cfg.mail_to} (intento {intentos}).")
        c.estado[n] = "OK"
        c.envio += f"{n}:{intentos} "
        return intentos

    # ---- Bot 1
    if 1 in pasos:
        try:
            log("[Bot 1] Leyendo ventas.xlsx, receta.xlsx y stock.xlsx ...")
            for nombre in ("ventas.xlsx", "receta.xlsx", "stock.xlsx"):
                if not cfg.ruta(nombre).exists():
                    raise FileNotFoundError(f"Archivo crítico no encontrado en la ruta esperada: {cfg.ruta(nombre)}")
            cfg.logs.mkdir(parents=True, exist_ok=True)
            hv, ventas = leer_tabla(cfg.ruta("ventas.xlsx"))
            hr, receta = leer_tabla(cfg.ruta("receta.xlsx"))
            hs, stock = leer_tabla(cfg.ruta("stock.xlsx"))
            exigir(hv, COLUMNAS["ventas.xlsx"], "ventas.xlsx")
            exigir(hr, COLUMNAS["receta.xlsx"], "receta.xlsx")
            exigir(hs, COLUMNAS["stock.xlsx"], "stock.xlsx")
            r1 = bot1_conciliar(ventas, receta, stock)
            if len(r1.fechas) > 1:
                log(f"[Bot 1] Aviso: ventas.xlsx tiene {len(r1.fechas)} fechas distintas ({', '.join(r1.fechas)}); se suman todas.")
            if r1.sin_receta:
                log(f"[Bot 1] Aviso: productos sin receta (excepción): {', '.join(r1.sin_receta)}")
            escribir_consolidado(f_cons, r1.filas, datetime.now())
            log_bot(cfg, 1, f"{_ts()};EXITO;{r1.ventas_proc};{r1.omitidas};{len(r1.filas)};{r1.alertas};"
                            f"{','.join(r1.sin_receta) if r1.sin_receta else 'Ninguno'}")
            c.res1, c.estado[1] = r1, "OK"
            log(f"[Bot 1] Conciliación completada: {len(r1.filas)} insumos evaluados | {r1.alertas} alerta(s) de quiebre.")
        except Exception as e:  # noqa: BLE001
            fallo(1, e)

    # ---- Bot 2
    if 2 in pasos:
        try:
            if not f_cons.exists():
                raise FileNotFoundError("No se encontró 'consumo_consolidado.xlsx'. Ejecute primero la Solución 1 o coloque el archivo base.")
            if c.res1 is not None:
                filas = c.res1.filas
            else:
                h, filas = leer_tabla(f_cons, "Consolidado")
                exigir(h, ["Local", "Insumo", "Diferencia", "Estado"], "la hoja 'Consolidado'")
            r2 = bot2_kpis(filas, datetime.now(), f_cons)
            c.res2 = r2
            log(f"[Bot 2] KPIs: {r2.alertas}/{r2.total} insumos en alerta ({r2.pct:.1f}%), déficit {fmt2(r2.deficit)}.")
            c.estado[2] = "OK"
            n_int = despachar(2, r2.mensaje)
            if cfg.modo_correo != "unico":
                if enviar:
                    log_bot(cfg, 2, f"{_ts()};ENVIADO;{n_int};{r2.resumen_log};Reporte ejecutivo enviado con adjunto y Dashboard")
                else:
                    log_bot(cfg, 2, f"{_ts()};SIMULADO;0;{r2.resumen_log};Modo sombra: no se envió correo")
        except Exception as e:  # noqa: BLE001
            fallo(2, e)

    # ---- Bot 3
    if 3 in pasos:
        try:
            if not cfg.ruta("lotes.xlsx").exists():
                raise FileNotFoundError(f"No se encontró el archivo de lotes en: {cfg.ruta('lotes.xlsx')}")
            if f_alert.exists():
                try:
                    f_alert.unlink()
                except PermissionError:
                    raise PermissionError("El archivo alertas_caducidad.xlsx está abierto en Excel. Ciérrelo antes de ejecutar el robot.")
            h, lotes = leer_tabla(cfg.ruta("lotes.xlsx"))
            exigir(h, COLUMNAS["lotes.xlsx"], "lotes.xlsx")
            r3 = bot3_fefo(lotes, c.hoy, f_alert)
            for inv in r3.invalidas:
                log(f"[Bot 3] Aviso: se omitió {inv}")
            if r3.filas:
                escribir_alertas(f_alert, r3.filas)
            c.res3, c.estado[3] = r3, "OK"
            if r3.mensaje is None:
                log("[Bot 3] Sin lotes en ventana crítica (≤ 72 h): no se envía correo.")
                log_bot(cfg, 3, f"{_ts()};SIN_ALERTAS;0;Ningún lote dentro de la ventana crítica")
            else:
                log(f"[Bot 3] {len(r3.filas)} lote(s) en ventana crítica (corte {c.hoy:%d/%m/%Y}).")
                despachar(3, r3.mensaje)
                if cfg.modo_correo != "unico":
                    log_bot(cfg, 3, f"{_ts()};{'EXITO' if enviar else 'SIMULADO'};{len(r3.filas)};"
                                    f"{'Alerta enviada por correo' if enviar else 'Modo sombra: no se envió correo'}")
        except Exception as e:  # noqa: BLE001
            fallo(3, e)

    # ---- Bot 4
    if 4 in pasos:
        try:
            if not cfg.ruta("stock.xlsx").exists():
                raise FileNotFoundError(f"No se encontró el archivo de inventario en: {cfg.ruta('stock.xlsx')}")
            if f_orden.exists():
                try:
                    f_orden.unlink()
                except PermissionError:
                    raise PermissionError("El archivo orden_compra.xlsx está abierto en Excel. Ciérrelo antes de ejecutar el robot.")
            h, stock = leer_tabla(cfg.ruta("stock.xlsx"))
            exigir(h, COLUMNAS["stock.xlsx"] + COLUMNAS_STOCK_COMPRA, "stock.xlsx")
            consumo = None
            if cfg.fuente_consumo == "bot1":
                if c.res1 is not None:
                    consumo = {(f["Local"], f["Insumo"]): f["ConsumoTeorico"] for f in c.res1.filas}
                else:
                    consumo = _consumo_desde_consolidado(f_cons)
                if consumo is None:
                    log("[Bot 4] Aviso: no hay consumo del Bot 1; se usa la columna ConsumoRequerido.")
                else:
                    log("[Bot 4] Integración: usando el consumo teórico del Bot 1 como consumo requerido.")
            r4 = bot4_orden(stock, cfg.margen, consumo, c.hoy, f_orden)
            for inv in r4.invalidas:
                log(f"[Bot 4] Aviso: se omitió {inv}")
            c.res4, c.estado[4] = r4, "OK"
            if r4.mensaje is None:
                log("[Bot 4] Stock suficiente en todos los locales (incluyendo colchón de seguridad). No se generó orden.")
                log_bot(cfg, 4, f"{_ts()};SIN_DEFICIT;0;Stock suficiente en todos los locales")
            else:
                escribir_orden(f_orden, r4.filas)
                log(f"[Bot 4] Orden sugerida: {len(r4.filas)} ítem(s), S/ {fmt2(r4.costo_total)}. Requiere aprobación del gerente.")
                despachar(4, r4.mensaje)
                if cfg.modo_correo != "unico":
                    log_bot(cfg, 4, f"{_ts()};EXITO;{len(r4.filas)};Orden de compra generada y "
                                    f"{'enviada para aprobacion' if enviar else 'lista para aprobacion (modo sombra, sin correo)'}")
        except Exception as e:  # noqa: BLE001
            fallo(4, e)

    # ---- Correo único consolidado (mejora opcional: reemplaza los 3 correos por 1)
    if cfg.modo_correo == "unico" and pendientes:
        try:
            adj, partes = [], []
            for n, m in pendientes:
                partes.append(f"##### {m.asunto}\n{m.cuerpo}")
                adj += [p for p in m.adjuntos if p not in adj]
            asunto = (f"Reporte diario integrado - Don Belisario - {c.hoy:%d/%m/%Y} "
                      f"({c.res2.alertas if c.res2 else 0} alertas, "
                      f"{len(c.res3.filas) if c.res3 else 0} lotes críticos, "
                      f"{len(c.res4.filas) if c.res4 else 0} ítems por aprobar)")
            m = Mensaje(asunto, "\n\n".join(partes), adj, "RPA Integrado - Don Belisario")
            if enviar:
                intentos = enviar_correo(cfg, m, 3, 3.0)
                log(f"[Integrado] Correo único enviado a {cfg.mail_to} (intento {intentos}).")
                c.envio = f"unico:{intentos}"
            estado = "ENVIADO" if enviar else "SIMULADO"
            for n, _ in pendientes:
                c.estado[n] = "OK" if enviar else "SIMULADO"
                if n == 2 and c.res2:
                    log_bot(cfg, 2, f"{_ts()};{estado};{1 if enviar else 0};{c.res2.resumen_log};Reporte integrado en correo único")
                elif n == 3:
                    log_bot(cfg, 3, f"{_ts()};{'EXITO' if enviar else 'SIMULADO'};{len(c.res3.filas)};Incluida en correo único")
                elif n == 4:
                    log_bot(cfg, 4, f"{_ts()};{'EXITO' if enviar else 'SIMULADO'};{len(c.res4.filas)};Incluida en correo único para aprobacion")
        except Exception as e:  # noqa: BLE001
            for n, _ in pendientes:
                fallo(n, e)

    resumen = (f"{c.inicio:%Y-%m-%d %H:%M:%S};{'REAL' if enviar else 'SOMBRA'};"
               + ";".join(f"Bot{n}={c.estado.get(n, '-')}" for n in (1, 2, 3, 4)))
    log_csv(cfg, "auditoria_integrada.csv", "Timestamp;Modo;Bot1;Bot2;Bot3;Bot4", resumen)
    return c


# ----------------------------------------------------------------------------
# Aprobación humana de la orden de compra (human-in-the-loop del Bot 4)
# ----------------------------------------------------------------------------
def registrar_decision(cfg: Config, filas: list[dict], decisiones: dict[int, str], aprobador: str,
                       motivo: str = "") -> Optional[Path]:
    """decisiones: {índice_de_fila: 'APROBADA'|'RECHAZADA'}. Registra cada decisión y exporta lo aprobado."""
    cab = "Timestamp;Aprobador;Local;Insumo;Cantidad;CostoEstimado;Proveedor;Prioridad;Decision;Motivo"
    aprobadas = []
    for i, dec in decisiones.items():
        f = filas[i]
        log_csv(cfg, "decisiones_compra.csv", cab,
                f"{_ts()};{limpiar(aprobador)};{f['Local']};{f['Insumo']};{fmt2(f['CantidadAOrdenar'])};"
                f"{fmt2(f['CostoEstimado'])};{f['Proveedor']};{f['Prioridad']};{dec};{limpiar(motivo)}")
        if dec == "APROBADA":
            aprobadas.append(f)
    if not aprobadas:
        return None
    aprobadas.sort(key=lambda f: (f["Proveedor"], -f["CostoEstimado"]))
    ruta = cfg.ruta(f"orden_compra_aprobada_{datetime.now():%Y%m%d_%H%M}.xlsx")
    escribir_orden(ruta, aprobadas)
    return ruta


if __name__ == "__main__":  # uso por consola:  py engine.py <carpeta_de_datos> [--enviar]
    import sys

    carpeta = Path(sys.argv[1]) if len(sys.argv) > 1 else Path.cwd()
    ejecutar(cargar_config(carpeta), enviar="--enviar" in sys.argv)
