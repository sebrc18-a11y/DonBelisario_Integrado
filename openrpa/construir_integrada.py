"""
construir_integrada.py - Fusiona los 4 workflows OpenRPA originales en UN solo workflow encadenado.

  Solución 1 (Conciliación) -> 2 (Reporte KPI) -> 3 (Caducidad FEFO) -> 4 (Orden de compra)

Qué conserva: el código C# de los 4 bots tal cual (mismas reglas, mismos archivos, mismos logs).
Cada secuencia mantiene su propio TryCatch: si un bot falla, registra el error y el flujo continúa.

Qué corrige (sin cambiar la lógica de negocio):
  1. Bot 1 escribía su log de éxito en  D:\\DonBelisario\\Logs  (sin espacio) y el de error en
     D:\\Don Belisario\\Logs. Ahora todo usa  D:\\Don Belisario.
  2. Bots 2, 3 y 4 tenían escritos a mano el correo y la clave de aplicación de Google.
     Ahora los leen de  D:\\Don Belisario\\config.ini  (SMTP_USER, SMTP_APP_PASSWORD, MAIL_TO),
     el mismo archivo que usa la aplicación de escritorio.

Uso (PowerShell, desde la carpeta del proyecto):
    pip install lxml
    py openrpa\\construir_integrada.py "<carpeta 'Don Belisario Automatizacion' descomprimida>" openrpa
"""
from __future__ import annotations

import copy
import json
import re
import sys
import uuid
import zipfile
from datetime import datetime
from pathlib import Path

from lxml import etree

PROYECTO = "Don Belisario Integrado"
WORKFLOW = "Flujo Integrado"
RUTA_BASE = r"D:\Don Belisario"

SNIPPET_CREDENCIALES = r"""// Credenciales desde config.ini (ya NO van escritas dentro del workflow)
string rutaCfgSmtp = @"D:\Don Belisario\config.ini";
if (!System.IO.File.Exists(rutaCfgSmtp))
{
    throw new System.IO.FileNotFoundException("Falta el archivo de configuración de correo: " + rutaCfgSmtp + " (copie config.ini.example como config.ini y complete SMTP_USER, SMTP_APP_PASSWORD y MAIL_TO).");
}
var cfgSmtp = new System.Collections.Generic.Dictionary<string, string>(System.StringComparer.OrdinalIgnoreCase);
foreach (string lineaCfg in System.IO.File.ReadAllLines(rutaCfgSmtp))
{
    string lineaTxt = lineaCfg.Trim();
    int posIgual = lineaTxt.IndexOf('=');
    if (lineaTxt.Length == 0 || lineaTxt.StartsWith("#") || posIgual < 1) continue;
    cfgSmtp[lineaTxt.Substring(0, posIgual).Trim()] = lineaTxt.Substring(posIgual + 1).Trim();
}
string correoEmisor = cfgSmtp["SMTP_USER"];
string claveApp = cfgSmtp["SMTP_APP_PASSWORD"].Replace(" ", "");
string correoDestino = cfgSmtp["MAIL_TO"];"""


def cargar_originales(carpeta: Path) -> tuple[dict[int, dict], dict]:
    wfs: dict[int, dict] = {}
    proyecto = {}
    for j in carpeta.glob("*.json"):
        d = json.loads(j.read_text(encoding="utf-8-sig"))
        m = re.fullmatch(r"Solucion (\d)", d.get("name", ""))
        if d.get("_type") == "workflow" and m:
            wfs[int(m.group(1))] = d
    rp = next(carpeta.glob("*.rpaproj"))
    proyecto = json.loads(rp.read_text(encoding="utf-8-sig"))
    faltan = [n for n in (1, 2, 3, 4) if n not in wfs]
    if faltan:
        raise SystemExit(f"No se encontraron los workflows 'Solucion {faltan}' en {carpeta}")
    return wfs, proyecto


def limpiar_viewstate(raiz: etree._Element) -> None:
    """Quita estado visual del diseñador (ids repetidos entre workflows); OpenRPA lo regenera."""
    objetivos = [e for e in raiz.iter() if isinstance(e.tag, str)
                 and (etree.QName(e).localname.startswith("WorkflowViewState") or etree.QName(e).localname.startswith("DebugSymbol"))]
    for e in objetivos:
        p = e.getparent()
        if p is not None:
            p.remove(e)
    for e in raiz.iter():
        if isinstance(e.tag, str):
            for a in list(e.attrib):
                if a.endswith("WorkflowViewState.IdRef"):
                    del e.attrib[a]


def reparar(raiz: etree._Element) -> dict[str, int]:
    cont = {"rutas": 0, "credenciales": 0}
    for e in raiz.iter():
        if not isinstance(e.tag, str):
            continue
        for k, v in list(e.attrib.items()):
            if "D:\\DonBelisario" in v:
                e.set(k, v.replace("D:\\DonBelisario", RUTA_BASE))
                cont["rutas"] += 1
        code = e.get("Code")
        if code and re.search(r"string\s+claveApp\s*=", code):
            nuevas, hecho = [], False
            for ln in code.splitlines(keepends=True):
                if re.match(r"\s*string\s+correoEmisor\s*=", ln):
                    nuevas.append(SNIPPET_CREDENCIALES + ("\r\n" if ln.endswith("\r\n") else "\n"))
                    hecho = True
                elif re.match(r"\s*string\s+(claveApp|correoDestino)\s*=", ln):
                    continue
                else:
                    nuevas.append(ln)
            if not hecho:
                raise SystemExit("No se pudo reemplazar el bloque de credenciales (formato inesperado).")
            e.set("Code", "".join(nuevas))
            cont["credenciales"] += 1
    return cont


def construir(carpeta_originales: Path, salida: Path) -> Path:
    wfs, proy = cargar_originales(carpeta_originales)
    raices = {n: etree.fromstring(wfs[n]["Xaml"].encode("utf-8")) for n in wfs}

    nsmap: dict = {}
    for r in raices.values():
        nsmap.update({k: v for k, v in r.nsmap.items()})
    base = raices[1]
    raiz = etree.Element(base.tag, nsmap=nsmap)
    for k, v in base.attrib.items():
        raiz.set(k, v)
    raiz.set("{http://schemas.microsoft.com/winfx/2006/xaml}Class", "Flujo_Integrado")

    # espacios de nombres y referencias: unión de los 4 workflows
    for i in (0, 1):
        col = copy.deepcopy(base[i])
        existentes = {(x.text or "").strip() for x in col.iter() if x.text and x.text.strip()}
        for r in list(raices.values())[1:]:
            for x in r[i].iter():
                if x.text and x.text.strip() and x.text.strip() not in existentes and etree.QName(x).localname in ("String", "AssemblyReference"):
                    col[0].append(copy.deepcopy(x))
                    existentes.add(x.text.strip())
        raiz.append(col)

    seq_tag = next(c for c in base if etree.QName(c).localname == "Sequence").tag
    maestra = etree.SubElement(raiz, seq_tag)
    maestra.set("DisplayName", "Flujo_Integrado_Bots_1_a_4")
    nombres = {1: None, 2: None, 3: "Secuencia_Bot3_Caducidad_FEFO", 4: "Secuencia_Bot4_Orden_Compra"}
    for n in (1, 2, 3, 4):
        seq = copy.deepcopy(next(c for c in raices[n] if etree.QName(c).localname == "Sequence"))
        if nombres[n]:
            seq.set("DisplayName", nombres[n])
        maestra.append(seq)

    # aviso final (reutiliza una notificación existente para respetar su namespace)
    notif = copy.deepcopy(next(e for e in raices[1].iter() if isinstance(e.tag, str) and etree.QName(e).localname == "ShowNotification"))
    for a in list(notif.attrib):
        del notif.attrib[a]
    notif.set("Message", "Flujo integrado (Bots 1 a 4) finalizado. Revise los archivos de salida y la carpeta Logs en " + RUTA_BASE)
    notif.set("NotificationType", "Information")
    for h in list(notif):
        notif.remove(h)
    maestra.append(notif)

    limpiar_viewstate(raiz)
    cont = reparar(raiz)
    xaml = etree.tostring(raiz, encoding="unicode")

    # --- verificaciones
    chequeo = etree.fromstring(xaml.encode("utf-8"))
    n_code = sum(1 for e in chequeo.iter() if isinstance(e.tag, str) and e.get("Code"))
    esperado = sum(1 for r in raices.values() for e in r.iter() if isinstance(e.tag, str) and e.get("Code"))
    assert n_code == esperado, f"InvokeCode: {n_code} != {esperado}"
    assert cont["credenciales"] == 3, f"credenciales reemplazadas: {cont['credenciales']} (esperado 3)"
    assert not re.search(r'claveApp\s*=\s*"', xaml), "quedó una clave escrita en el workflow"
    assert "DonBelisario" not in xaml, "quedó una ruta sin espacio"
    assert "WorkflowViewState.IdRef" not in xaml

    # --- paquete (mismo formato que el .zip original del proyecto)
    pid, wid = str(uuid.uuid4()), str(uuid.uuid4())
    ahora = datetime.now().astimezone().isoformat()
    wf = dict(wfs[1])
    wf.update(name=WORKFLOW, Filename="FlujoIntegrado.xaml", projectandname=f"{PROYECTO}/{WORKFLOW}",
              FilePath=wf["FilePath"].rsplit("\\", 2)[0] + f"\\{PROYECTO}\\FlujoIntegrado.xaml",
              projectid=pid, _id=wid, _modified=ahora, _version=1, Xaml=xaml)
    proy = dict(proy)
    proy.update(Filename=f"{PROYECTO.replace(' ', '_')}.rpaproj", _id=pid, name=PROYECTO)

    salida.mkdir(parents=True, exist_ok=True)
    destino = salida / f"{PROYECTO}.zip"
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr(f"{PROYECTO}/{wid}.json", json.dumps(wf, ensure_ascii=False))
        z.writestr(f"{PROYECTO}/{proy['Filename']}", json.dumps(proy, ensure_ascii=False))
    print(f"OK -> {destino}")
    print(f"   {n_code} bloques InvokeCode | {cont['rutas']} ruta(s) corregida(s) | {cont['credenciales']} bloque(s) de credenciales movidos a config.ini")
    return destino


if __name__ == "__main__":
    if len(sys.argv) < 2:
        raise SystemExit(__doc__)
    construir(Path(sys.argv[1]), Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).parent)
