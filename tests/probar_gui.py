"""
Prueba de humo de la interfaz (sin intervención): abre la app, ejecuta 1->2->3->4 con los datos demo,
aprueba ítems de la orden y guarda capturas. En Linux se usa con una pantalla virtual:
    xvfb-run -a -s "-screen 0 1280x800x24" python3 tests/probar_gui.py <carpeta_salida>
"""
import shutil, subprocess, sys, tempfile, time
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import app as A  # noqa: E402
import engine  # noqa: E402
from tkinter import messagebox, simpledialog  # noqa: E402

salida = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(tempfile.mkdtemp())
salida.mkdir(parents=True, exist_ok=True)
tmp = Path(tempfile.mkdtemp())
for f in ("ventas", "receta", "stock", "lotes"):
    shutil.copy(RAIZ / "datos_demo" / f"{f}.xlsx", tmp)

A.AJUSTES = tmp / "ajustes.json"                     # no tocar los ajustes reales
messagebox.askyesno = lambda *a, **k: True           # confirmaciones automáticas
messagebox.showinfo = lambda *a, **k: print("INFO:", a[1][:90].replace("\n", " "))
messagebox.showerror = lambda *a, **k: print("ERROR:", a)
simpledialog.askstring = lambda *a, **k: "Gerente Prueba"

app = A.App(str(tmp))
app.geometry("1240x780+0+0")
app.v_fecha.set("20/11/2026")

def bombear(seg=0.3):
    t = time.time()
    while time.time() - t < seg:
        app.update(); time.sleep(0.02)

def foto(nombre):
    bombear(0.4)
    subprocess.run(["import", "-window", "root", str(salida / nombre)], check=False)

bombear(0.8)
foto("00_inicio.png")
app._ejecutar((1, 2, 3, 4))
t0 = time.time()
while app.ocupado and time.time() - t0 < 60:
    bombear(0.2)
bombear(0.6)
assert not app.ocupado, "la ejecución no terminó"
assert app.estado == {1: "OK", 2: "SIMULADO", 3: "SIMULADO", 4: "SIMULADO"}, app.estado
print("estados:", app.estado)
print("KPIs:", {k: v.cget("text") for k, v in app.kpi.items()})
print("filas quiebres:", len(app.tv_q.get_children()), "| fefo:", len(app.tv_f.get_children()), "| orden:", len(app.tv_o.get_children()))
foto("01_resumen.png")
app.nb.select(app.t_quiebres); foto("02_quiebres.png")
app.nb.select(app.t_fefo); foto("03_fefo.png")
app.nb.select(app.t_orden)
ids = list(app.tv_o.get_children())
app.tv_o.selection_set(ids[:3])
app._decidir("APROBADA", False)
app.tv_o.selection_set(ids[3:5])
app._decidir("RECHAZADA", False)
foto("04_orden.png")
print("decisiones:", app.decisiones)
print("archivos:", sorted(p.name for p in tmp.rglob("*") if p.is_file()))
# filtro por local y rol asistente
app.v_local.set("Miraflores"); bombear(0.5)
print("Miraflores -> quiebres:", len(app.tv_q.get_children()), "fefo:", len(app.tv_f.get_children()), "orden:", len(app.tv_o.get_children()))
app.v_rol.set(A.ROLES[1]); bombear(0.5); foto("05_asistente.png")
print("Asistente: tabs visibles =", [app.nb.tab(t, "text") for t in app.nb.tabs() if app.nb.tab(t, "state") != "hidden"])
app.destroy()
print("GUI OK")
