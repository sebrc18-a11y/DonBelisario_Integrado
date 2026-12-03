"""
app.py - Don Belisario · Control de Inventario (interfaz gráfica independiente)

Las tiendas NO necesitan OpenRPA, Excel ni Python (se distribuye como .exe, ver build.ps1).
Cada tienda deja sus 4 Excels en una carpeta y la app ejecuta el flujo integrado 1 -> 2 -> 3 -> 4
con las mismas reglas de los bots originales (motor: engine.py).

  Asistente de tienda (T2): ve quiebres de stock y lotes por vencer de su local.
  Gerente de tienda  (T1): además ve KPIs, aprueba/rechaza la orden de compra y configura el correo.
"""
from __future__ import annotations

import json
import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from datetime import date, datetime
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from tkinter.scrolledtext import ScrolledText

import engine

BORDO, BORDO_OSC, FONDO, BLANCO = "#881D2E", "#6B1624", "#F6F3F3", "#FFFFFF"
VERDE, ROJO, AMBAR, GRIS = "#15803D", "#E31B3C", "#B45309", "#6B6264"
SEMAFORO = {"VENCIDO": ("#FFC7CE", "#9C0006"), "24h": ("#F8CBAD", "#833C0B"),
            "48h": ("#FFEB9C", "#7F6000"), "72h": ("#C6EFCE", "#006100")}
ROLES = ["Gerente de tienda (T1)", "Asistente de tienda (T2)"]
AJUSTES = Path.home() / ".donbelisario" / "app.json"
BOTS = {1: "Conciliación", 2: "Reporte KPI", 3: "Caducidad FEFO", 4: "Orden de compra"}


def cargar_ajustes() -> dict:
    try:
        return json.loads(AJUSTES.read_text(encoding="utf-8"))
    except Exception:  # noqa: BLE001
        return {}


def guardar_ajustes(d: dict) -> None:
    try:
        AJUSTES.parent.mkdir(parents=True, exist_ok=True)
        AJUSTES.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:  # noqa: BLE001
        pass


def abrir(ruta: Path) -> None:
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(ruta))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(ruta)])
        else:
            subprocess.Popen(["xdg-open", str(ruta)])
    except Exception as e:  # noqa: BLE001
        messagebox.showerror("No se pudo abrir", str(e))


class App(tk.Tk):
    def __init__(self, base: str | None = None):
        super().__init__()
        try:  # nitidez en pantallas con escala alta (Windows)
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # type: ignore[attr-defined]
        except Exception:  # noqa: BLE001
            pass
        self.title("Don Belisario · Control de Inventario")
        self.geometry("1240x780")
        self.minsize(1080, 680)
        self.configure(bg=FONDO)
        self.ajustes = cargar_ajustes()
        self.cola: queue.Queue = queue.Queue()
        self.ocupado = False
        self.res: dict[int, object] = {}          # último resultado de cada bot
        self.estado: dict[int, str] = {}
        self.decisiones: dict[int, str] = {}      # orden de compra: índice -> APROBADA/RECHAZADA

        self.v_base = tk.StringVar(value=base or self.ajustes.get("base") or str(Path.home() / "DonBelisario"))
        self.v_rol = tk.StringVar(value=self.ajustes.get("rol", ROLES[0]))
        self.v_local = tk.StringVar(value="Todos")
        self.v_enviar = tk.BooleanVar(value=False)
        self.v_fecha = tk.StringVar(value=date.today().strftime("%d/%m/%Y"))
        self.v_solo_alertas = tk.BooleanVar(value=False)

        self._estilos()
        self._ui()
        self.v_rol.trace_add("write", lambda *_: self._aplicar_rol())
        self.v_local.trace_add("write", lambda *_: self._pintar())
        self.v_base.trace_add("write", lambda *_: self._archivos())
        self._aplicar_rol()
        self._archivos()
        self._cargar_config_en_form()
        self.after(150, self._bombear)

    # ------------------------------------------------------------------ estilos
    def _estilos(self) -> None:
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", background=FONDO, font=("Segoe UI", 10))
        st.configure("TFrame", background=FONDO)
        st.configure("Card.TFrame", background=BLANCO, relief="solid", borderwidth=1)
        st.configure("TLabel", background=FONDO)
        st.configure("TNotebook", background=FONDO, borderwidth=0)
        st.configure("TNotebook.Tab", padding=(16, 8), font=("Segoe UI", 10, "bold"))
        st.map("TNotebook.Tab", background=[("selected", BORDO), ("!selected", "#E7DFE0")],
               foreground=[("selected", "#FFFFFF"), ("!selected", "#333333")])
        st.configure("Treeview", rowheight=26, font=("Segoe UI", 10), background=BLANCO, fieldbackground=BLANCO)
        st.configure("Treeview.Heading", background=BORDO, foreground="#FFFFFF", font=("Segoe UI", 10, "bold"))
        st.map("Treeview.Heading", background=[("active", BORDO_OSC)])
        st.configure("Accion.TButton", background=BORDO, foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(8, 10))
        st.map("Accion.TButton", background=[("active", BORDO_OSC), ("disabled", "#C9B8BB")])
        st.configure("Peq.TButton", padding=(8, 6))
        st.configure("Verde.TButton", background=VERDE, foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(10, 8))
        st.map("Verde.TButton", background=[("active", "#0F6A31"), ("disabled", "#B7D3C0")])
        st.configure("Rojo.TButton", background=ROJO, foreground="#FFFFFF", font=("Segoe UI", 10, "bold"), padding=(10, 8))
        st.map("Rojo.TButton", background=[("active", "#B5122E"), ("disabled", "#E9B5BF")])
        st.configure("Horizontal.TProgressbar", background=BORDO, troughcolor="#E7DFE0")

    # ------------------------------------------------------------------ interfaz
    def _ui(self) -> None:
        cab = tk.Frame(self, bg=BORDO)
        cab.pack(fill="x")
        tk.Label(cab, text="🐔  Don Belisario · Control de Inventario", bg=BORDO, fg="white",
                 font=("Segoe UI", 16, "bold")).pack(side="left", padx=16, pady=10)
        der = tk.Frame(cab, bg=BORDO)
        der.pack(side="right", padx=16)
        for txt, var, vals, ancho in (("Rol", self.v_rol, ROLES, 22), ("Local", self.v_local, ["Todos"], 18)):
            tk.Label(der, text=txt, bg=BORDO, fg="#F9D8DC").pack(side="left", padx=(12, 4))
            cb = ttk.Combobox(der, textvariable=var, values=vals, state="readonly", width=ancho)
            cb.pack(side="left")
            if txt == "Local":
                self.cb_local = cb

        fila = ttk.Frame(self)
        fila.pack(fill="x", padx=14, pady=(10, 0))
        ttk.Label(fila, text="Carpeta de datos:").pack(side="left")
        ttk.Entry(fila, textvariable=self.v_base).pack(side="left", fill="x", expand=True, padx=8)
        ttk.Button(fila, text="Examinar…", style="Peq.TButton", command=self._examinar).pack(side="left")
        ttk.Button(fila, text="Crear plantillas", style="Peq.TButton", command=self._plantillas).pack(side="left", padx=6)
        ttk.Button(fila, text="Abrir carpeta", style="Peq.TButton", command=lambda: abrir(Path(self.v_base.get()))).pack(side="left")

        cuerpo = ttk.Frame(self)
        cuerpo.pack(fill="both", expand=True, padx=14, pady=10)
        self._panel_izq(cuerpo)
        self.nb = ttk.Notebook(cuerpo)
        self.nb.pack(side="left", fill="both", expand=True, padx=(12, 0))
        self.t_resumen, self.t_quiebres, self.t_fefo = ttk.Frame(self.nb), ttk.Frame(self.nb), ttk.Frame(self.nb)
        self.t_orden, self.t_log, self.t_config = ttk.Frame(self.nb), ttk.Frame(self.nb), ttk.Frame(self.nb)
        for t, n in ((self.t_resumen, "📊  Resumen"), (self.t_quiebres, "⚠  Quiebres de stock"), (self.t_fefo, "⏳  Caducidad FEFO"),
                     (self.t_orden, "🛒  Orden de compra"), (self.t_log, "📝  Registro"), (self.t_config, "⚙  Configuración")):
            self.nb.add(t, text=n)
        self._tab_resumen()
        self._tab_quiebres()
        self._tab_fefo()
        self._tab_orden()
        self._tab_log()
        self._tab_config()
        self.barra = ttk.Label(self, text="Listo.", anchor="w", background="#E7DFE0", padding=(12, 4))
        self.barra.pack(fill="x", side="bottom")

    def _panel_izq(self, padre) -> None:
        izq = ttk.Frame(padre, width=300)
        izq.pack(side="left", fill="y")
        izq.pack_propagate(False)

        c1 = ttk.Frame(izq, style="Card.TFrame", padding=12)
        c1.pack(fill="x")
        ttk.Label(c1, text="Archivos de entrada", font=("Segoe UI", 11, "bold"), background=BLANCO).pack(anchor="w")
        self.l_archivos = {}
        for n in engine.COLUMNAS:
            lb = tk.Label(c1, text=n, bg=BLANCO, anchor="w", justify="left", font=("Segoe UI", 9))
            lb.pack(fill="x", pady=1)
            self.l_archivos[n] = lb

        c2 = ttk.Frame(izq, style="Card.TFrame", padding=12)
        c2.pack(fill="x", pady=10)
        ttk.Label(c2, text="Ejecución", font=("Segoe UI", 11, "bold"), background=BLANCO).pack(anchor="w")
        f = tk.Frame(c2, bg=BLANCO)
        f.pack(fill="x", pady=(6, 2))
        tk.Label(f, text="Fecha de corte FEFO:", bg=BLANCO).pack(side="left")
        ttk.Entry(f, textvariable=self.v_fecha, width=11).pack(side="left", padx=6)
        self.chk_enviar = tk.Checkbutton(c2, text="Enviar correos reales (si no, modo sombra: genera todo sin enviar)",
                                         variable=self.v_enviar, bg=BLANCO, justify="left", anchor="w",
                                         activebackground=BLANCO, wraplength=235)
        self.chk_enviar.pack(fill="x", pady=4)
        self.b_todo = ttk.Button(c2, text="▶  Ejecutar todo (1→2→3→4)", style="Accion.TButton",
                                 command=lambda: self._ejecutar((1, 2, 3, 4)))
        self.b_todo.pack(fill="x", pady=(6, 4))
        self.b_asist = ttk.Button(c2, text="↻  Actualizar mi local (1+3)", style="Accion.TButton",
                                  command=lambda: self._ejecutar((1, 3)))
        self.b_bots = {}
        fb = tk.Frame(c2, bg=BLANCO)
        fb.pack(fill="x")
        for i, n in enumerate((1, 2, 3, 4)):
            b = ttk.Button(fb, text=f"Bot {n}", style="Peq.TButton", command=lambda n=n: self._ejecutar((n,)))
            b.grid(row=0, column=i, padx=2, sticky="ew")
            fb.columnconfigure(i, weight=1)
            self.b_bots[n] = b
        self.progreso = ttk.Progressbar(c2, mode="indeterminate")
        self.progreso.pack(fill="x", pady=(8, 0))

        c3 = ttk.Frame(izq, style="Card.TFrame", padding=12)
        c3.pack(fill="x")
        ttk.Label(c3, text="Estado de los bots", font=("Segoe UI", 11, "bold"), background=BLANCO).pack(anchor="w")
        self.l_bots = {}
        for n, nombre in BOTS.items():
            lb = tk.Label(c3, text=f"●  Bot {n} · {nombre}", bg=BLANCO, anchor="w", fg="#A99DA0")
            lb.pack(fill="x", pady=1)
            self.l_bots[n] = lb

    # -------- Resumen
    def _tab_resumen(self) -> None:
        f = self.t_resumen
        cards = ttk.Frame(f)
        cards.pack(fill="x", padx=10, pady=10)
        self.kpi = {}
        defs = [("insumos", "INSUMOS EVALUADOS", BORDO), ("alertas", "ALERTAS DE QUIEBRE", ROJO),
                ("ok", "INVENTARIO ÓPTIMO", VERDE), ("deficit", "DÉFICIT EN ALERTAS", AMBAR),
                ("lotes", "LOTES CRÍTICOS", ROJO), ("compra", "COMPRA SUGERIDA", BORDO)]
        for i, (k, t, col) in enumerate(defs):
            c = tk.Frame(cards, bg=BLANCO, highlightbackground="#D7D0D1", highlightthickness=1)
            c.grid(row=0, column=i, sticky="nsew", padx=4)
            cards.columnconfigure(i, weight=1)
            tk.Frame(c, bg=col, height=3).pack(fill="x")
            tk.Label(c, text=t, bg=BLANCO, fg=GRIS, font=("Segoe UI", 8, "bold")).pack(pady=(8, 0))
            v = tk.Label(c, text="–", bg=BLANCO, fg=col, font=("Segoe UI", 20, "bold"))
            v.pack(pady=(0, 8))
            self.kpi[k] = v
        graf = ttk.Frame(f)
        graf.pack(fill="both", expand=True, padx=10)
        self.cv_barras = tk.Canvas(graf, bg=BLANCO, highlightthickness=1, highlightbackground="#D7D0D1", height=250)
        self.cv_barras.pack(side="left", fill="both", expand=True, padx=(4, 6))
        self.cv_dona = tk.Canvas(graf, bg=BLANCO, highlightthickness=1, highlightbackground="#D7D0D1", width=300, height=250)
        self.cv_dona.pack(side="left", fill="y", padx=(0, 4))
        self.cv_barras.bind("<Configure>", lambda e: self._pintar_graficos())
        self.cv_dona.bind("<Configure>", lambda e: self._pintar_graficos())
        self.l_resumen = tk.Label(f, text="Ejecuta el flujo para ver los indicadores.", bg=FONDO, fg=GRIS,
                                  justify="left", anchor="w", wraplength=820, font=("Segoe UI", 10))
        self.l_resumen.pack(fill="x", padx=14, pady=10)
        fb = ttk.Frame(f)
        fb.pack(fill="x", padx=12, pady=(0, 10))
        ttk.Button(fb, text="Abrir dashboard en Excel", style="Peq.TButton",
                   command=lambda: self._abrir_excel("consumo_consolidado.xlsx")).pack(side="left")

    def _tabla(self, padre, cols: list[tuple[str, int, str]], altura: int = 14) -> ttk.Treeview:
        marco = ttk.Frame(padre)
        marco.pack(fill="both", expand=True, padx=10, pady=(4, 6))
        tv = ttk.Treeview(marco, columns=[c[0] for c in cols], show="headings", height=altura)
        for nombre, ancho, anc in cols:
            tv.heading(nombre, text=nombre)
            tv.column(nombre, width=ancho, anchor=anc)  # type: ignore[arg-type]
        sb = ttk.Scrollbar(marco, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        return tv

    def _tab_quiebres(self) -> None:
        f = self.t_quiebres
        top = ttk.Frame(f)
        top.pack(fill="x", padx=10, pady=(10, 0))
        self.l_q = ttk.Label(top, text="", font=("Segoe UI", 10, "bold"))
        self.l_q.pack(side="left")
        ttk.Checkbutton(top, text="Mostrar solo alertas", variable=self.v_solo_alertas,
                        command=self._pintar).pack(side="right")
        self.tv_q = self._tabla(f, [("Local", 120, "w"), ("Insumo", 170, "w"), ("Consumo teórico", 118, "e"),
                                    ("Stock actual", 100, "e"), ("Diferencia", 92, "e"), ("Estado", 230, "w")])
        self.tv_q.tag_configure("alerta", background="#FFC7CE", foreground="#9C0006")
        self.tv_q.tag_configure("ok", background="#FFFFFF")
        ttk.Button(f, text="Abrir en Excel", style="Peq.TButton",
                   command=lambda: self._abrir_excel("consumo_consolidado.xlsx")).pack(anchor="e", padx=12, pady=(0, 8))

    def _tab_fefo(self) -> None:
        f = self.t_fefo
        self.l_f = ttk.Label(f, text="", font=("Segoe UI", 10, "bold"))
        self.l_f.pack(anchor="w", padx=10, pady=(10, 0))
        self.tv_f = self._tabla(f, [("Nivel", 72, "center"), ("Local", 118, "w"), ("Insumo", 150, "w"), ("Lote", 92, "w"),
                                    ("Vence", 84, "center"), ("Días", 44, "center"), ("Cantidad", 68, "e"),
                                    ("Acción sugerida", 250, "w")])
        for n, (bg, fg) in SEMAFORO.items():
            self.tv_f.tag_configure(n, background=bg, foreground=fg)
        ttk.Button(f, text="Abrir en Excel", style="Peq.TButton",
                   command=lambda: self._abrir_excel("alertas_caducidad.xlsx")).pack(anchor="e", padx=12, pady=(0, 8))

    def _tab_orden(self) -> None:
        f = self.t_orden
        self.l_o = ttk.Label(f, text="", font=("Segoe UI", 10, "bold"))
        self.l_o.pack(anchor="w", padx=10, pady=(10, 0))
        ttk.Label(f, text="Control humano: la orden NO se envía al proveedor hasta que el gerente la apruebe.",
                  foreground=GRIS).pack(anchor="w", padx=10)
        self.tv_o = self._tabla(f, [("Decisión", 95, "center"), ("Prioridad", 80, "center"), ("Local", 130, "w"),
                                    ("Insumo", 170, "w"), ("Cantidad", 80, "e"), ("Costo S/", 85, "e"),
                                    ("Proveedor", 150, "w")], altura=12)
        self.tv_o.tag_configure("ALTA", background="#FCE4D6", foreground="#833C0B")
        self.tv_o.tag_configure("APROBADA", background="#C6EFCE", foreground="#006100")
        self.tv_o.tag_configure("RECHAZADA", background="#E7E6E6", foreground="#6B6264")
        self.tv_o.configure(selectmode="extended")
        fb = ttk.Frame(f)
        fb.pack(fill="x", padx=10, pady=(0, 10))
        self.b_apr = ttk.Button(fb, text="✔  Aprobar seleccionadas", style="Verde.TButton", command=lambda: self._decidir("APROBADA", False))
        self.b_apr.pack(side="left")
        ttk.Button(fb, text="✔  Aprobar todas las visibles", style="Verde.TButton",
                   command=lambda: self._decidir("APROBADA", True)).pack(side="left", padx=6)
        ttk.Button(fb, text="✖  Rechazar seleccionadas", style="Rojo.TButton",
                   command=lambda: self._decidir("RECHAZADA", False)).pack(side="left")
        ttk.Button(fb, text="Abrir orden en Excel", style="Peq.TButton",
                   command=lambda: self._abrir_excel("orden_compra.xlsx")).pack(side="right")

    def _tab_log(self) -> None:
        self.txt = ScrolledText(self.t_log, state="disabled", font=("Consolas", 10), bg="#FFFFFF", wrap="word")
        self.txt.pack(fill="both", expand=True, padx=10, pady=10)
        self.txt.tag_configure("err", foreground=ROJO)
        self.txt.tag_configure("aviso", foreground=AMBAR)
        self.txt.tag_configure("ok", foreground=VERDE)
        fb = ttk.Frame(self.t_log)
        fb.pack(fill="x", padx=10, pady=(0, 10))
        ttk.Button(fb, text="Abrir carpeta de auditoría (Logs)", style="Peq.TButton",
                   command=lambda: abrir(Path(self.v_base.get()) / "Logs")).pack(side="left")

    def _tab_config(self) -> None:
        f = ttk.Frame(self.t_config, padding=20)
        f.pack(fill="both", expand=True)
        ttk.Label(f, text="Correo de envío (SMTP)", font=("Segoe UI", 12, "bold")).grid(row=0, column=0, columnspan=2, sticky="w")
        self.cfg_v = {k: tk.StringVar() for k in ("host", "port", "user", "clave", "to", "margen", "fuente", "modo")}
        campos = [("Servidor SMTP", "host", None), ("Puerto", "port", None), ("Correo remitente", "user", None),
                  ("Clave de aplicación", "clave", "*"), ("Correo destinatario", "to", None)]
        r = 1
        for et, k, show in campos:
            ttk.Label(f, text=et).grid(row=r, column=0, sticky="w", pady=4)
            ttk.Entry(f, textvariable=self.cfg_v[k], width=44, show=show or "").grid(row=r, column=1, sticky="w", padx=10)
            r += 1
        ttk.Label(f, text="Usa una clave de aplicación de Google (no tu contraseña). Se guarda en config.ini dentro de la carpeta de datos.",
                  foreground=GRIS, wraplength=640).grid(row=r, column=0, columnspan=2, sticky="w", pady=(0, 12))
        r += 1
        ttk.Label(f, text="Reglas", font=("Segoe UI", 12, "bold")).grid(row=r, column=0, sticky="w", pady=(6, 0))
        r += 1
        ttk.Label(f, text="Colchón de seguridad (Bot 4)").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Entry(f, textvariable=self.cfg_v["margen"], width=10).grid(row=r, column=1, sticky="w", padx=10)
        r += 1
        ttk.Label(f, text="Consumo requerido (Bot 4)").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=self.cfg_v["fuente"], state="readonly", width=42,
                     values=["columna  (original: columna ConsumoRequerido de stock.xlsx)",
                             "bot1  (integrado: consumo teórico calculado por el Bot 1)"]).grid(row=r, column=1, sticky="w", padx=10)
        r += 1
        ttk.Label(f, text="Modo de correo").grid(row=r, column=0, sticky="w", pady=4)
        ttk.Combobox(f, textvariable=self.cfg_v["modo"], state="readonly", width=42,
                     values=["separado  (original: un correo por bot)",
                             "unico  (integrado: un solo correo consolidado)"]).grid(row=r, column=1, sticky="w", padx=10)
        r += 1
        fb = ttk.Frame(f)
        fb.grid(row=r, column=0, columnspan=2, sticky="w", pady=16)
        ttk.Button(fb, text="Guardar configuración", style="Accion.TButton", command=self._guardar_config).pack(side="left")
        ttk.Button(fb, text="Enviar correo de prueba", style="Peq.TButton", command=self._probar_correo).pack(side="left", padx=10)

    # ------------------------------------------------------------------ acciones
    def _examinar(self) -> None:
        d = filedialog.askdirectory(title="Carpeta con ventas.xlsx, receta.xlsx, stock.xlsx y lotes.xlsx",
                                    initialdir=self.v_base.get() if Path(self.v_base.get()).exists() else None)
        if d:
            self.v_base.set(d)
            self._cargar_config_en_form()

    def _plantillas(self) -> None:
        creados = engine.crear_plantillas(self.v_base.get())
        self._archivos()
        if creados:
            messagebox.showinfo("Plantillas creadas", "Se crearon (con una fila de ejemplo):\n\n" + "\n".join(p.name for p in creados)
                                + "\n\nBorra la fila de ejemplo y pega tus datos. Los archivos que ya existían no se tocaron.")
        else:
            messagebox.showinfo("Plantillas", "Los 4 archivos ya existen; no se modificó nada.")

    def _archivos(self) -> None:
        for it in engine.validar_entorno(self.v_base.get()):
            lb = self.l_archivos[it["archivo"]]
            if not it["existe"]:
                lb.configure(text=f"✖  {it['archivo']}  (no existe)", fg=ROJO)
            elif it["error"]:
                lb.configure(text=f"✖  {it['archivo']}  ({it['error'][:40]})", fg=ROJO)
            elif it["faltan"]:
                lb.configure(text=f"✖  {it['archivo']}  falta: {', '.join(it['faltan'])}", fg=ROJO, wraplength=270)
            elif it["archivo"] == "stock.xlsx" and not it.get("compra_ok", True):
                lb.configure(text=f"⚠  {it['archivo']}  ({it['filas']} filas) sin columnas de compra", fg=AMBAR)
            else:
                lb.configure(text=f"✔  {it['archivo']}  ({it['filas']} filas)", fg=VERDE)

    def _cfg(self) -> engine.Config:
        return engine.cargar_config(self.v_base.get())

    def _ejecutar(self, pasos: tuple) -> None:
        if self.ocupado:
            return
        try:
            hoy = datetime.strptime(self.v_fecha.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            messagebox.showerror("Fecha de corte", "Usa el formato dd/mm/aaaa, por ejemplo 20/11/2026.")
            return
        if not Path(self.v_base.get()).exists():
            messagebox.showerror("Carpeta de datos", "La carpeta no existe. Usa «Examinar…» o «Crear plantillas».")
            return
        enviar = self.v_enviar.get() and self._es_gerente()
        cfg = self._cfg()
        if enviar and not messagebox.askyesno("Enviar correos reales", f"Se enviarán correos reales a:\n{cfg.mail_to or '(sin destinatario)'}\n\n¿Continuar?"):
            return
        self.ocupado = True
        self.progreso.start(12)
        self._botones(False)
        self._log(f"── Ejecución {datetime.now():%d/%m/%Y %H:%M:%S} · bots {', '.join(map(str, pasos))} · "
                  f"{'CORREOS REALES' if enviar else 'modo sombra (sin correos)'} · corte {hoy:%d/%m/%Y}")
        self.barra.configure(text="Ejecutando…")
        for n in pasos:
            self._color_bot(n, "run")

        def trabajo() -> None:
            try:
                c = engine.ejecutar(cfg, pasos, hoy, enviar, log=lambda m: self.cola.put(("log", m)))
                self.cola.put(("fin", c))
            except Exception as e:  # noqa: BLE001
                self.cola.put(("fatal", str(e)))

        threading.Thread(target=trabajo, daemon=True).start()

    def _bombear(self) -> None:
        try:
            while True:
                tipo, dato = self.cola.get_nowait()
                if tipo == "log":
                    self._log(dato)
                elif tipo == "fin":
                    self._terminar(dato)
                elif tipo == "fatal":
                    self._log(f"ERROR: {dato}")
                    self._terminar(None)
                elif tipo == "msg":
                    self.barra.configure(text=dato)
        except queue.Empty:
            pass
        self.after(150, self._bombear)

    def _terminar(self, c) -> None:
        self.progreso.stop()
        self.ocupado = False
        self._botones(True)
        if c is not None:
            for n in (1, 2, 3, 4):
                res = getattr(c, f"res{n}")
                if res is not None:
                    self.res[n] = res
                    if n == 4:
                        self.decisiones = {}
                if n in c.estado:
                    self.estado[n] = c.estado[n]
            ok = sum(1 for e in c.estado.values() if e in ("OK", "SIMULADO"))
            self.barra.configure(text=f"Terminado: {ok} de {len(c.estado)} bots sin errores · {datetime.now():%H:%M:%S}")
            for n, e in c.estado.items():
                self._color_bot(n, e)
        self._archivos()
        self._pintar()

    def _botones(self, on: bool) -> None:
        est = "normal" if on else "disabled"
        for b in (self.b_todo, self.b_asist, *self.b_bots.values()):
            b.configure(state=est)

    def _color_bot(self, n: int, e: str) -> None:
        col, ico = {"OK": (VERDE, "●"), "SIMULADO": (AMBAR, "●"), "ERROR": (ROJO, "●"), "run": (BORDO, "◌")}.get(e, ("#A99DA0", "●"))
        extra = {"SIMULADO": "  (sombra)", "ERROR": "  (error)", "run": "  …"}.get(e, "")
        self.l_bots[n].configure(fg=col, text=f"{ico}  Bot {n} · {BOTS[n]}{extra}")

    def _log(self, m: str) -> None:
        tag = "err" if "ERROR" in m else "aviso" if "Aviso" in m else "ok" if ("completada" in m or "enviado" in m) else ""
        self.txt.configure(state="normal")
        self.txt.insert("end", m + "\n", tag)
        self.txt.see("end")
        self.txt.configure(state="disabled")

    def _abrir_excel(self, nombre: str) -> None:
        ruta = Path(self.v_base.get()) / nombre
        if ruta.exists():
            abrir(ruta)
        else:
            messagebox.showinfo("Archivo no generado", f"Todavía no existe {nombre}. Ejecuta el bot correspondiente.")

    # ------------------------------------------------------------------ roles
    def _es_gerente(self) -> bool:
        return self.v_rol.get() == ROLES[0]

    def _aplicar_rol(self) -> None:
        g = self._es_gerente()
        self.ajustes["rol"] = self.v_rol.get()
        guardar_ajustes(self.ajustes)
        for t in (self.t_resumen, self.t_orden, self.t_config):
            self.nb.tab(t, state="normal" if g else "hidden")
        if g:
            self.b_asist.pack_forget()
            self.b_todo.pack(fill="x", pady=(6, 4), before=self.b_bots[1].master)
            for n, b in self.b_bots.items():
                b.configure(state="normal")
            self.chk_enviar.configure(state="normal")
        else:
            self.b_todo.pack_forget()
            self.b_asist.pack(fill="x", pady=(6, 4), before=self.b_bots[1].master)
            self.v_enviar.set(False)
            self.chk_enviar.configure(state="disabled")
            for n in (2, 4):
                self.b_bots[n].configure(state="disabled")
        self.nb.select(self.t_resumen if g else self.t_quiebres)

    # ------------------------------------------------------------------ pintar datos
    def _locales(self) -> list[str]:
        s: list[str] = []
        for n in (1, 3, 4):
            r = self.res.get(n)
            for f in (r.filas if r else []):
                if f["Local"] not in s:
                    s.append(f["Local"])
        return sorted(s)

    def _filtro(self, filas: list[dict]) -> list[tuple[int, dict]]:
        sel = self.v_local.get()
        return [(i, f) for i, f in enumerate(filas) if sel in ("Todos", "") or f["Local"] == sel]

    def _pintar(self) -> None:
        vals = ["Todos"] + self._locales()
        self.cb_local.configure(values=vals)
        if self.v_local.get() not in vals:
            self.v_local.set("Todos")
            return
        r1, r3, r4 = self.res.get(1), self.res.get(3), self.res.get(4)

        # Quiebres
        self.tv_q.delete(*self.tv_q.get_children())
        q = self._filtro(r1.filas) if r1 else []
        alertas = [(i, f) for i, f in q if f["Estado"].startswith("ALERTA")]
        for i, f in (alertas if self.v_solo_alertas.get() else q):
            self.tv_q.insert("", "end", tags=("alerta" if f["Estado"].startswith("ALERTA") else "ok",),
                             values=(f["Local"], f["Insumo"], f"{f['ConsumoTeorico']:,.2f}", f"{f['StockActual']:,.2f}",
                                     f"{f['Diferencia']:+,.2f}", f["Estado"]))
        self.l_q.configure(text=f"{len(alertas)} alerta(s) de quiebre en {len(q)} insumos evaluados" if r1 else "Sin datos: ejecuta el Bot 1.")

        # FEFO
        self.tv_f.delete(*self.tv_f.get_children())
        fe = self._filtro(r3.filas) if r3 else []
        for i, f in fe:
            self.tv_f.insert("", "end", tags=(f["Nivel"],),
                             values=(f["Nivel"], f["Local"], f["Insumo"], f["Lote"], f["FechaVencimiento"],
                                     int(f["DiasParaVencer"]), engine.fmt_num(f["CantidadLote"]), f["AccionSugerida"]))
        if r3:
            nota = f"{len(fe)} lote(s) en ventana crítica (vencidos, 24h, 48h y 72h)" + (f" · {len(r3.invalidas)} fila(s) con fecha inválida omitidas" if r3.invalidas else "")
            self.l_f.configure(text=nota if fe else "Sin lotes en ventana crítica para este local.")
        else:
            self.l_f.configure(text="Sin datos: ejecuta el Bot 3.")

        # Orden de compra
        self.tv_o.delete(*self.tv_o.get_children())
        orden = self._filtro(r4.filas) if r4 else []
        for i, f in orden:
            dec = self.decisiones.get(i, "Pendiente")
            tag = dec if dec in ("APROBADA", "RECHAZADA") else ("ALTA" if f["Prioridad"] == "ALTA" else "")
            self.tv_o.insert("", "end", iid=str(i), tags=(tag,),
                             values=(dec, f["Prioridad"], f["Local"], f["Insumo"], f"{f['CantidadAOrdenar']:,.2f}",
                                     f"{f['CostoEstimado']:,.2f}", f["Proveedor"]))
        if r4:
            tot = sum(f["CostoEstimado"] for _, f in orden)
            pend = sum(1 for i, _ in orden if i not in self.decisiones)
            self.l_o.configure(text=f"{len(orden)} ítem(s) · S/ {tot:,.2f} · {pend} pendiente(s) de decisión" if orden
                               else "Stock suficiente: no hay orden de compra para este local.")
        else:
            self.l_o.configure(text="Sin datos: ejecuta el Bot 4.")

        # KPIs
        self.kpi["insumos"].configure(text=str(len(q)) if r1 else "–")
        self.kpi["alertas"].configure(text=str(len(alertas)) if r1 else "–")
        self.kpi["ok"].configure(text=str(len(q) - len(alertas)) if r1 else "–")
        self.kpi["deficit"].configure(text=f"{sum(f['Diferencia'] for _, f in alertas):,.1f}" if r1 else "–")
        self.kpi["lotes"].configure(text=str(len(fe)) if r3 else "–")
        self.kpi["compra"].configure(text=f"S/ {sum(f['CostoEstimado'] for _, f in orden):,.0f}" if r4 else "–")
        r2 = self.res.get(2)
        lineas = []
        if r2:
            lineas.append(f"Riesgo global de quiebre: {r2.pct:.1f}% ({r2.alertas} de {r2.total} insumos).")
            lineas.append(f"Insumo con mayor déficit puntual: {r2.critico_fila}.")
            lineas.append(f"Insumo con mayor déficit acumulado (todos los locales): {r2.critico_acum}.")
        self.l_resumen.configure(text="\n".join(lineas) if lineas else "Ejecuta el flujo para ver los indicadores.")
        self._pintar_graficos()

    def _pintar_graficos(self) -> None:
        r1 = self.res.get(1)
        self.cv_barras.delete("all")
        self.cv_dona.delete("all")
        if not r1:
            for cv, t in ((self.cv_barras, "Consumo vs. stock por local"), (self.cv_dona, "Salud de stock")):
                cv.create_text(cv.winfo_width() / 2, cv.winfo_height() / 2, text=t + "\n(sin datos)", fill="#A99DA0", justify="center")
            return
        locs: dict[str, list[float]] = {}
        for f in r1.filas:
            a = locs.setdefault(f["Local"], [0.0, 0.0])
            a[0] += f["ConsumoTeorico"]
            a[1] += f["StockActual"]
        sel = self.v_local.get()
        datos = [(k, v[0], v[1]) for k, v in locs.items() if sel in ("Todos", "") or k == sel]
        self._barras(datos)
        filas = [f for f in r1.filas if sel in ("Todos", "") or f["Local"] == sel]
        n_al = sum(1 for f in filas if f["Estado"].startswith("ALERTA"))
        self._dona(len(filas) - n_al, n_al)

    def _barras(self, datos: list[tuple[str, float, float]]) -> None:
        cv = self.cv_barras
        w, h = cv.winfo_width(), cv.winfo_height()
        if w < 80 or not datos:
            return
        pl, pb, pt = 46, 40, 34
        mx = max(max(a, b) for _, a, b in datos) or 1
        cv.create_text(12, 14, anchor="w", text="Consumo vs. stock por local", font=("Segoe UI", 11, "bold"), fill=BORDO)
        for c, (col, t) in enumerate(((BORDO, "Consumo teórico"), (VERDE, "Stock actual"))):
            x = w - 250 + c * 125
            cv.create_rectangle(x, 8, x + 10, 18, fill=col, outline="")
            cv.create_text(x + 14, 13, anchor="w", text=t, font=("Segoe UI", 8))
        for k in range(5):
            y = h - pb - (h - pb - pt) * k / 4
            cv.create_line(pl, y, w - 10, y, fill="#E7E1E2")
            cv.create_text(pl - 6, y, anchor="e", text=f"{mx * k / 4:,.0f}", font=("Segoe UI", 8), fill=GRIS)
        gw = (w - pl - 14) / len(datos)
        for i, (lab, a, b) in enumerate(datos):
            x0 = pl + i * gw + gw * 0.14
            bw = gw * 0.34
            for j, (v, col) in enumerate(((a, BORDO), (b, VERDE))):
                y = h - pb - (v / mx) * (h - pb - pt)
                cv.create_rectangle(x0 + j * bw, y, x0 + (j + 1) * bw - 2, h - pb, fill=col, outline="")
            cv.create_text(pl + i * gw + gw / 2, h - pb + 14, text=lab, width=gw - 4, font=("Segoe UI", 8), justify="center")

    def _dona(self, ok: int, alerta: int) -> None:
        cv = self.cv_dona
        w, h = cv.winfo_width(), cv.winfo_height()
        cv.create_text(w / 2, 14, text="Salud de stock", font=("Segoe UI", 11, "bold"), fill=BORDO)
        total = ok + alerta
        if total == 0 or w < 80:
            return
        r = min(w, h - 60) / 2 - 12
        cx, cy = w / 2, 34 + r + 6
        if alerta in (0, total):
            cv.create_oval(cx - r, cy - r, cx + r, cy + r, fill=VERDE if alerta == 0 else ROJO, outline="")
        else:
            cv.create_arc(cx - r, cy - r, cx + r, cy + r, start=90, extent=-360 * ok / total, fill=VERDE, outline="")
            cv.create_arc(cx - r, cy - r, cx + r, cy + r, start=90 - 360 * ok / total, extent=-360 * alerta / total, fill=ROJO, outline="")
        cv.create_oval(cx - r * .55, cy - r * .55, cx + r * .55, cy + r * .55, fill=BLANCO, outline="")
        cv.create_text(cx, cy - 6, text=f"{alerta * 100 / total:.0f}%", font=("Segoe UI", 18, "bold"), fill=ROJO)
        cv.create_text(cx, cy + 14, text="en alerta", font=("Segoe UI", 8), fill=GRIS)
        cv.create_text(cx, h - 14, text=f"●  OK: {ok}        ●  Alertas: {alerta}", font=("Segoe UI", 9), fill=GRIS)

    # ------------------------------------------------------------------ aprobación de compra
    def _decidir(self, decision: str, todas: bool) -> None:
        r4 = self.res.get(4)
        if not r4 or not r4.filas:
            return
        ids = list(self.tv_o.get_children()) if todas else list(self.tv_o.selection())
        ids = [int(i) for i in ids if int(i) not in self.decisiones]
        if not ids:
            messagebox.showinfo("Orden de compra", "Selecciona ítems pendientes de decisión.")
            return
        aprobador = self.ajustes.get("aprobador") or simpledialog.askstring("Aprobador", "Nombre del gerente que decide:", parent=self)
        if not aprobador:
            return
        self.ajustes["aprobador"] = aprobador
        guardar_ajustes(self.ajustes)
        motivo = ""
        if decision == "RECHAZADA":
            motivo = simpledialog.askstring("Motivo del rechazo", "Motivo (opcional):", parent=self) or ""
        total = sum(r4.filas[i]["CostoEstimado"] for i in ids)
        if decision == "APROBADA" and not messagebox.askyesno(
                "Aprobar orden", f"Vas a aprobar {len(ids)} ítem(s) por S/ {total:,.2f}.\n¿Confirmas?"):
            return
        try:
            ruta = engine.registrar_decision(self._cfg(), r4.filas, {i: decision for i in ids}, aprobador, motivo)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("No se pudo registrar", str(e))
            return
        self.decisiones.update({i: decision for i in ids})
        self._log(f"[Bot 4] {len(ids)} ítem(s) {decision.lower()}s por {aprobador} (S/ {total:,.2f}). Registrado en Logs/decisiones_compra.csv")
        self._pintar()
        if ruta:
            messagebox.showinfo("Orden aprobada", f"Se generó la orden aprobada para enviar a los proveedores:\n\n{ruta}")

    # ------------------------------------------------------------------ configuración
    def _cargar_config_en_form(self) -> None:
        c = self._cfg()
        v = self.cfg_v
        v["host"].set(c.smtp_host)
        v["port"].set(str(c.smtp_port))
        v["user"].set(c.smtp_user)
        v["clave"].set(c.smtp_password)
        v["to"].set(c.mail_to)
        v["margen"].set(str(c.margen))
        v["fuente"].set("bot1  (integrado: consumo teórico calculado por el Bot 1)" if c.fuente_consumo == "bot1"
                        else "columna  (original: columna ConsumoRequerido de stock.xlsx)")
        v["modo"].set("unico  (integrado: un solo correo consolidado)" if c.modo_correo == "unico"
                      else "separado  (original: un correo por bot)")

    def _form_a_config(self) -> engine.Config:
        v = self.cfg_v
        c = self._cfg()
        c.smtp_host = v["host"].get().strip() or "smtp.gmail.com"
        c.smtp_port = int(v["port"].get().strip() or 587)
        c.smtp_user = v["user"].get().strip()
        c.smtp_password = v["clave"].get().replace(" ", "").strip()
        c.mail_to = v["to"].get().strip()
        c.margen = float(v["margen"].get().replace(",", ".") or 1.15)
        c.fuente_consumo = v["fuente"].get().split()[0] if v["fuente"].get() else "columna"
        c.modo_correo = v["modo"].get().split()[0] if v["modo"].get() else "separado"
        return c

    def _guardar_config(self) -> None:
        try:
            c = self._form_a_config()
            if not Path(self.v_base.get()).exists():
                Path(self.v_base.get()).mkdir(parents=True, exist_ok=True)
            engine.guardar_config(c)
            self.ajustes["base"] = self.v_base.get()
            guardar_ajustes(self.ajustes)
            messagebox.showinfo("Configuración", f"Guardada en {Path(self.v_base.get()) / 'config.ini'}")
        except ValueError:
            messagebox.showerror("Configuración", "Revisa el puerto y el colchón de seguridad: deben ser números.")

    def _probar_correo(self) -> None:
        try:
            c = self._form_a_config()
        except ValueError:
            messagebox.showerror("Configuración", "Revisa el puerto y el colchón: deben ser números.")
            return
        self.barra.configure(text="Enviando correo de prueba…")

        def t() -> None:
            try:
                engine.enviar_correo(c, engine.Mensaje("Prueba - Don Belisario Control de Inventario",
                                                       "Si lees esto, el correo está bien configurado.", [], "Don Belisario"), 1)
                self.cola.put(("msg", "Correo de prueba enviado correctamente."))
            except Exception as e:  # noqa: BLE001
                self.cola.put(("msg", f"No se pudo enviar: {e}"))

        threading.Thread(target=t, daemon=True).start()


def main() -> None:
    base = None
    if "--base" in sys.argv:
        base = sys.argv[sys.argv.index("--base") + 1]
    App(base).mainloop()


if __name__ == "__main__":
    main()
