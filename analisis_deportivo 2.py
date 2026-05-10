"""
=============================================================
  ANÁLISIS DE EQUIPOS SELECTIVOS 2024
  Ciencia de Datos — Fin de Parcial 2
  Alumno: [TU NOMBRE AQUÍ]
  Prof.: Ángel Suaste
=============================================================
Librerías utilizadas:
  - tkinter        : Interfaz gráfica (incluida en Python)
  - pandas         : Manipulación y análisis de datos
  - matplotlib     : Generación de gráficas
  - openpyxl       : Exportación a archivos Excel
  - importlib.metadata : Obtención de versiones de librerías
=============================================================
"""

# ── Verificación de dependencias antes de arrancar ──────────
import sys
import os

def verificar_dependencias():
    try:
        import tkinter
    except ImportError:
        print("ERROR: tkinter no está disponible.")
        print("Solución: Reinstala Python desde https://python.org")
        print("Asegúrate de marcar 'tcl/tk and IDLE' durante la instalación.")
        input("Presiona Enter para salir...")
        sys.exit(1)

    faltantes = []
    for lib in ["pandas", "matplotlib", "openpyxl"]:
        try:
            __import__(lib)
        except ImportError:
            faltantes.append(lib)

    if faltantes:
        print(f"ERROR: Faltan librerías: {', '.join(faltantes)}")
        print(f"Ejecuta:  pip install {' '.join(faltantes)}")
        input("Presiona Enter para salir...")
        sys.exit(1)

verificar_dependencias()

# ── Imports principales ─────────────────────────────────────
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import importlib.metadata

# ─────────────────────────────────────────────
# CONFIGURACIÓN GLOBAL
# ─────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
CSV_PATH = os.path.join(BASE_DIR, "01_2024_equipos_selectivos.csv")

COLOR_BG        = "#1A1A2E"
COLOR_PANEL     = "#16213E"
COLOR_ACCENT    = "#0F3460"
COLOR_HIGHLIGHT = "#E94560"
COLOR_TEXT      = "#EAEAEA"
COLOR_SUBTEXT   = "#A0A0B0"
FONT_SUBTITLE   = ("Segoe UI", 13)
FONT_BODY       = ("Segoe UI", 11)
FONT_SMALL      = ("Segoe UI", 9)


# ─────────────────────────────────────────────
# CARGA DE DATOS
# ─────────────────────────────────────────────
def cargar_datos():
    if not os.path.exists(CSV_PATH):
        tk.messagebox.showerror(
            "Archivo no encontrado",
            f"No se encontró el archivo:\n{CSV_PATH}\n\n"
            "Coloca el CSV en la misma carpeta que este script.")
        sys.exit(1)
    df = pd.read_csv(CSV_PATH, encoding="latin1")
    df["hombres_participantes"] = pd.to_numeric(df["hombres_participantes"], errors="coerce").fillna(0)
    df["mujeres_participantes"] = pd.to_numeric(df["mujeres_participantes"], errors="coerce").fillna(0)
    df["numero_equipos"]        = pd.to_numeric(df["numero_equipos"],        errors="coerce").fillna(0)
    df["total_participantes"]   = df["hombres_participantes"] + df["mujeres_participantes"]
    return df


# ─────────────────────────────────────────────
# SPLASH SCREEN
# ─────────────────────────────────────────────
class SplashScreen(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("")
        self.overrideredirect(True)
        w, h = 520, 300
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self.configure(bg=COLOR_BG)
        self.lift()
        self.attributes("-topmost", True)

        tk.Label(self, text="EQUIPOS SELECTIVOS 2024",
                 font=("Segoe UI", 18, "bold"),
                 bg=COLOR_BG, fg=COLOR_HIGHLIGHT).pack(pady=(50, 8))
        tk.Label(self, text="Ciencia de Datos  |  Analisis Estadistico",
                 font=FONT_SUBTITLE, bg=COLOR_BG, fg=COLOR_SUBTEXT).pack()

        self.prog_var = tk.DoubleVar()
        style = ttk.Style()
        style.configure("Splash.Horizontal.TProgressbar",
                        troughcolor=COLOR_ACCENT,
                        background=COLOR_HIGHLIGHT,
                        thickness=14)
        ttk.Progressbar(self, variable=self.prog_var, maximum=100,
                        length=360, style="Splash.Horizontal.TProgressbar").pack(pady=35)

        self.lbl = tk.Label(self, text="Iniciando...",
                            font=FONT_SMALL, bg=COLOR_BG, fg=COLOR_SUBTEXT)
        self.lbl.pack()
        tk.Label(self, text="Prof. Angel Suaste",
                 font=FONT_SMALL, bg=COLOR_BG, fg=COLOR_SUBTEXT).pack(side="bottom", pady=14)

        self._avanzar(0)

    def _avanzar(self, v):
        msgs = {0: "Cargando librerias...", 30: "Leyendo datos CSV...",
                60: "Preparando interfaz...", 85: "Aplicando estilos...", 100: "Listo!"}
        if v in msgs:
            self.lbl.config(text=msgs[v])
        self.prog_var.set(v)
        if v < 100:
            self.after(35, self._avanzar, min(v + 2, 100))
        else:
            self.after(600, self.destroy)


# ─────────────────────────────────────────────
# APP PRINCIPAL
# ─────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()
        self.df_original  = cargar_datos()
        self.df_filtrado  = self.df_original.copy()
        self.figura_actual = None

        splash = SplashScreen(self)
        splash.grab_set()
        self.wait_window(splash)

        self.title("Analisis de Equipos Selectivos 2024")
        self.configure(bg=COLOR_BG)
        w, h = 1200, 780
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self.minsize(900, 600)
        self.protocol("WM_DELETE_WINDOW", self._salir)

        self._aplicar_estilos()
        self._construir_ui()
        self.deiconify()
        self.lift()

    def _aplicar_estilos(self):
        s = ttk.Style(self)
        try:
            s.theme_use("clam")
        except Exception:
            pass
        s.configure("TFrame",       background=COLOR_BG)
        s.configure("Panel.TFrame", background=COLOR_PANEL)
        s.configure("TLabel",       background=COLOR_BG,    foreground=COLOR_TEXT,    font=FONT_BODY)
        s.configure("Panel.TLabel", background=COLOR_PANEL, foreground=COLOR_TEXT,    font=FONT_BODY)
        s.configure("TCombobox",    fieldbackground=COLOR_ACCENT, foreground=COLOR_TEXT,
                    background=COLOR_ACCENT, selectbackground=COLOR_HIGHLIGHT, selectforeground="white")
        s.map("TCombobox",
              fieldbackground=[("readonly", COLOR_ACCENT)],
              foreground=[("readonly", COLOR_TEXT)],
              selectbackground=[("readonly", COLOR_HIGHLIGHT)])
        s.configure("Accent.TButton",
                    background=COLOR_HIGHLIGHT, foreground="white",
                    font=("Segoe UI", 10, "bold"), borderwidth=0, padding=6)
        s.map("Accent.TButton", background=[("active", "#c73652")])
        s.configure("Neutral.TButton",
                    background=COLOR_ACCENT, foreground=COLOR_TEXT,
                    font=FONT_SMALL, borderwidth=0, padding=5)
        s.map("Neutral.TButton", background=[("active", "#1a4a80")])

    def _construir_ui(self):
        barra = tk.Frame(self, bg=COLOR_ACCENT, height=54)
        barra.pack(fill="x")
        barra.pack_propagate(False)
        tk.Label(barra, text="EQUIPOS SELECTIVOS 2024",
                 font=("Segoe UI", 15, "bold"),
                 bg=COLOR_ACCENT, fg="white").pack(side="left", padx=18, pady=10)
        ttk.Button(barra, text="Salir",       style="Accent.TButton",  command=self._salir).pack(side="right", padx=8, pady=12)
        ttk.Button(barra, text="Acerca de",   style="Neutral.TButton", command=self._acerca_de).pack(side="right", padx=4, pady=12)

        cont = ttk.Frame(self)
        cont.pack(fill="both", expand=True, padx=12, pady=10)

        self.pizq = ttk.Frame(cont, style="Panel.TFrame", width=285)
        self.pizq.pack(side="left", fill="y", padx=(0, 10))
        self.pizq.pack_propagate(False)

        self.pder = ttk.Frame(cont, style="Panel.TFrame")
        self.pder.pack(side="left", fill="both", expand=True)

        self._panel_izq()
        self._panel_der()

    def _sep(self, parent):
        ttk.Separator(parent, orient="horizontal").pack(fill="x", padx=14, pady=8)

    def _panel_izq(self):
        p   = self.pizq
        pad = {"padx": 14, "pady": 4}

        tk.Label(p, text="TIPO DE GRAFICA", font=("Segoe UI", 9, "bold"),
                 bg=COLOR_PANEL, fg=COLOR_HIGHLIGHT).pack(anchor="w", padx=14, pady=(14, 2))

        self.var_grafica = tk.StringVar(value="Participantes por disciplina")
        ttk.Combobox(p, textvariable=self.var_grafica, state="readonly", width=27,
                     values=["Participantes por disciplina",
                             "Equipos por nivel",
                             "Hombres vs Mujeres por disciplina",
                             "Top 10 dependencias"]).pack(**pad)

        self._sep(p)

        tk.Label(p, text="FILTROS", font=("Segoe UI", 9, "bold"),
                 bg=COLOR_PANEL, fg=COLOR_HIGHLIGHT).pack(anchor="w", padx=14, pady=(0, 2))

        for etiqueta, attr, opciones_fn in [
            ("Nivel educativo:", "var_nivel",
             lambda: ["Todos"] + sorted(self.df_original["nivel"].dropna().unique())),
            ("Disciplina:", "var_disc",
             lambda: ["Todas"] + sorted(self.df_original["disciplina"].dropna().unique())),
            ("Tipo de equipo:", "var_tipo",
             lambda: ["Todos"] + sorted(self.df_original["tipo_equipo"].dropna().unique())),
        ]:
            tk.Label(p, text=etiqueta, bg=COLOR_PANEL,
                     fg=COLOR_SUBTEXT, font=FONT_SMALL).pack(anchor="w", **pad)
            var = tk.StringVar(value=list(opciones_fn())[0])
            setattr(self, attr, var)
            ttk.Combobox(p, textvariable=var, state="readonly",
                         width=27, values=opciones_fn()).pack(**pad)

        self._sep(p)

        ttk.Button(p, text="Aplicar y graficar",  style="Accent.TButton",
                   command=self._aplicar).pack(padx=14, pady=4, fill="x")
        ttk.Button(p, text="Restablecer filtros",  style="Neutral.TButton",
                   command=self._restablecer).pack(padx=14, pady=4, fill="x")
        ttk.Button(p, text="Exportar a Excel",     style="Neutral.TButton",
                   command=self._exportar).pack(padx=14, pady=4, fill="x")

        self._sep(p)

        self.lbl_total    = tk.Label(p, text=f"Total registros: {len(self.df_original)}",
                                     bg=COLOR_PANEL, fg=COLOR_SUBTEXT, font=FONT_SMALL)
        self.lbl_total.pack(anchor="w", padx=14, pady=2)
        self.lbl_filtro   = tk.Label(p, text="Filtro activo: ninguno",
                                     bg=COLOR_PANEL, fg=COLOR_SUBTEXT, font=FONT_SMALL)
        self.lbl_filtro.pack(anchor="w", padx=14, pady=2)

    def _panel_der(self):
        p = self.pder
        self.lbl_tit = tk.Label(p, text="Selecciona una grafica y presiona 'Aplicar y graficar'",
                                font=("Segoe UI", 13, "bold"), bg=COLOR_PANEL, fg=COLOR_TEXT)
        self.lbl_tit.pack(pady=(14, 2))
        self.lbl_sub = tk.Label(p, text="", font=FONT_SMALL, bg=COLOR_PANEL, fg=COLOR_SUBTEXT)
        self.lbl_sub.pack()
        self.fcanvas = ttk.Frame(p, style="Panel.TFrame")
        self.fcanvas.pack(fill="both", expand=True, padx=10, pady=10)
        tk.Label(self.fcanvas,
                 text="Usa los filtros de la izquierda\ny presiona 'Aplicar y graficar'",
                 font=("Segoe UI", 14), bg=COLOR_PANEL, fg=COLOR_SUBTEXT,
                 justify="center").place(relx=0.5, rely=0.5, anchor="center")

    # ── Lógica ────────────────────────────────
    def _aplicar(self):
        df = self.df_original.copy()
        if self.var_nivel.get() != "Todos":
            df = df[df["nivel"] == self.var_nivel.get()]
        if self.var_disc.get() != "Todas":
            df = df[df["disciplina"] == self.var_disc.get()]
        if self.var_tipo.get() != "Todos":
            df = df[df["tipo_equipo"] == self.var_tipo.get()]
        self.df_filtrado = df
        self.lbl_filtro.config(text=f"Mostrando: {len(df)} registros")
        if df.empty:
            messagebox.showwarning("Sin datos",
                "No hay registros con los filtros seleccionados.")
            return
        self._graficar()

    def _restablecer(self):
        if not messagebox.askyesno("Restablecer", "¿Restablecer todos los filtros?"):
            return
        self.var_nivel.set("Todos")
        self.var_disc.set("Todas")
        self.var_tipo.set("Todos")
        self.df_filtrado = self.df_original.copy()
        self.lbl_filtro.config(text="Filtro activo: ninguno")
        messagebox.showinfo("Listo", "Filtros restablecidos.")

    def _graficar(self):
        if self.figura_actual:
            plt.close(self.figura_actual)
            self.figura_actual = None
        for w in self.fcanvas.winfo_children():
            w.destroy()

        tipo = self.var_grafica.get()
        df   = self.df_filtrado

        fig, ax = plt.subplots(figsize=(9, 5.2))
        fig.patch.set_facecolor("#16213E")
        ax.set_facecolor("#1A1A2E")
        ax.tick_params(colors=COLOR_TEXT, labelsize=8)
        ax.xaxis.label.set_color(COLOR_TEXT)
        ax.yaxis.label.set_color(COLOR_TEXT)
        ax.title.set_color(COLOR_TEXT)
        for sp in ax.spines.values():
            sp.set_edgecolor(COLOR_ACCENT)

        sub = ""

        if tipo == "Participantes por disciplina":
            d = (df.groupby("disciplina")[["hombres_participantes","mujeres_participantes"]]
                   .sum().sort_values("hombres_participantes", ascending=False))
            x, w2 = list(range(len(d))), 0.38
            ax.bar([i - w2/2 for i in x], d["hombres_participantes"], width=w2,
                   label="Hombres", color="#4DA6FF", edgecolor="none")
            ax.bar([i + w2/2 for i in x], d["mujeres_participantes"], width=w2,
                   label="Mujeres", color="#FF6B9D", edgecolor="none")
            ax.set_xticks(x)
            ax.set_xticklabels(d.index, rotation=45, ha="right", fontsize=7)
            ax.set_ylabel("Participantes")
            ax.set_title("Participantes por Disciplina")
            ax.legend(facecolor=COLOR_ACCENT, labelcolor=COLOR_TEXT, fontsize=8)
            sub = (f"Total hombres: {int(d['hombres_participantes'].sum())}  |  "
                   f"Total mujeres: {int(d['mujeres_participantes'].sum())}")

        elif tipo == "Equipos por nivel":
            d = df.groupby("nivel")["numero_equipos"].sum()
            wedges, texts, autos = ax.pie(
                d.values, labels=d.index, autopct="%1.1f%%",
                colors=["#E94560","#4DA6FF","#FFD700"][:len(d)],
                startangle=120, textprops={"color": COLOR_TEXT, "fontsize": 9})
            for a in autos: a.set_color("white")
            ax.set_title("Distribucion de Equipos por Nivel Educativo")
            sub = f"Total equipos: {int(d.sum())}"

        elif tipo == "Hombres vs Mujeres por disciplina":
            d = df.groupby("disciplina")[["hombres_participantes","mujeres_participantes"]].sum()
            total = d["hombres_participantes"] + d["mujeres_participantes"]
            d["pct"] = (d["mujeres_participantes"] / total.replace(0, float("nan"))) * 100
            d = d.dropna().sort_values("pct", ascending=True)
            bars = ax.barh(d.index, d["pct"],
                           color=[("#FF6B9D" if v >= 50 else "#4DA6FF") for v in d["pct"]],
                           edgecolor="none")
            ax.axvline(50, color="white", linestyle="--", alpha=0.5, linewidth=1)
            ax.set_xlabel("% Mujeres")
            ax.set_title("% de Participacion Femenina por Disciplina")
            ax.set_xlim(0, 108)
            for bar, val in zip(bars, d["pct"]):
                ax.text(val+1, bar.get_y()+bar.get_height()/2,
                        f"{val:.1f}%", va="center", color=COLOR_TEXT, fontsize=7)
            sub = "Linea punteada = 50% paridad"

        elif tipo == "Top 10 dependencias":
            d = (df.groupby("descripcion_dependencia")["total_participantes"]
                   .sum().nlargest(10).sort_values())
            ax.barh(d.index, d.values, color=COLOR_HIGHLIGHT, edgecolor="none")
            ax.set_xlabel("Total participantes")
            ax.set_title("Top 10 Dependencias por Participantes")
            ax.tick_params(axis="y", labelsize=7)
            for i, v in enumerate(d.values):
                ax.text(v+0.3, i, str(int(v)), va="center", color=COLOR_TEXT, fontsize=7)
            sub = "Suma hombres + mujeres por dependencia"

        fig.tight_layout()
        self.figura_actual = fig

        canvas = FigureCanvasTkAgg(fig, master=self.fcanvas)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        self.lbl_tit.config(text=tipo)
        self.lbl_sub.config(text=sub)

    def _exportar(self):
        if self.df_filtrado.empty:
            messagebox.showwarning("Sin datos", "No hay datos para exportar.")
            return
        if not messagebox.askyesno("Exportar",
                "Exportar datos a Excel?\n\n"
                "Se generaran 3 hojas:\n"
                "  Datos, Resumen_Disciplina, Resumen_Nivel"):
            return
        ruta = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="Guardar reporte",
            initialfile="reporte_equipos_selectivos.xlsx")
        if not ruta:
            return
        try:
            with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
                self.df_filtrado.to_excel(writer, sheet_name="Datos", index=False)
                (self.df_filtrado.groupby("disciplina")
                    .agg(equipos=("numero_equipos","sum"),
                         hombres=("hombres_participantes","sum"),
                         mujeres=("mujeres_participantes","sum"),
                         total=("total_participantes","sum"))
                    .reset_index()
                    .to_excel(writer, sheet_name="Resumen_Disciplina", index=False))
                (self.df_filtrado.groupby("nivel")
                    .agg(equipos=("numero_equipos","sum"),
                         hombres=("hombres_participantes","sum"),
                         mujeres=("mujeres_participantes","sum"),
                         total=("total_participantes","sum"))
                    .reset_index()
                    .to_excel(writer, sheet_name="Resumen_Nivel", index=False))
            messagebox.showinfo("Exportado", f"Guardado en:\n{ruta}")
        except PermissionError:
            messagebox.showerror("Error", "Cierra el archivo Excel si ya esta abierto.")
        except Exception as e:
            messagebox.showerror("Error al exportar", str(e))

    def _acerca_de(self):
        def gv(p):
            try: return importlib.metadata.version(p)
            except: return "estandar"

        v = tk.Toplevel(self)
        v.title("Acerca de")
        v.configure(bg=COLOR_BG)
        v.resizable(False, False)
        v.grab_set()
        w, h = 540, 440
        sw, sh = v.winfo_screenwidth(), v.winfo_screenheight()
        v.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")

        tk.Label(v, text="Acerca de esta aplicacion",
                 font=("Segoe UI", 15, "bold"),
                 bg=COLOR_BG, fg=COLOR_HIGHLIGHT).pack(pady=(22, 6))
        tk.Label(v,
                 text="Analisis de Equipos Selectivos 2024\n"
                      "Ciencia de Datos - Fin de Parcial 2\n"
                      "Prof. Angel Suaste",
                 font=FONT_BODY, bg=COLOR_BG, fg=COLOR_TEXT, justify="center").pack(pady=4)
        tk.Label(v, text="Descripcion:", font=("Segoe UI", 10, "bold"),
                 bg=COLOR_BG, fg=COLOR_SUBTEXT).pack(pady=(10, 2))
        tk.Label(v,
                 text="Aplicacion que carga datos abiertos de equipos deportivos\n"
                      "selectivos del gobierno, permite filtrar por nivel, disciplina\n"
                      "y tipo, genera 4 tipos de graficas dinamicas y exporta\n"
                      "reportes en Excel con multiples hojas de resumen.",
                 font=FONT_SMALL, bg=COLOR_BG, fg=COLOR_TEXT, justify="center").pack()
        tk.Label(v, text="Librerias utilizadas:", font=("Segoe UI", 10, "bold"),
                 bg=COLOR_BG, fg=COLOR_SUBTEXT).pack(pady=(12, 4))

        fl = tk.Frame(v, bg=COLOR_PANEL)
        fl.pack(padx=30, fill="x")
        tk.Label(fl, text=f"{'Libreria':<14}{'Version':<16}Funcion",
                 font=("Courier", 9, "bold"), bg=COLOR_PANEL,
                 fg=COLOR_HIGHLIGHT, anchor="w").pack(fill="x", padx=12, pady=(6, 2))
        for nom, ver, fun in [
            ("tkinter",    gv("tk"),          "Interfaz grafica"),
            ("pandas",     gv("pandas"),      "Manipulacion de datos"),
            ("matplotlib", gv("matplotlib"),  "Generacion de graficas"),
            ("openpyxl",   gv("openpyxl"),    "Exportacion a Excel"),
        ]:
            tk.Label(fl, text=f"{nom:<14}{ver:<16}{fun}",
                     font=("Courier", 9), bg=COLOR_PANEL,
                     fg=COLOR_TEXT, anchor="w").pack(fill="x", padx=12)
        tk.Label(fl, text="", bg=COLOR_PANEL).pack(pady=4)

        ttk.Button(v, text="Cerrar", style="Accent.TButton",
                   command=v.destroy).pack(pady=16)

    def _salir(self):
        if messagebox.askyesno("Salir", "Estas seguro de que deseas salir?"):
            if self.figura_actual:
                plt.close(self.figura_actual)
            self.quit()
            self.destroy()


if __name__ == "__main__":
    app = App()
    app.mainloop()
