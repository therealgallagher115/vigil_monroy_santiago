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
  - openpyxl       : Exportación a Excel
  - importlib.metadata : Obtención de versiones de librerías
=============================================================
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import pandas as pd
import matplotlib
matplotlib.use("TkAgg")
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import os
import importlib.metadata

# ─────────────────────────────────────────────
# CONFIGURACIÓN GLOBAL
# ─────────────────────────────────────────────
CSV_PATH = os.path.join(os.path.dirname(__file__), "01_2024_equipos_selectivos.csv")

COLOR_BG        = "#1A1A2E"
COLOR_PANEL     = "#16213E"
COLOR_ACCENT    = "#0F3460"
COLOR_HIGHLIGHT = "#E94560"
COLOR_TEXT      = "#EAEAEA"
COLOR_SUBTEXT   = "#A0A0B0"
FONT_TITLE      = ("Segoe UI", 22, "bold")
FONT_SUBTITLE   = ("Segoe UI", 13)
FONT_BODY       = ("Segoe UI", 11)
FONT_SMALL      = ("Segoe UI", 9)


# ─────────────────────────────────────────────
# CARGA DE DATOS
# ─────────────────────────────────────────────
def cargar_datos():
    df = pd.read_csv(CSV_PATH, encoding="latin1")
    df["hombres_participantes"] = pd.to_numeric(df["hombres_participantes"], errors="coerce").fillna(0)
    df["mujeres_participantes"] = pd.to_numeric(df["mujeres_participantes"], errors="coerce").fillna(0)
    df["numero_equipos"]        = pd.to_numeric(df["numero_equipos"],        errors="coerce").fillna(0)
    df["total_participantes"]   = df["hombres_participantes"] + df["mujeres_participantes"]
    return df


# ─────────────────────────────────────────────
# PANTALLA DE BIENVENIDA (Splash)
# ─────────────────────────────────────────────
class SplashScreen(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("")
        self.overrideredirect(True)
        w, h = 520, 300
        sw = self.winfo_screenwidth()
        sh = self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self.configure(bg=COLOR_BG)

        tk.Label(self, text="⚽  EQUIPOS SELECTIVOS 2024",
                 font=("Segoe UI", 18, "bold"),
                 bg=COLOR_BG, fg=COLOR_HIGHLIGHT).pack(pady=(50, 8))

        tk.Label(self, text="Ciencia de Datos · Análisis Estadístico",
                 font=FONT_SUBTITLE, bg=COLOR_BG, fg=COLOR_SUBTEXT).pack()

        self.prog_var = tk.DoubleVar()
        self.bar = ttk.Progressbar(self, variable=self.prog_var,
                                   maximum=100, length=360,
                                   mode="determinate")
        self.bar.pack(pady=35)

        self.lbl_estado = tk.Label(self, text="Iniciando…",
                                   font=FONT_SMALL, bg=COLOR_BG, fg=COLOR_SUBTEXT)
        self.lbl_estado.pack()

        tk.Label(self, text="Prof. Ángel Suaste",
                 font=FONT_SMALL, bg=COLOR_BG, fg=COLOR_SUBTEXT).pack(side="bottom", pady=14)

        self._avanzar(0)

    def _avanzar(self, valor):
        mensajes = {
            0:  "Cargando librerías…",
            30: "Leyendo datos CSV…",
            60: "Preparando interfaz…",
            85: "Aplicando estilos…",
            100:"¡Listo!",
        }
        if valor in mensajes:
            self.lbl_estado.config(text=mensajes[valor])
        self.prog_var.set(valor)
        if valor < 100:
            self.after(40, self._avanzar, min(valor + 2, 100))
        else:
            self.after(500, self.destroy)


# ─────────────────────────────────────────────
# APLICACIÓN PRINCIPAL
# ─────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.withdraw()                     # ocultar mientras carga splash
        self.df_original = cargar_datos()
        self.df_filtrado  = self.df_original.copy()
        self.figura_actual = None           # referencia a la figura matplotlib

        # — Splash —
        splash = SplashScreen(self)
        splash.grab_set()
        self.wait_window(splash)

        # — Ventana principal —
        self.title("Análisis de Equipos Selectivos 2024")
        self.configure(bg=COLOR_BG)
        w, h = 1200, 780
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        self.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        self.minsize(900, 600)

        self._aplicar_estilos_ttk()
        self._construir_ui()
        self.deiconify()

    # ── Estilos TTK ──────────────────────────
    def _aplicar_estilos_ttk(self):
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("TFrame",          background=COLOR_BG)
        style.configure("Panel.TFrame",    background=COLOR_PANEL)
        style.configure("TLabel",          background=COLOR_BG,    foreground=COLOR_TEXT,    font=FONT_BODY)
        style.configure("Panel.TLabel",    background=COLOR_PANEL, foreground=COLOR_TEXT,    font=FONT_BODY)
        style.configure("Sub.TLabel",      background=COLOR_PANEL, foreground=COLOR_SUBTEXT, font=FONT_SMALL)
        style.configure("TCombobox",       fieldbackground=COLOR_ACCENT, foreground=COLOR_TEXT,
                         background=COLOR_ACCENT, selectbackground=COLOR_HIGHLIGHT)
        style.map("TCombobox",
                  fieldbackground=[("readonly", COLOR_ACCENT)],
                  foreground      =[("readonly", COLOR_TEXT)])
        style.configure("Accent.TButton",
                         background=COLOR_HIGHLIGHT, foreground="white",
                         font=("Segoe UI", 10, "bold"), borderwidth=0, padding=6)
        style.map("Accent.TButton",
                  background=[("active", "#c73652")])
        style.configure("Neutral.TButton",
                         background=COLOR_ACCENT, foreground=COLOR_TEXT,
                         font=FONT_SMALL, borderwidth=0, padding=5)
        style.map("Neutral.TButton",
                  background=[("active", "#1a4a80")])
        style.configure("Progressbar",
                         troughcolor=COLOR_PANEL, background=COLOR_HIGHLIGHT)

    # ── Construcción UI ───────────────────────
    def _construir_ui(self):
        # Barra superior
        barra = tk.Frame(self, bg=COLOR_ACCENT, height=54)
        barra.pack(fill="x")
        barra.pack_propagate(False)

        tk.Label(barra, text="⚽  EQUIPOS SELECTIVOS 2024",
                 font=("Segoe UI", 15, "bold"),
                 bg=COLOR_ACCENT, fg="white").pack(side="left", padx=18, pady=10)

        # Botones barra superior
        ttk.Button(barra, text="⚙ Acerca de",
                   style="Neutral.TButton",
                   command=self._mostrar_acerca_de).pack(side="right", padx=6, pady=12)
        ttk.Button(barra, text="✖ Salir",
                   style="Accent.TButton",
                   command=self._salir).pack(side="right", padx=6, pady=12)

        # Layout principal: panel_izq + panel_der
        contenedor = ttk.Frame(self)
        contenedor.pack(fill="both", expand=True, padx=12, pady=10)

        self.panel_izq = ttk.Frame(contenedor, style="Panel.TFrame", width=280)
        self.panel_izq.pack(side="left", fill="y", padx=(0, 10))
        self.panel_izq.pack_propagate(False)

        self.panel_der = ttk.Frame(contenedor, style="Panel.TFrame")
        self.panel_der.pack(side="left", fill="both", expand=True)

        self._construir_panel_izq()
        self._construir_panel_der()

    # ── Panel izquierdo (filtros + opciones) ──
    def _construir_panel_izq(self):
        p = self.panel_izq
        pad = {"padx": 14, "pady": 5}

        tk.Label(p, text="OPCIONES", font=("Segoe UI", 10, "bold"),
                 bg=COLOR_PANEL, fg=COLOR_HIGHLIGHT).pack(anchor="w", **pad, pady=(14,2))
        ttk.Separator(p, orient="horizontal").pack(fill="x", padx=14, pady=4)

        # ── Selección de gráfica ──
        tk.Label(p, text="Tipo de gráfica:", bg=COLOR_PANEL, fg=COLOR_SUBTEXT,
                 font=FONT_SMALL).pack(anchor="w", **pad)
        self.var_grafica = tk.StringVar(value="Participantes por disciplina")
        self.combo_grafica = ttk.Combobox(p, textvariable=self.var_grafica,
                                          state="readonly", width=26,
                                          values=[
                                              "Participantes por disciplina",
                                              "Equipos por nivel",
                                              "Hombres vs Mujeres por disciplina",
                                              "Top 10 dependencias",
                                          ])
        self.combo_grafica.pack(**pad)

        ttk.Separator(p, orient="horizontal").pack(fill="x", padx=14, pady=10)
        tk.Label(p, text="FILTROS", font=("Segoe UI", 10, "bold"),
                 bg=COLOR_PANEL, fg=COLOR_HIGHLIGHT).pack(anchor="w", **pad, pady=(0,2))

        # Filtro: Nivel
        tk.Label(p, text="Nivel educativo:", bg=COLOR_PANEL, fg=COLOR_SUBTEXT,
                 font=FONT_SMALL).pack(anchor="w", **pad)
        niveles = ["Todos"] + sorted(self.df_original["nivel"].dropna().unique().tolist())
        self.var_nivel = tk.StringVar(value="Todos")
        ttk.Combobox(p, textvariable=self.var_nivel, state="readonly",
                     width=26, values=niveles).pack(**pad)

        # Filtro: Disciplina
        tk.Label(p, text="Disciplina:", bg=COLOR_PANEL, fg=COLOR_SUBTEXT,
                 font=FONT_SMALL).pack(anchor="w", **pad)
        discs = ["Todas"] + sorted(self.df_original["disciplina"].dropna().unique().tolist())
        self.var_disc = tk.StringVar(value="Todas")
        ttk.Combobox(p, textvariable=self.var_disc, state="readonly",
                     width=26, values=discs).pack(**pad)

        # Filtro: Tipo de equipo
        tk.Label(p, text="Tipo de equipo:", bg=COLOR_PANEL, fg=COLOR_SUBTEXT,
                 font=FONT_SMALL).pack(anchor="w", **pad)
        tipos = ["Todos"] + sorted(self.df_original["tipo_equipo"].dropna().unique().tolist())
        self.var_tipo = tk.StringVar(value="Todos")
        ttk.Combobox(p, textvariable=self.var_tipo, state="readonly",
                     width=26, values=tipos).pack(**pad)

        ttk.Separator(p, orient="horizontal").pack(fill="x", padx=14, pady=12)

        # Botones
        ttk.Button(p, text="✔ Aplicar filtros y graficar",
                   style="Accent.TButton",
                   command=self._aplicar_filtros_y_graficar).pack(**pad, fill="x")
        ttk.Button(p, text="↺ Restablecer filtros",
                   style="Neutral.TButton",
                   command=self._restablecer_filtros).pack(**pad, fill="x")
        ttk.Button(p, text="📥 Exportar a Excel",
                   style="Neutral.TButton",
                   command=self._exportar_excel).pack(**pad, fill="x")

        ttk.Separator(p, orient="horizontal").pack(fill="x", padx=14, pady=10)

        # Contador de registros
        self.lbl_registros = tk.Label(p, text="Registros: 1029",
                                      bg=COLOR_PANEL, fg=COLOR_SUBTEXT, font=FONT_SMALL)
        self.lbl_registros.pack(anchor="w", **pad)

    # ── Panel derecho (gráfica) ───────────────
    def _construir_panel_der(self):
        p = self.panel_der

        self.lbl_titulo_grafica = tk.Label(
            p, text="Selecciona una gráfica y presiona 'Aplicar'",
            font=("Segoe UI", 13, "bold"),
            bg=COLOR_PANEL, fg=COLOR_TEXT)
        self.lbl_titulo_grafica.pack(pady=(14, 4))

        self.lbl_subtitulo = tk.Label(
            p, text="", font=FONT_SMALL, bg=COLOR_PANEL, fg=COLOR_SUBTEXT)
        self.lbl_subtitulo.pack()

        self.frame_canvas = ttk.Frame(p, style="Panel.TFrame")
        self.frame_canvas.pack(fill="both", expand=True, padx=10, pady=10)

        # Placeholder
        self.lbl_placeholder = tk.Label(
            self.frame_canvas,
            text="📊\n\nUsa los filtros de la izquierda\ny presiona 'Aplicar filtros y graficar'",
            font=("Segoe UI", 14), bg=COLOR_PANEL, fg=COLOR_SUBTEXT,
            justify="center")
        self.lbl_placeholder.place(relx=0.5, rely=0.5, anchor="center")

    # ── Lógica de filtros ─────────────────────
    def _aplicar_filtros_y_graficar(self):
        df = self.df_original.copy()

        if self.var_nivel.get() != "Todos":
            df = df[df["nivel"] == self.var_nivel.get()]
        if self.var_disc.get() != "Todas":
            df = df[df["disciplina"] == self.var_disc.get()]
        if self.var_tipo.get() != "Todos":
            df = df[df["tipo_equipo"] == self.var_tipo.get()]

        self.df_filtrado = df
        self.lbl_registros.config(text=f"Registros: {len(df)}")

        if df.empty:
            messagebox.showwarning("Sin datos",
                "No hay registros con los filtros seleccionados.\nPrueba una combinación diferente.")
            return

        self._generar_grafica()

    def _restablecer_filtros(self):
        if messagebox.askyesno("Restablecer", "¿Deseas restablecer todos los filtros?"):
            self.var_nivel.set("Todos")
            self.var_disc.set("Todas")
            self.var_tipo.set("Todos")
            self.df_filtrado = self.df_original.copy()
            self.lbl_registros.config(text=f"Registros: {len(self.df_original)}")
            messagebox.showinfo("Listo", "Filtros restablecidos.")

    # ── Generación de gráficas ────────────────
    def _generar_grafica(self):
        # Limpiar canvas previo
        for widget in self.frame_canvas.winfo_children():
            widget.destroy()

        tipo = self.var_grafica.get()
        df   = self.df_filtrado

        fig, ax = plt.subplots(figsize=(9, 5.2))
        fig.patch.set_facecolor("#16213E")
        ax.set_facecolor("#1A1A2E")
        ax.tick_params(colors=COLOR_TEXT, labelsize=8)
        ax.xaxis.label.set_color(COLOR_TEXT)
        ax.yaxis.label.set_color(COLOR_TEXT)
        ax.title.set_color(COLOR_TEXT)
        for spine in ax.spines.values():
            spine.set_edgecolor(COLOR_ACCENT)

        subtitulo = ""

        # ── Gráfica 1: Participantes por disciplina ──
        if tipo == "Participantes por disciplina":
            datos = (df.groupby("disciplina")[["hombres_participantes","mujeres_participantes"]]
                       .sum().sort_values("hombres_participantes", ascending=False))
            x = range(len(datos))
            w = 0.38
            ax.bar([i - w/2 for i in x], datos["hombres_participantes"],
                   width=w, label="Hombres", color="#4DA6FF", edgecolor="none")
            ax.bar([i + w/2 for i in x], datos["mujeres_participantes"],
                   width=w, label="Mujeres", color="#FF6B9D", edgecolor="none")
            ax.set_xticks(list(x))
            ax.set_xticklabels(datos.index, rotation=45, ha="right", fontsize=7)
            ax.set_ylabel("Participantes")
            ax.set_title("Participantes por Disciplina")
            ax.legend(facecolor=COLOR_ACCENT, labelcolor=COLOR_TEXT)
            subtitulo = f"Total hombres: {int(datos['hombres_participantes'].sum())} | Total mujeres: {int(datos['mujeres_participantes'].sum())}"

        # ── Gráfica 2: Equipos por nivel ──
        elif tipo == "Equipos por nivel":
            datos = df.groupby("nivel")["numero_equipos"].sum()
            colores = ["#E94560", "#4DA6FF", "#FFD700", "#7FFF00"]
            wedges, texts, autotexts = ax.pie(
                datos.values, labels=datos.index, autopct="%1.1f%%",
                colors=colores[:len(datos)], startangle=120,
                textprops={"color": COLOR_TEXT, "fontsize": 9})
            for a in autotexts:
                a.set_color("white")
            ax.set_title("Distribución de Equipos por Nivel Educativo")
            subtitulo = f"Total equipos: {int(datos.sum())}"

        # ── Gráfica 3: Hombres vs Mujeres por disciplina ──
        elif tipo == "Hombres vs Mujeres por disciplina":
            datos = df.groupby("disciplina")[["hombres_participantes","mujeres_participantes"]].sum()
            datos["pct_mujeres"] = (datos["mujeres_participantes"] /
                                    (datos["hombres_participantes"] + datos["mujeres_participantes"])
                                    .replace(0, float("nan"))) * 100
            datos = datos.dropna().sort_values("pct_mujeres", ascending=True)
            bars = ax.barh(datos.index, datos["pct_mujeres"],
                           color=[("#FF6B9D" if v >= 50 else "#4DA6FF") for v in datos["pct_mujeres"]],
                           edgecolor="none")
            ax.axvline(50, color="white", linestyle="--", alpha=0.5, linewidth=1)
            ax.set_xlabel("% Mujeres participantes")
            ax.set_title("% de Participación Femenina por Disciplina")
            ax.set_xlim(0, 100)
            for bar, val in zip(bars, datos["pct_mujeres"]):
                ax.text(val + 1, bar.get_y() + bar.get_height()/2,
                        f"{val:.1f}%", va="center", color=COLOR_TEXT, fontsize=7)
            subtitulo = "Línea punteada = 50% paridad"

        # ── Gráfica 4: Top 10 dependencias ──
        elif tipo == "Top 10 dependencias":
            datos = (df.groupby("descripcion_dependencia")["total_participantes"]
                       .sum().nlargest(10).sort_values())
            ax.barh(datos.index, datos.values, color=COLOR_HIGHLIGHT, edgecolor="none")
            ax.set_xlabel("Total de participantes")
            ax.set_title("Top 10 Dependencias por Total de Participantes")
            ax.tick_params(axis="y", labelsize=7)
            for i, (val, name) in enumerate(zip(datos.values, datos.index)):
                ax.text(val + 0.5, i, str(int(val)), va="center", color=COLOR_TEXT, fontsize=7)
            subtitulo = "Suma de hombres + mujeres por dependencia"

        fig.tight_layout()

        canvas = FigureCanvasTkAgg(fig, master=self.frame_canvas)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

        self.figura_actual = fig
        self.lbl_titulo_grafica.config(text=tipo)
        self.lbl_subtitulo.config(text=subtitulo)

    # ── Exportar a Excel ──────────────────────
    def _exportar_excel(self):
        if self.df_filtrado.empty:
            messagebox.showwarning("Sin datos", "No hay datos para exportar.")
            return

        if not messagebox.askyesno("Exportar",
                "¿Deseas exportar los datos actuales a Excel?\n"
                "(Se generará también un resumen estadístico)"):
            return

        ruta = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="Guardar reporte Excel",
            initialfile="reporte_equipos_selectivos.xlsx")

        if not ruta:
            return

        try:
            with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
                # Hoja 1: datos filtrados
                self.df_filtrado.to_excel(writer, sheet_name="Datos", index=False)

                # Hoja 2: resumen por disciplina
                resumen = (self.df_filtrado
                           .groupby("disciplina")
                           .agg(
                               equipos=("numero_equipos","sum"),
                               hombres=("hombres_participantes","sum"),
                               mujeres=("mujeres_participantes","sum"),
                               total=("total_participantes","sum")
                           ).reset_index())
                resumen.to_excel(writer, sheet_name="Resumen_Disciplina", index=False)

                # Hoja 3: resumen por nivel
                nivel = (self.df_filtrado
                         .groupby("nivel")
                         .agg(
                             equipos=("numero_equipos","sum"),
                             hombres=("hombres_participantes","sum"),
                             mujeres=("mujeres_participantes","sum"),
                         ).reset_index())
                nivel.to_excel(writer, sheet_name="Resumen_Nivel", index=False)

            messagebox.showinfo("Exportado", f"Reporte guardado exitosamente en:\n{ruta}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo exportar:\n{e}")

    # ── Acerca de ─────────────────────────────
    def _mostrar_acerca_de(self):
        def get_ver(pkg):
            try:    return importlib.metadata.version(pkg)
            except: return "incluida en Python"

        libs = [
            ("tkinter",    "Interfaz gráfica de usuario",   get_ver("tk")),
            ("pandas",     "Manipulación de datos CSV",      get_ver("pandas")),
            ("matplotlib", "Generación de gráficas",         get_ver("matplotlib")),
            ("openpyxl",   "Exportación a archivos Excel",   get_ver("openpyxl")),
        ]

        ventana = tk.Toplevel(self)
        ventana.title("Acerca de")
        ventana.configure(bg=COLOR_BG)
        ventana.resizable(False, False)
        w, h = 520, 420
        sw, sh = ventana.winfo_screenwidth(), ventana.winfo_screenheight()
        ventana.geometry(f"{w}x{h}+{(sw-w)//2}+{(sh-h)//2}")
        ventana.grab_set()

        tk.Label(ventana, text="ℹ  Acerca de",
                 font=("Segoe UI", 15, "bold"),
                 bg=COLOR_BG, fg=COLOR_HIGHLIGHT).pack(pady=(20, 6))

        tk.Label(ventana,
                 text="Análisis de Equipos Selectivos 2024\n"
                      "Ciencia de Datos — Fin de Parcial 2\n"
                      "Prof. Ángel Suaste",
                 font=FONT_BODY, bg=COLOR_BG, fg=COLOR_TEXT,
                 justify="center").pack(pady=4)

        tk.Label(ventana,
                 text="Descripción del programa:",
                 font=("Segoe UI", 10, "bold"),
                 bg=COLOR_BG, fg=COLOR_SUBTEXT).pack(pady=(12, 2))

        tk.Label(ventana,
                 text="Esta aplicación carga datos abiertos de equipos selectivos\n"
                      "deportivos del gobierno, permite filtrarlos por nivel, disciplina\n"
                      "y tipo de equipo, genera gráficas dinámicas e interactivas,\n"
                      "y exporta reportes en formato Excel.",
                 font=FONT_SMALL, bg=COLOR_BG, fg=COLOR_TEXT,
                 justify="center").pack()

        tk.Label(ventana,
                 text="Librerías utilizadas:",
                 font=("Segoe UI", 10, "bold"),
                 bg=COLOR_BG, fg=COLOR_SUBTEXT).pack(pady=(14, 4))

        frame_libs = tk.Frame(ventana, bg=COLOR_PANEL, bd=0, relief="flat")
        frame_libs.pack(padx=30, fill="x")

        tk.Label(frame_libs, text=f"{'Librería':<15}{'Versión':<20}Función",
                 font=("Courier", 9, "bold"), bg=COLOR_PANEL, fg=COLOR_HIGHLIGHT,
                 anchor="w").pack(fill="x", padx=10, pady=(6,2))

        for nombre, funcion, version in libs:
            tk.Label(frame_libs,
                     text=f"{nombre:<15}{version:<20}{funcion}",
                     font=("Courier", 9), bg=COLOR_PANEL, fg=COLOR_TEXT,
                     anchor="w").pack(fill="x", padx=10)

        tk.Label(frame_libs, text="", bg=COLOR_PANEL).pack(pady=4)

        ttk.Button(ventana, text="Cerrar", style="Accent.TButton",
                   command=ventana.destroy).pack(pady=18)

    # ── Salir ─────────────────────────────────
    def _salir(self):
        if messagebox.askyesno("Salir", "¿Estás seguro de que deseas salir de la aplicación?"):
            self.quit()
            self.destroy()


# ─────────────────────────────────────────────
# PUNTO DE ENTRADA
# ─────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()
