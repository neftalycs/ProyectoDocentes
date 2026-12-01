import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import os
import sys
import unicodedata
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from fpdf import FPDF
from PIL import Image, ImageTk

DB_NAME = "evaluacion_docente.db"

VERDE_UAEMEX = "#1E5631"
VERDE_OSCURO = "#133A20"
ORO_UAEMEX = "#C59B27"
ORO_CLARO = "#F9F4E8"
FONDO_GRIS = "#F4F6F5"

def ruta_recurso(relativa):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relativa)

def normalizar_texto(texto):
    """Elimina acentos, espacios extra y pasa a minúsculas para comparar sin errores."""
    if not texto:
        return ""
    txt = str(texto).strip().lower()
    txt = "".join(c for c in unicodedata.normalize("NFD", txt) if unicodedata.category(c) != "Mn")
    return txt

# ==============================================================================
# 1. BASE DE DATOS PORTABLE (SQLITE)
# ==============================================================================
def init_db():
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    
    c.execute('''
        CREATE TABLE IF NOT EXISTS docentes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT UNIQUE NOT NULL,
            correo TEXT DEFAULT '',
            reuniones_teams INTEGER DEFAULT 15,
            clases_apreciacion REAL DEFAULT 9.0,
            planeacion_estado TEXT DEFAULT 'A tiempo',
            examenes_estado TEXT DEFAULT 'A tiempo',
            calificaciones_estado TEXT DEFAULT 'A tiempo',
            actas_estado TEXT DEFAULT 'A tiempo',
            capacitacion INTEGER DEFAULT 10,
            subdireccion_estado TEXT DEFAULT 'A tiempo',
            faltas_alumnos INTEGER DEFAULT 0,
            diplomado INTEGER DEFAULT 0,
            acreditacion INTEGER DEFAULT 0,
            eventos_acad INTEGER DEFAULT 0,
            tutoria INTEGER DEFAULT 0,
            titulacion INTEGER DEFAULT 0,
            uci INTEGER DEFAULT 0,
            total_obligatoria REAL DEFAULT 0,
            total_especial REAL DEFAULT 0,
            puntaje_final REAL DEFAULT 0,
            nivel TEXT DEFAULT 'No cumple',
            evidencias_drive TEXT DEFAULT ''
        )
    ''')
    
    c.execute('''
        CREATE TABLE IF NOT EXISTS config_fechas (
            rubro TEXT PRIMARY KEY,
            fecha_limite TEXT NOT NULL
        )
    ''')
    
    fechas_default = [
        ("Planeacion", "2026-11-15 23:59"),
        ("Examenes Multiversion", "2026-11-20 23:59"),
        ("Calificaciones", "2026-11-25 23:59"),
        ("Actas", "2026-11-28 23:59"),
        ("Subdireccion", "2026-11-30 23:59")
    ]
    c.executemany("INSERT OR IGNORE INTO config_fechas (rubro, fecha_limite) VALUES (?, ?)", fechas_default)
    
    c.execute('''
        CREATE TABLE IF NOT EXISTS entregas_registradas (
            correo_docente TEXT,
            actividad TEXT,
            fecha_entrega TEXT,
            PRIMARY KEY (correo_docente, actividad)
        )
    ''')
    
    conn.commit()
    conn.close()

# ==============================================================================
# 2. MOTOR DE REGLAS DE NEGOCIO
# ==============================================================================
def evaluar_rubro_tiempo(estado, puntos_max):
    if estado == "A tiempo":
        return puntos_max
    elif estado == "Destiempo":
        return puntos_max * 0.5
    else:
        return 0.0

def calcular_calificacion(datos):
    pts_reuniones = 15.0 if datos['reuniones_teams'] else 0.0
    aprec = float(datos['clases_apreciacion'])
    pts_clases = 2.0 if aprec < 8.0 else 15.0
    
    pts_plan = evaluar_rubro_tiempo(datos['planeacion_estado'], 15.0)
    pts_exam = evaluar_rubro_tiempo(datos['examenes_estado'], 15.0)
    pts_calif = evaluar_rubro_tiempo(datos['calificaciones_estado'], 15.0)
    pts_actas = evaluar_rubro_tiempo(datos['actas_estado'], 10.0)
    pts_capac = 10.0 if datos['capacitacion'] else 0.0
    pts_subdir = evaluar_rubro_tiempo(datos['subdireccion_estado'], 5.0)
    
    subtotal_oblig = (pts_reuniones + pts_clases + pts_plan + pts_exam + 
                      pts_calif + pts_actas + pts_capac + pts_subdir)
    
    faltas = int(datos['faltas_alumnos'])
    penalizacion_faltas = (faltas - 2) * 5.0 if faltas >= 3 else 0.0
    total_obligatoria = max(0.0, subtotal_oblig - penalizacion_faltas)
    
    total_especial = 0.0
    if datos['diplomado']: total_especial += 10.0
    if datos['acreditacion']: total_especial += 8.0
    if datos['eventos_acad']: total_especial += 7.0
    if datos['tutoria']: total_especial += 5.0
    if datos['titulacion']: total_especial += 5.0
    if datos['uci']: total_especial += 5.0
    
    puntaje_final = total_obligatoria + total_especial
    
    if puntaje_final > 130:
        nivel = "Nivel 1: Excelente (131-140)"
    elif 100 < puntaje_final <= 130:
        nivel = "Nivel 2: Da más (101-130)"
    elif puntaje_final == 100:
        nivel = "Nivel 3: Básico (100)"
    else:
        nivel = "Nivel 4: No cumple (<100)"
        
    return total_obligatoria, total_especial, puntaje_final, nivel

# ==============================================================================
# 3. INTERFAZ GRÁFICA INSTITUCIONAL UAEMÉX
# ==============================================================================
class AppSeguimientoDocente:
    def __init__(self, root):
        self.root = root
        self.root.title("UAEMéx - Sistema de Seguimiento y Evaluación Docente (Microsoft 365)")
        self.root.geometry("1280x760")
        self.root.configure(bg=FONDO_GRIS)
        self.logo_tk = None
        
        self.configurar_estilos()
        self.crear_encabezado()
        self.crear_cuerpo()
        self.cargar_fechas_limite()
        self.cargar_ranking()

    def configurar_estilos(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TFrame", background=FONDO_GRIS)
        style.configure("TLabelframe", background="#FFFFFF", foreground=VERDE_UAEMEX, font=("Segoe UI", 10, "bold"))
        style.configure("TLabelframe.Label", background="#FFFFFF", foreground=VERDE_UAEMEX)
        style.configure("TLabel", background="#FFFFFF", font=("Segoe UI", 9))
        style.configure("TCheckbutton", background="#FFFFFF", font=("Segoe UI", 9))
        style.configure("Treeview.Heading", background=VERDE_UAEMEX, foreground="white", font=("Segoe UI", 9, "bold"))
        style.map("Treeview.Heading", background=[("active", VERDE_OSCURO)])
        style.configure("Treeview", rowheight=27, font=("Segoe UI", 9), fieldbackground="#FFFFFF")
        style.map("Treeview", background=[("selected", ORO_UAEMEX)], foreground=[("selected", "#000000")])

    def crear_encabezado(self):
        header = tk.Frame(self.root, bg=VERDE_UAEMEX, height=75)
        header.pack(fill="x")
        header.pack_propagate(False)
        
        gold_bar = tk.Frame(self.root, bg=ORO_UAEMEX, height=5)
        gold_bar.pack(fill="x")
        
        ruta_logo = ruta_recurso("escudo_uaemex.png")
        if os.path.exists(ruta_logo):
            try:
                img = Image.open(ruta_logo).resize((56, 60), Image.Resampling.LANCZOS)
                self.logo_tk = ImageTk.PhotoImage(img)
                tk.Label(header, image=self.logo_tk, bg=VERDE_UAEMEX).pack(side="left", padx=(20, 12), pady=5)
            except Exception:
                pass
        
        text_frame = tk.Frame(header, bg=VERDE_UAEMEX)
        text_frame.pack(side="left", fill="y", pady=10)
        tk.Label(text_frame, text="UNIVERSIDAD AUTÓNOMA DEL ESTADO DE MÉXICO", bg=VERDE_UAEMEX, fg=ORO_UAEMEX, font=("Segoe UI", 10, "bold")).pack(anchor="w")
        tk.Label(text_frame, text="SISTEMA DE SEGUIMIENTO Y EVALUACIÓN DOCENTE (INTEGRACIÓN MICROSOFT FORMS / QR)", bg=VERDE_UAEMEX, fg="#FFFFFF", font=("Segoe UI", 12, "bold")).pack(anchor="w")

    def crear_cuerpo(self):
        main_frame = ttk.Frame(self.root)
        main_frame.pack(fill="both", expand=True, padx=12, pady=10)
        
        # --- PANEL IZQUIERDO ---
        left_frame = ttk.LabelFrame(main_frame, text=" 1. Evaluación Docente y Fechas Límite ", padding=10)
        left_frame.pack(side="left", fill="y", padx=(0, 10))
        
        ttk.Label(left_frame, text="Nombre del Profesor:").grid(row=0, column=0, sticky="w", pady=2)
        self.ent_nombre = ttk.Entry(left_frame, width=28)
        self.ent_nombre.grid(row=0, column=1, columnspan=2, pady=2, sticky="ew")
        
        ttk.Label(left_frame, text="Correo Institucional:").grid(row=1, column=0, sticky="w", pady=2)
        self.ent_correo = ttk.Entry(left_frame, width=28)
        self.ent_correo.grid(row=1, column=1, columnspan=2, pady=2, sticky="ew")
        
        ttk.Label(left_frame, text="RUBRO OBLIGATORIO", foreground=VERDE_UAEMEX, font=("Segoe UI", 8, "bold")).grid(row=2, column=0, sticky="w", pady=(8,2))
        ttk.Label(left_frame, text="ESTADO", foreground=VERDE_UAEMEX, font=("Segoe UI", 8, "bold")).grid(row=2, column=1, sticky="w", pady=(8,2))
        ttk.Label(left_frame, text="FECHA LÍMITE (AAAA-MM-DD HH:MM)", foreground="#8B1E1E", font=("Segoe UI", 8, "bold")).grid(row=2, column=2, sticky="w", pady=(8,2))
        
        self.var_reuniones = tk.IntVar(value=1)
        ttk.Checkbutton(left_frame, text="Asistencia reuniones (QR) y Teams (15 pts)", variable=self.var_reuniones).grid(row=3, column=0, columnspan=3, sticky="w")
        
        ttk.Label(left_frame, text="Apreciación Estudiantil [<8 = 2 pts]:").grid(row=4, column=0, sticky="w", pady=2)
        self.ent_apreciacion = ttk.Entry(left_frame, width=10)
        self.ent_apreciacion.insert(0, "9.0")
        self.ent_apreciacion.grid(row=4, column=1, sticky="w", pady=2)
        
        opciones_tiempo = ["A tiempo", "Destiempo", "Incumplimiento"]
        
        ttk.Label(left_frame, text="Planeación (15 pts):").grid(row=5, column=0, sticky="w", pady=2)
        self.cb_planeacion = ttk.Combobox(left_frame, values=opciones_tiempo, state="readonly", width=13)
        self.cb_planeacion.set("A tiempo")
        self.cb_planeacion.grid(row=5, column=1, sticky="w", padx=(0,5))
        self.ent_f_plan = ttk.Entry(left_frame, width=18)
        self.ent_f_plan.grid(row=5, column=2, sticky="w")
        
        ttk.Label(left_frame, text="Exámenes Multiversión (15 pts):").grid(row=6, column=0, sticky="w", pady=2)
        self.cb_examenes = ttk.Combobox(left_frame, values=opciones_tiempo, state="readonly", width=13)
        self.cb_examenes.set("A tiempo")
        self.cb_examenes.grid(row=6, column=1, sticky="w", padx=(0,5))
        self.ent_f_exam = ttk.Entry(left_frame, width=18)
        self.ent_f_exam.grid(row=6, column=2, sticky="w")
        
        ttk.Label(left_frame, text="Calificaciones (15 pts):").grid(row=7, column=0, sticky="w", pady=2)
        self.cb_calif = ttk.Combobox(left_frame, values=opciones_tiempo, state="readonly", width=13)
        self.cb_calif.set("A tiempo")
        self.cb_calif.grid(row=7, column=1, sticky="w", padx=(0,5))
        self.ent_f_calif = ttk.Entry(left_frame, width=18)
        self.ent_f_calif.grid(row=7, column=2, sticky="w")
        
        ttk.Label(left_frame, text="Firma de Actas (10 pts):").grid(row=8, column=0, sticky="w", pady=2)
        self.cb_actas = ttk.Combobox(left_frame, values=opciones_tiempo, state="readonly", width=13)
        self.cb_actas.set("A tiempo")
        self.cb_actas.grid(row=8, column=1, sticky="w", padx=(0,5))
        self.ent_f_actas = ttk.Entry(left_frame, width=18)
        self.ent_f_actas.grid(row=8, column=2, sticky="w")
        
        ttk.Label(left_frame, text="Solicitudes Subdirección (5 pts):").grid(row=9, column=0, sticky="w", pady=2)
        self.cb_subdir = ttk.Combobox(left_frame, values=opciones_tiempo, state="readonly", width=13)
        self.cb_subdir.set("A tiempo")
        self.cb_subdir.grid(row=9, column=1, sticky="w", padx=(0,5))
        self.ent_f_subdir = ttk.Entry(left_frame, width=18)
        self.ent_f_subdir.grid(row=9, column=2, sticky="w")
        
        tk.Button(left_frame, text="📅 Establecer / Guardar Fechas Límite", bg=ORO_UAEMEX, fg="#1A1A1A", font=("Segoe UI", 8, "bold"), padx=8, pady=3, bd=0, cursor="hand2", command=self.guardar_fechas_limite).grid(row=10, column=1, columnspan=2, sticky="e", pady=(4,6))
        
        self.var_capac = tk.IntVar(value=1)
        ttk.Checkbutton(left_frame, text="Capacitación Docente acreditada (10 pts)", variable=self.var_capac).grid(row=11, column=0, columnspan=2, sticky="w")
        
        ttk.Label(left_frame, text="Faltas alumnos (>=3 resta 5 pts c/u):").grid(row=12, column=0, sticky="w", pady=2)
        self.spn_faltas = tk.Spinbox(left_frame, from_=0, to=20, width=6)
        self.spn_faltas.grid(row=12, column=1, sticky="w", pady=2)
        
        ttk.Label(left_frame, text="--- CARGA ESPECIAL / EXTRA (Hasta +40 pts) ---", foreground="#9A7209", font=("Segoe UI", 9, "bold")).grid(row=13, column=0, columnspan=3, pady=(8,4))
        
        self.var_diplomado = tk.IntVar()
        ttk.Checkbutton(left_frame, text="[Coord.] Organización y desarrollo de diplomado (+10 pts)", variable=self.var_diplomado).grid(row=14, column=0, columnspan=3, sticky="w")
        
        self.var_acreditacion = tk.IntVar()
        ttk.Checkbutton(left_frame, text="[Coord.] Atención categoría de acreditación (+8 pts)", variable=self.var_acreditacion).grid(row=15, column=0, columnspan=3, sticky="w")
        
        self.var_tutoria = tk.IntVar()
        ttk.Checkbutton(left_frame, text="[Coord.] Tutoría académica (+5 pts)", variable=self.var_tutoria).grid(row=16, column=0, columnspan=3, sticky="w")
        
        self.var_eventos = tk.IntVar()
        ttk.Checkbutton(left_frame, text="Organización/part. eventos académicos (+7 pts)", variable=self.var_eventos).grid(row=17, column=0, columnspan=3, sticky="w")
        
        self.var_titulacion = tk.IntVar()
        ttk.Checkbutton(left_frame, text="Participación en procesos de Titulación (+5 pts)", variable=self.var_titulacion).grid(row=18, column=0, columnspan=3, sticky="w")
        
        self.var_uci = tk.IntVar()
        ttk.Checkbutton(left_frame, text="Impartición de UCI (+5 pts)", variable=self.var_uci).grid(row=19, column=0, columnspan=3, sticky="w")
        
        # --- BOTONES DE ACCIÓN (INCLUYE ELIMINAR DOCENTE) ---
        btn_frame = tk.Frame(left_frame, bg="#FFFFFF")
        btn_frame.grid(row=20, column=0, columnspan=3, pady=10)
        
        tk.Button(btn_frame, text="Guardar Docente", bg=VERDE_UAEMEX, fg="white", font=("Segoe UI", 9, "bold"), padx=10, pady=5, bd=0, cursor="hand2", command=self.guardar_docente).pack(side="left", padx=4)
        tk.Button(btn_frame, text="🗑️ Eliminar Docente", bg="#B02A37", fg="white", font=("Segoe UI", 9, "bold"), padx=10, pady=5, bd=0, cursor="hand2", command=self.eliminar_docente).pack(side="left", padx=4)
        tk.Button(btn_frame, text="Limpiar", bg="#6C757D", fg="white", font=("Segoe UI", 9), padx=10, pady=5, bd=0, cursor="hand2", command=self.limpiar_formulario).pack(side="left", padx=4)

        # --- PANEL DERECHO ---
        right_frame = ttk.LabelFrame(main_frame, text=" 2. Lista Jerarquizada, Sincronización Microsoft Forms (Outlook) y QR ", padding=10)
        right_frame.pack(side="right", fill="both", expand=True)
        
        tools_frame = tk.Frame(right_frame, bg="#FFFFFF")
        tools_frame.pack(fill="x", pady=(0, 8))
        
        tk.Button(tools_frame, text="📥 Importar Microsoft Forms (.xlsx)", bg=VERDE_UAEMEX, fg="white", font=("Segoe UI", 9, "bold"), padx=8, pady=5, bd=0, cursor="hand2", command=self.importar_ms_forms).pack(side="left", padx=2)
        tk.Button(tools_frame, text="📱 Importar Asistencia QR (.xlsx)", bg="#0F5132", fg="white", font=("Segoe UI", 9, "bold"), padx=8, pady=5, bd=0, cursor="hand2", command=self.importar_asistencia_qr).pack(side="left", padx=2)
        tk.Button(tools_frame, text="📄 Plantillas Prueba", bg=ORO_UAEMEX, fg="#1A1A1A", font=("Segoe UI", 8, "bold"), padx=6, pady=5, bd=0, cursor="hand2", command=self.generar_plantillas_ms).pack(side="left", padx=2)
        
        tk.Button(tools_frame, text="📊 Excel", bg=VERDE_OSCURO, fg="white", font=("Segoe UI", 9), padx=8, pady=5, bd=0, cursor="hand2", command=self.exportar_excel).pack(side="right", padx=2)
        tk.Button(tools_frame, text="📕 PDF", bg="#8B1E1E", fg="white", font=("Segoe UI", 9), padx=8, pady=5, bd=0, cursor="hand2", command=self.exportar_pdf).pack(side="right", padx=2)

        cols = ("Turno", "Profesor", "Correo Institucional", "Oblig.", "Esp.", "Total", "Nivel Asignado", "Estado Entregas")
        self.tree = ttk.Treeview(right_frame, columns=cols, show="headings")
        
        self.tree.tag_configure("par", background="#FFFFFF")
        self.tree.tag_configure("impar", background=ORO_CLARO)
        
        anchos = [45, 165, 160, 55, 50, 55, 160, 140]
        for col, ancho in zip(cols, anchos):
            self.tree.heading(col, text=col)
            self.tree.column(col, width=ancho, anchor="center" if col not in ("Profesor", "Correo Institucional") else "w")
            
        self.tree.pack(fill="both", expand=True)
        self.tree.bind("<Double-1>", self.cargar_docente_seleccionado)
        
        lbl_nota = ttk.Label(right_frame, text="* Doble clic para editar o selecciona un docente y pulsa 'Eliminar Docente'. Bloquea duplicados y correos no institucionales.", foreground="#555555")
        lbl_nota.pack(anchor="w", pady=(5,0))

    # ==========================================================================
    # 4. GESTIÓN DE FECHAS LÍMITE
    # ==========================================================================
    def cargar_fechas_limite(self):
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute("SELECT rubro, fecha_limite FROM config_fechas")
        fechas = dict(c.fetchall())
        conn.close()
        
        self.ent_f_plan.delete(0, tk.END); self.ent_f_plan.insert(0, fechas.get("Planeacion", "2026-11-15 23:59"))
        self.ent_f_exam.delete(0, tk.END); self.ent_f_exam.insert(0, fechas.get("Examenes Multiversion", "2026-11-20 23:59"))
        self.ent_f_calif.delete(0, tk.END); self.ent_f_calif.insert(0, fechas.get("Calificaciones", "2026-11-25 23:59"))
        self.ent_f_actas.delete(0, tk.END); self.ent_f_actas.insert(0, fechas.get("Actas", "2026-11-28 23:59"))
        self.ent_f_subdir.delete(0, tk.END); self.ent_f_subdir.insert(0, fechas.get("Subdireccion", "2026-11-30 23:59"))

    def guardar_fechas_limite(self):
        nuevas = [
            ("Planeacion", self.ent_f_plan.get().strip()),
            ("Examenes Multiversion", self.ent_f_exam.get().strip()),
            ("Calificaciones", self.ent_f_calif.get().strip()),
            ("Actas", self.ent_f_actas.get().strip()),
            ("Subdireccion", self.ent_f_subdir.get().strip())
        ]
        try:
            for _, f_str in nuevas:
                datetime.strptime(f_str, "%Y-%m-%d %H:%M")
        except ValueError:
            messagebox.showerror("Formato incorrecto", "Use el formato exacto: AAAA-MM-DD HH:MM\nEjemplo: 2026-11-25 23:59")
            return
            
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.executemany("UPDATE config_fechas SET fecha_limite = ? WHERE rubro = ?", [(f, r) for r, f in nuevas])
        conn.commit()
        conn.close()
        messagebox.showinfo("Fechas Actualizadas", "Las fechas límite oficiales se guardaron en el sistema.")

    # ==========================================================================
    # 5. GUARDAR, EDITAR Y ELIMINAR DOCENTES
    # ==========================================================================
    def guardar_docente(self):
        nombre = self.ent_nombre.get().strip()
        correo = self.ent_correo.get().strip().lower()
        if not nombre:
            messagebox.showwarning("Campo requerido", "Ingrese el nombre completo del profesor.")
            return
            
        try:
            aprec = float(self.ent_apreciacion.get())
            faltas = int(self.spn_faltas.get())
        except ValueError:
            messagebox.showerror("Error", "Verifique que apreciación y faltas sean números válidos.")
            return

        datos = {
            'reuniones_teams': self.var_reuniones.get(),
            'clases_apreciacion': aprec,
            'planeacion_estado': self.cb_planeacion.get(),
            'examenes_estado': self.cb_examenes.get(),
            'calificaciones_estado': self.cb_calif.get(),
            'actas_estado': self.cb_actas.get(),
            'capacitacion': self.var_capac.get(),
            'subdireccion_estado': self.cb_subdir.get(),
            'faltas_alumnos': faltas,
            'diplomado': self.var_diplomado.get(),
            'acreditacion': self.var_acreditacion.get(),
            'eventos_acad': self.var_eventos.get(),
            'tutoria': self.var_tutoria.get(),
            'titulacion': self.var_titulacion.get(),
            'uci': self.var_uci.get()
        }
        
        t_oblig, t_esp, p_final, nivel = calcular_calificacion(datos)
        
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute('''
            INSERT INTO docentes (
                nombre, correo, reuniones_teams, clases_apreciacion, planeacion_estado,
                examenes_estado, calificaciones_estado, actas_estado, capacitacion,
                subdireccion_estado, faltas_alumnos, diplomado, acreditacion,
                eventos_acad, tutoria, titulacion, uci, total_obligatoria,
                total_especial, puntaje_final, nivel
            ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            ON CONFLICT(nombre) DO UPDATE SET
                correo=excluded.correo,
                reuniones_teams=excluded.reuniones_teams,
                clases_apreciacion=excluded.clases_apreciacion,
                planeacion_estado=excluded.planeacion_estado,
                examenes_estado=excluded.examenes_estado,
                calificaciones_estado=excluded.calificaciones_estado,
                actas_estado=excluded.actas_estado,
                capacitacion=excluded.capacitacion,
                subdireccion_estado=excluded.subdireccion_estado,
                faltas_alumnos=excluded.faltas_alumnos,
                diplomado=excluded.diplomado,
                acreditacion=excluded.acreditacion,
                eventos_acad=excluded.eventos_acad,
                tutoria=excluded.tutoria,
                titulacion=excluded.titulacion,
                uci=excluded.uci,
                total_obligatoria=excluded.total_obligatoria,
                total_especial=excluded.total_especial,
                puntaje_final=excluded.puntaje_final,
                nivel=excluded.nivel
        ''', (
            nombre, correo, datos['reuniones_teams'], datos['clases_apreciacion'], datos['planeacion_estado'],
            datos['examenes_estado'], datos['calificaciones_estado'], datos['actas_estado'], datos['capacitacion'],
            datos['subdireccion_estado'], datos['faltas_alumnos'], datos['diplomado'], datos['acreditacion'],
            datos['eventos_acad'], datos['tutoria'], datos['titulacion'], datos['uci'],
            t_oblig, t_esp, p_final, nivel
        ))
        conn.commit()
        conn.close()
        
        self.cargar_ranking()
        messagebox.showinfo("Guardado", f"Docente: {nombre}\nPuntaje Total: {p_final} pts\nClasificación: {nivel}")

    def eliminar_docente(self):
        seleccion = self.tree.selection()
        nombre_objetivo = ""
        
        if seleccion:
            nombre_objetivo = self.tree.item(seleccion[0])['values'][1]
        elif self.ent_nombre.get().strip():
            nombre_objetivo = self.ent_nombre.get().strip()
            
        if not nombre_objetivo:
            messagebox.showwarning("Selección requerida", "Selecciona un profesor de la tabla (o escribe su nombre) para poder eliminarlo.")
            return
            
        confirmar = messagebox.askyesno(
            "Confirmar Eliminación",
            f"¿Estás seguro de eliminar permanentemente al docente:\n\n{nombre_objetivo}?\n\nEsto también liberará su registro de entregas en Forms."
        )
        if not confirmar:
            return
            
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute("SELECT correo FROM docentes WHERE nombre = ?", (nombre_objetivo,))
        fila = c.fetchone()
        
        if fila:
            correo = fila[0]
            if correo:
                c.execute("DELETE FROM entregas_registradas WHERE correo_docente = ?", (correo,))
            c.execute("DELETE FROM docentes WHERE nombre = ?", (nombre_objetivo,))
            conn.commit()
            conn.close()
            self.limpiar_formulario()
            self.cargar_ranking()
            messagebox.showinfo("Docente Eliminado", f"El registro de '{nombre_objetivo}' fue eliminado correctamente.")
        else:
            conn.close()
            messagebox.showerror("No encontrado", f"No se encontró ningún docente llamado '{nombre_objetivo}'.")

    def cargar_ranking(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
            
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute('''
            SELECT nombre, correo, total_obligatoria, total_especial, puntaje_final, nivel, evidencias_drive 
            FROM docentes 
            ORDER BY puntaje_final DESC, total_especial DESC, nombre ASC
        ''')
        filas = c.fetchall()
        conn.close()
        
        for idx, fila in enumerate(filas, start=1):
            tag = "par" if idx % 2 == 0 else "impar"
            self.tree.insert("", "end", values=(f"#{idx}", fila[0], fila[1], f"{fila[2]:.1f}", f"+{fila[3]:.1f}", f"{fila[4]:.1f}", fila[5], fila[6]), tags=(tag,))

    def cargar_docente_seleccionado(self, event):
        seleccion = self.tree.selection()
        if not seleccion:
            return
        nombre_docente = self.tree.item(seleccion[0])['values'][1]
        
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute("SELECT * FROM docentes WHERE nombre = ?", (nombre_docente,))
        d = c.fetchone()
        conn.close()
        
        if d:
            self.ent_nombre.delete(0, tk.END); self.ent_nombre.insert(0, d[1])
            self.ent_correo.delete(0, tk.END); self.ent_correo.insert(0, d[2])
            self.var_reuniones.set(d[3])
            self.ent_apreciacion.delete(0, tk.END); self.ent_apreciacion.insert(0, str(d[4]))
            self.cb_planeacion.set(d[5])
            self.cb_examenes.set(d[6])
            self.cb_calif.set(d[7])
            self.cb_actas.set(d[8])
            self.var_capac.set(d[9])
            self.cb_subdir.set(d[10])
            self.spn_faltas.delete(0, tk.END); self.spn_faltas.insert(0, str(d[11]))
            self.var_diplomado.set(d[12])
            self.var_acreditacion.set(d[13])
            self.var_eventos.set(d[14])
            self.var_tutoria.set(d[15])
            self.var_titulacion.set(d[16])
            self.var_uci.set(d[17])

    def limpiar_formulario(self):
        self.ent_nombre.delete(0, tk.END)
        self.ent_correo.delete(0, tk.END)
        self.var_reuniones.set(1)
        self.ent_apreciacion.delete(0, tk.END); self.ent_apreciacion.insert(0, "9.0")
        self.cb_planeacion.set("A tiempo")
        self.cb_examenes.set("A tiempo")
        self.cb_calif.set("A tiempo")
        self.cb_actas.set("A tiempo")
        self.cb_subdir.set("A tiempo")
        self.var_capac.set(1)
        self.spn_faltas.delete(0, tk.END); self.spn_faltas.insert(0, "0")
        self.var_diplomado.set(0)
        self.var_acreditacion.set(0)
        self.var_eventos.set(0)
        self.var_tutoria.set(0)
        self.var_titulacion.set(0)
        self.var_uci.set(0)

    # ==========================================================================
    # 6. IMPORTADOR INTELIGENTE MICROSOFT FORMS (TOLERANTE A COLUMNAS EXTRA)
    # ==========================================================================
    def buscar_columna(self, headers_norm, palabras_clave):
        """Busca dinámicamente el índice de la columna aunque Forms genere campos extra."""
        for idx, h in enumerate(headers_norm):
            for clave in palabras_clave:
                if clave in h:
                    return idx
        return -1

    def mapear_actividad(self, valor_celda):
        """Normaliza acentos y variaciones de texto en la respuesta de actividad."""
        txt = normalizar_texto(valor_celda)
        if "planeacion" in txt:
            return "Planeacion"
        elif "examen" in txt or "multiversion" in txt:
            return "Examenes Multiversion"
        elif "calificacion" in txt:
            return "Calificaciones"
        elif "acta" in txt:
            return "Actas"
        elif "subdireccion" in txt:
            return "Subdireccion"
        elif "evento" in txt:
            return "Eventos"
        elif "titulacion" in txt:
            return "Titulacion"
        elif "uci" in txt:
            return "UCI"
        return ""

    def parsear_fecha_ms(self, valor):
        if isinstance(valor, datetime):
            return valor
        txt = str(valor).strip()[:19]
        for fmt in ("%Y-%m-%d %H:%M:%S", "%d/%m/%Y %H:%M:%S", "%m/%d/%Y %H:%M:%S", "%Y-%m-%d %H:%M", "%d/%m/%Y %H:%M"):
            try:
                return datetime.strptime(txt, fmt)
            except ValueError:
                continue
        return datetime.now()

    def importar_ms_forms(self):
        ruta = filedialog.askopenfilename(title="Seleccionar Excel exportado de Microsoft Forms", filetypes=[("Excel", "*.xlsx")])
        if not ruta:
            return
            
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            ws = wb.active
            filas = list(ws.iter_rows(values_only=True))
            if len(filas) < 2:
                messagebox.showwarning("Archivo vacío", "El archivo Excel no contiene respuestas.")
                return
                
            headers_norm = [normalizar_texto(h) for h in filas[0]]
            
            # Detección flexible de columnas (ignora ID, Hora inicio, enlaces de archivo, etc.)
            idx_ts = self.buscar_columna(headers_norm, ["hora de finalizacion", "completion time", "marca temporal"])
            idx_correo = self.buscar_columna(headers_norm, ["correo electronico", "email", "correo"])
            idx_nom = self.buscar_columna(headers_norm, ["nombre", "name"])
            idx_act = self.buscar_columna(headers_norm, ["actividad", "rubro", "entrega"])
            
            if -1 in (idx_ts, idx_correo, idx_nom, idx_act):
                messagebox.showerror(
                    "Columnas no identificadas",
                    "No se encontraron todas las columnas necesarias.\n"
                    f"Encabezados detectados: {list(filas[0])}\n\n"
                    "Asegúrate de que el formulario tenga las preguntas 'Actividad' y 'Registrar nombre' activado."
                )
                return
            
            conn = sqlite3.connect(DB_NAME)
            c = conn.cursor()
            c.execute("SELECT rubro, fecha_limite FROM config_fechas")
            fechas_lim = dict(c.fetchall())
            
            procesados = 0
            duplicados_bloqueados = 0
            correos_rechazados = 0
            actividades_ignoradas = 0
            
            for row in filas[1:]:
                if len(row) <= max(idx_ts, idx_correo, idx_nom, idx_act):
                    continue
                if not row[idx_correo]:
                    continue
                    
                correo = str(row[idx_correo]).strip().lower()
                nombre = str(row[idx_nom]).strip() if row[idx_nom] else correo.split("@")[0]
                actividad = self.mapear_actividad(row[idx_act])
                f_entrega = self.parsear_fecha_ms(row[idx_ts])
                
                # 1. Validar dominio institucional UAEMéx
                if not (correo.endswith("@uaemex.mx") or correo.endswith("@profesor.uaemex.mx")):
                    correos_rechazados += 1
                    continue
                
                # 2. Ignorar si eligieron algo que no corresponde o está vacío
                if not actividad:
                    actividades_ignoradas += 1
                    continue
                
                # 3. Validar anti-duplicidad
                c.execute("SELECT 1 FROM entregas_registradas WHERE correo_docente = ? AND actividad = ?", (correo, actividad))
                if c.fetchone():
                    duplicados_bloqueados += 1
                    continue
                
                c.execute("INSERT INTO entregas_registradas VALUES (?, ?, ?)", (correo, actividad, f_entrega.strftime("%Y-%m-%d %H:%M:%S")))
                c.execute("INSERT OR IGNORE INTO docentes (nombre, correo) VALUES (?, ?)", (nombre, correo))
                c.execute("UPDATE docentes SET correo = ? WHERE nombre = ?", (correo, nombre))
                
                limite_str = fechas_lim.get(actividad, "2099-12-31 23:59")
                f_limite = datetime.strptime(limite_str, "%Y-%m-%d %H:%M")
                estado_tiempo = "A tiempo" if f_entrega <= f_limite else "Destiempo"
                
                if actividad == "Planeacion":
                    c.execute("UPDATE docentes SET planeacion_estado = ?, evidencias_drive = ? WHERE nombre = ?", (estado_tiempo, f"Plan: {estado_tiempo}", nombre))
                elif actividad == "Examenes Multiversion":
                    c.execute("UPDATE docentes SET examenes_estado = ?, evidencias_drive = ? WHERE nombre = ?", (estado_tiempo, f"Exam: {estado_tiempo}", nombre))
                elif actividad == "Calificaciones":
                    c.execute("UPDATE docentes SET calificaciones_estado = ?, evidencias_drive = ? WHERE nombre = ?", (estado_tiempo, f"Calif: {estado_tiempo}", nombre))
                elif actividad == "Actas":
                    c.execute("UPDATE docentes SET actas_estado = ? WHERE nombre = ?", (estado_tiempo, nombre))
                elif actividad == "Subdireccion":
                    c.execute("UPDATE docentes SET subdireccion_estado = ? WHERE nombre = ?", (estado_tiempo, nombre))
                elif actividad == "Eventos":
                    c.execute("UPDATE docentes SET eventos_acad = 1 WHERE nombre = ?", (nombre,))
                elif actividad == "Titulacion":
                    c.execute("UPDATE docentes SET titulacion = 1 WHERE nombre = ?", (nombre,))
                elif actividad == "UCI":
                    c.execute("UPDATE docentes SET uci = 1 WHERE nombre = ?", (nombre,))
                
                # Recalcular puntaje
                c.execute("SELECT * FROM docentes WHERE nombre = ?", (nombre,))
                d = c.fetchone()
                datos_dict = {
                    'reuniones_teams': d[3], 'clases_apreciacion': d[4], 'planeacion_estado': d[5],
                    'examenes_estado': d[6], 'calificaciones_estado': d[7], 'actas_estado': d[8],
                    'capacitacion': d[9], 'subdireccion_estado': d[10], 'faltas_alumnos': d[11],
                    'diplomado': d[12], 'acreditacion': d[13], 'eventos_acad': d[14],
                    'tutoria': d[15], 'titulacion': d[16], 'uci': d[17]
                }
                t_oblig, t_esp, p_final, nivel = calcular_calificacion(datos_dict)
                c.execute("UPDATE docentes SET total_obligatoria=?, total_especial=?, puntaje_final=?, nivel=? WHERE nombre=?", (t_oblig, t_esp, p_final, nivel, nombre))
                procesados += 1
                
            conn.commit()
            conn.close()
            self.cargar_ranking()
            messagebox.showinfo(
                "Importación Microsoft Forms Completada",
                f"• Registros válidos procesados: {procesados}\n"
                f"• Archivos duplicados bloqueados: {duplicados_bloqueados}\n"
                f"• Correos no institucionales rechazados: {correos_rechazados}\n"
                f"• Filas sin actividad válida ignoradas: {actividades_ignoradas}"
            )
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo procesar el archivo:\n{e}")

    # ==========================================================================
    # 7. IMPORTADOR DE ASISTENCIA A REUNIONES VÍA CÓDIGO QR
    # ==========================================================================
    def importar_asistencia_qr(self):
        ruta = filedialog.askopenfilename(title="Seleccionar Excel de Asistencias QR", filetypes=[("Excel", "*.xlsx")])
        if not ruta:
            return
            
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True)
            ws = wb.active
            filas = list(ws.iter_rows(values_only=True))
            headers_norm = [normalizar_texto(h) for h in filas[0]]
            
            idx_correo = self.buscar_columna(headers_norm, ["correo electronico", "email", "correo"])
            idx_nom = self.buscar_columna(headers_norm, ["nombre", "name"])
            idx_reunion = self.buscar_columna(headers_norm, ["reunion", "sesion", "asistencia"])
            
            if -1 in (idx_correo, idx_nom, idx_reunion):
                messagebox.showerror("Error QR", "No se encontraron las columnas 'Correo electrónico', 'Nombre' y 'Reunión'.")
                return
            
            reuniones_totales = set()
            asistencia_por_docente = {}
            nombres_docentes = {}
            
            for row in filas[1:]:
                if len(row) <= max(idx_correo, idx_nom, idx_reunion) or not row[idx_correo]:
                    continue
                correo = str(row[idx_correo]).strip().lower()
                if not (correo.endswith("@uaemex.mx") or correo.endswith("@profesor.uaemex.mx")):
                    continue
                nombre = str(row[idx_nom]).strip()
                reunion = normalizar_texto(row[idx_reunion])
                if not reunion:
                    continue
                
                reuniones_totales.add(reunion)
                nombres_docentes[correo] = nombre
                asistencia_por_docente.setdefault(correo, set()).add(reunion)
                
            total_sesiones = len(reuniones_totales)
            if total_sesiones == 0:
                messagebox.showwarning("Sin datos", "No se encontraron sesiones de reunión en el archivo.")
                return
                
            conn = sqlite3.connect(DB_NAME)
            c = conn.cursor()
            
            for correo, sesiones_asistidas in asistencia_por_docente.items():
                nombre = nombres_docentes[correo]
                cumplio_todas = 1 if len(sesiones_asistidas) >= total_sesiones else 0
                estado_txt = f"QR Reuniones: {len(sesiones_asistidas)}/{total_sesiones}"
                
                c.execute("INSERT OR IGNORE INTO docentes (nombre, correo) VALUES (?, ?)", (nombre, correo))
                c.execute("UPDATE docentes SET reuniones_teams = ?, evidencias_drive = ? WHERE correo = ?", (cumplio_todas, estado_txt, correo))
                
                c.execute("SELECT * FROM docentes WHERE correo = ?", (correo,))
                d = c.fetchone()
                datos_dict = {
                    'reuniones_teams': d[3], 'clases_apreciacion': d[4], 'planeacion_estado': d[5],
                    'examenes_estado': d[6], 'calificaciones_estado': d[7], 'actas_estado': d[8],
                    'capacitacion': d[9], 'subdireccion_estado': d[10], 'faltas_alumnos': d[11],
                    'diplomado': d[12], 'acreditacion': d[13], 'eventos_acad': d[14],
                    'tutoria': d[15], 'titulacion': d[16], 'uci': d[17]
                }
                t_oblig, t_esp, p_final, nivel = calcular_calificacion(datos_dict)
                c.execute("UPDATE docentes SET total_obligatoria=?, total_especial=?, puntaje_final=?, nivel=? WHERE correo=?", (t_oblig, t_esp, p_final, nivel, correo))
                
            conn.commit()
            conn.close()
            self.cargar_ranking()
            messagebox.showinfo("Asistencia QR Evaluada", f"Se analizaron {total_sesiones} reuniones registradas por QR.\nSolo los docentes con {total_sesiones}/{total_sesiones} asistencias recibieron los 15 puntos.")
        except Exception as e:
            messagebox.showerror("Error QR", f"Error al leer el archivo de asistencias QR:\n{e}")

    def generar_plantillas_ms(self):
        wb1 = openpyxl.Workbook()
        ws1 = wb1.active
        # Simula exactamente las columnas extra que genera Microsoft Forms real
        ws1.append(["ID", "Hora de inicio", "Hora de finalización", "Correo electrónico", "Nombre", "Hora de la última modificación", "Actividad", "Evidencia PDF"])
        ws1.append([1, "2026-11-12 10:10:00", "2026-11-12 10:15:00", "jperez@profesor.uaemex.mx", "Mtro. Juan Pérez López", "", "Planeación", "https://uaemex-my.sharepoint.com/archivo1.pdf"])
        ws1.append([2, "2026-11-18 14:15:00", "2026-11-18 14:20:00", "jperez@profesor.uaemex.mx", "Mtro. Juan Pérez López", "", "Planeación", "https://uaemex-my.sharepoint.com/archivo2.pdf"])
        ws1.append([3, "2026-11-22 08:55:00", "2026-11-22 09:00:00", "agomez@uaemex.mx", "Dra. Ana Gómez Ruiz", "", "Exámenes Multiversión", "https://uaemex-my.sharepoint.com/archivo3.pdf"])
        ws1.append([4, "2026-11-10 10:55:00", "2026-11-10 11:00:00", "externo@gmail.com", "Usuario Externo", "", "Planeación", ""])
        wb1.save("Plantilla_Microsoft_Forms.xlsx")
        
        wb2 = openpyxl.Workbook()
        ws2 = wb2.active
        ws2.append(["ID", "Hora de inicio", "Hora de finalización", "Correo electrónico", "Nombre", "Reunión"])
        ws2.append([1, "2026-09-01 12:00:00", "2026-09-01 12:05:00", "jperez@profesor.uaemex.mx", "Mtro. Juan Pérez López", "Reunión 1"])
        ws2.append([2, "2026-10-01 12:00:00", "2026-10-01 12:02:00", "jperez@profesor.uaemex.mx", "Mtro. Juan Pérez López", "Reunión 2"])
        ws2.append([3, "2026-09-01 12:05:00", "2026-09-01 12:10:00", "agomez@uaemex.mx", "Dra. Ana Gómez Ruiz", "Reunión 1"])
        wb2.save("Plantilla_Asistencia_QR.xlsx")
        
        messagebox.showinfo("Plantillas Generadas", "Se crearon:\n1. Plantilla_Microsoft_Forms.xlsx (con columnas extra reales de Forms y acentos)\n2. Plantilla_Asistencia_QR.xlsx")

    # ==========================================================================
    # 8. EXPORTACIÓN EXCEL Y PDF
    # ==========================================================================
    def exportar_excel(self):
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute("SELECT nombre, correo, total_obligatoria, total_especial, puntaje_final, nivel, evidencias_drive FROM docentes ORDER BY puntaje_final DESC")
        filas = c.fetchall()
        conn.close()
        
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Ranking UAEMex"
        headers = ["Orden Horario", "Profesor", "Correo Institucional", "Carga Obligatoria", "Carga Especial", "Puntaje Total", "Nivel Jerárquico", "Observaciones"]
        ws.append(headers)
        
        fill = PatternFill(start_color="1E5631", end_color="1E5631", fill_type="solid")
        font = Font(color="FFFFFF", bold=True)
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_num)
            cell.fill = fill; cell.font = font; cell.alignment = Alignment(horizontal="center")
            
        for idx, f in enumerate(filas, start=1):
            ws.append([idx, f[0], f[1], f[2], f[3], f[4], f[5], f[6]])
            
        archivo = f"Ranking_UAEMex_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        wb.save(archivo)
        messagebox.showinfo("Excel Generado", f"Reporte guardado como:\n{archivo}")

    def exportar_pdf(self):
        conn = sqlite3.connect(DB_NAME)
        c = conn.cursor()
        c.execute("SELECT nombre, total_obligatoria, total_especial, puntaje_final, nivel FROM docentes ORDER BY puntaje_final DESC")
        filas = c.fetchall()
        conn.close()
        
        pdf = FPDF(orientation="L", unit="mm", format="A4")
        pdf.add_page()
        ruta_logo = ruta_recurso("escudo_uaemex.png")
        if os.path.exists(ruta_logo):
            try:
                pdf.image(ruta_logo, x=15, y=10, w=22)
            except Exception:
                pass
                
        pdf.set_text_color(30, 86, 49)
        pdf.set_font("Arial", "B", 13)
        pdf.cell(0, 8, "UNIVERSIDAD AUTONOMA DEL ESTADO DE MEXICO", ln=True, align="C")
        pdf.set_text_color(197, 155, 39)
        pdf.set_font("Arial", "B", 11)
        pdf.cell(0, 7, "REPORTE JERARQUIZADO DE EVALUACION DOCENTE - ASIGNACION DE HORARIOS", ln=True, align="C")
        pdf.ln(8)
        
        pdf.set_fill_color(30, 86, 49)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Arial", "B", 9)
        pdf.cell(15, 8, "Turno", 1, 0, "C", True)
        pdf.cell(85, 8, "Nombre del Profesor", 1, 0, "C", True)
        pdf.cell(35, 8, "C. Obligatoria", 1, 0, "C", True)
        pdf.cell(35, 8, "C. Especial", 1, 0, "C", True)
        pdf.cell(30, 8, "Total Pts", 1, 0, "C", True)
        pdf.cell(75, 8, "Nivel / Prioridad", 1, 1, "C", True)
        
        pdf.set_text_color(0, 0, 0)
        pdf.set_font("Arial", "", 9)
        for idx, f in enumerate(filas, start=1):
            pdf.cell(15, 8, f"#{idx}", 1, 0, "C")
            pdf.cell(85, 8, f[0][:42], 1, 0, "L")
            pdf.cell(35, 8, f"{f[1]:.1f}", 1, 0, "C")
            pdf.cell(35, 8, f"+{f[2]:.1f}", 1, 0, "C")
            pdf.cell(30, 8, f"{f[3]:.1f}", 1, 0, "C")
            pdf.cell(75, 8, f[4], 1, 1, "C")
            
        archivo = f"Ranking_UAEMex_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
        pdf.output(archivo)
        messagebox.showinfo("PDF Generado", f"Reporte PDF guardado como:\n{archivo}")

if __name__ == "__main__":
    init_db()
    root = tk.Tk()
    app = AppSeguimientoDocente(root)
    root.mainloop()