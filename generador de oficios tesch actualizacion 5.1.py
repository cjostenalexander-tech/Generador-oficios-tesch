import sys
import os
import re
import subprocess
import sqlite3
import csv
from datetime import datetime
from pathlib import Path
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import smtplib
import tkinter as tk
from tkinter import messagebox, ttk, filedialog
import ttkbootstrap as tb
from PIL import Image, ImageTk
try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
except ImportError:
    Workbook = None
    Alignment = None
    Font = None
from openai import OpenAI
from docxtpl import DocxTemplate
from dotenv import load_dotenv

load_dotenv()

BASE_DIR = Path(sys.executable).parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

try:
    import win32com.client as win32
except ImportError:
    win32 = None
# ====================== CONFIGURACIÓN DEL CLIENTE IA ======================
groq_api_key = os.getenv("GROQ_API_KEY")
client = OpenAI(
    api_key=groq_api_key,
    base_url="https://api.groq.com/openai/v1"
) if groq_api_key else None

# ====================== CONSTANTES ======================
FRANJAS_HORARIAS = [
    "7:00-8:00", "8:00-9:00", "9:00-10:00", "10:00-11:00",
    "11:00-12:00", "12:00-13:00", "13:00-14:00", "14:00-15:00",
    "15:00-16:00", "16:00-17:00", "17:00-18:00", "18:00-19:00",
    "19:00-20:00", "20:00-21:00",
]

DIAS_SEMANA = ["LUNES", "MARTES", "MIÉRCOLES", "JUEVES", "VIERNES", "SÁBADO"]

CARRERAS = [
    "ING. EN DESARROLLO COMUNITARIO",
    "ING. EN ENERGÍAS RENOVABLES",
    "ING. EN GESTIÓN EMPRESARIAL",
    "ING. EN SISTEMAS COMPUTACIONALES",
    "ING. EN SEMICONDUCTORES",
]

CORREOS_JEFATURAS = {
    "ING. EN DESARROLLO COMUNITARIO": "jefatura_comunitario@tesch.edu.mx",
    "ING. EN ENERGÍAS RENOVABLES": "jefatura_energias@tesch.edu.mx",
    "ING. EN GESTIÓN EMPRESARIAL": "jefatura_gestion@tesch.edu.mx",
    "ING. EN SISTEMAS COMPUTACIONALES": "jefatura_sistemas@tesch.edu.mx",
    "ING. EN SEMICONDUCTORES": "jefatura_semiconductores@tesch.edu.mx",
}

DB_PATH = "usuarios_oficios.db"
ADMIN_RESET_PIN = os.getenv("TESCH2024")


# ====================== BASE DE DATOS Y UTILIDADES ======================
def init_db():
    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()
        c.execute("""
        CREATE TABLE IF NOT EXISTS usuarios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nombre TEXT NOT NULL,
            departamento TEXT NOT NULL,
            correo TEXT NOT NULL UNIQUE,
            contrasena TEXT NOT NULL
        )
        """)
        c.execute("""
        CREATE TABLE IF NOT EXISTS oficios (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER,
            numero_oficio TEXT,
            destinatario TEXT,
            asunto TEXT,
            tipo TEXT,
            cuerpo TEXT,
            fecha TEXT,
            archivo TEXT,
            emisor_nombre TEXT,
            emisor_cargo TEXT,
            con_copia TEXT,
            FOREIGN KEY(id_usuario) REFERENCES usuarios(id)
        )
        """)
        c.execute("""
        CREATE TABLE IF NOT EXISTS disponibilidad_horario (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            id_usuario INTEGER,
            periodo TEXT,
            docente_nombre TEXT,
            licenciatura TEXT,
            carrera TEXT,
            telefono TEXT,
            email TEXT,
            fecha TEXT,
            archivo TEXT,
            enviado_correo INTEGER DEFAULT 0,
            FOREIGN KEY(id_usuario) REFERENCES usuarios(id)
        )
        """)
        conn.commit()


def resource_path(relative_path: str) -> str:
    base_path = getattr(sys, "_MEIPASS", os.path.abspath("."))
    return os.path.join(base_path, relative_path)


def _sanear_nombre_archivo(texto: str, fallback: str = "Docente") -> str:
    limpio = re.sub(r'[\\/:*?"<>|]+', "", (texto or "").strip())
    limpio = re.sub(r"\s+", "_", limpio)
    return limpio or fallback


def _abrir_archivo_sistema(ruta: str):
    if sys.platform.startswith("win"):
        os.startfile(ruta)
    elif sys.platform.startswith("darwin"):
        subprocess.Popen(["open", ruta])
    else:
        subprocess.Popen(["xdg-open", ruta])


# ====================== CORREO ======================
def enviar_correo_con_adjunto(remitente, contrasena, destinatario, asunto, cuerpo, ruta_archivo, proveedor="gmail"):
    try:
        if proveedor.lower() == "gmail":
            servidor_smtp, puerto = "smtp.gmail.com", 587
        elif proveedor.lower() in ["outlook", "hotmail"]:
            servidor_smtp, puerto = "smtp.office365.com", 587
        else:
            return False, f"Proveedor no soportado: {proveedor}"

        mensaje = MIMEMultipart()
        mensaje["From"] = remitente
        mensaje["To"] = destinatario
        mensaje["Subject"] = asunto
        mensaje.attach(MIMEText(cuerpo, "plain", "utf-8"))

        if ruta_archivo and os.path.exists(ruta_archivo):
            with open(ruta_archivo, "rb") as adjunto:
                parte = MIMEBase("application", "octet-stream")
                parte.set_payload(adjunto.read())
            encoders.encode_base64(parte)
            parte.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(ruta_archivo)}"')
            mensaje.attach(parte)

        with smtplib.SMTP(servidor_smtp, puerto) as servidor:
            servidor.starttls()
            servidor.login(remitente, contrasena)
            servidor.sendmail(remitente, destinatario, mensaje.as_string())

        return True, "Correo enviado exitosamente"
    except Exception as e:
        return False, f"Error al enviar: {str(e)}"


def enviar_correo_outlook_local(destinatario, asunto, cuerpo, ruta_archivo):
    if win32 is None:
        return False, "La librería 'pywin32' no está instalada."
    try:
        outlook = win32.Dispatch("outlook.application")
        mail = outlook.CreateItem(0)
        mail.To = destinatario
        mail.Subject = asunto
        mail.Body = cuerpo
        if ruta_archivo and os.path.exists(ruta_archivo):
            mail.Attachments.Add(os.path.abspath(ruta_archivo))
        mail.Send()
        return True, "Correo enviado exitosamente vía Outlook local"
    except Exception as e:
        return False, f"Error con Outlook local: {str(e)}"


# ====================== WORD E IA ======================
def generar_word(num_oficio, destinatario, asunto, tipo, cuerpo,
                 emisor_nombre, emisor_cargo, departamento="Departamento de Vinculación",
                 con_copia="", con_atencion="", ruta_word=None) -> str | None:
    ruta_plantilla = resource_path("oficio machote.docx")
    if not os.path.exists(ruta_plantilla):
        messagebox.showerror("Plantilla no encontrada", "No se encontró 'oficio machote.docx'.")
        return None

    try:
        doc = DocxTemplate(ruta_plantilla)
        meses = {
            1: "enero", 2: "febrero", 3: "marzo", 4: "abril",
            5: "mayo", 6: "junio", 7: "julio", 8: "agosto",
            9: "septiembre", 10: "octubre", 11: "noviembre", 12: "diciembre"
        }
        hoy = datetime.now()
        fecha_texto = f"Chicoloapan de Juárez, Estado de México a {hoy.day} de {meses[hoy.month]} del {hoy.year}"
        contexto = {
            "fecha": fecha_texto,
            "departamento": departamento,
            "numero_oficio": num_oficio,
            "asunto": asunto,
            "destinatario": destinatario,
            "con_atencion": f"Con atención a: {con_atencion.strip()}" if con_atencion.strip() else "",
            "cuerpo": cuerpo,
            "emisor_nombre": emisor_nombre,
            "emisor_cargo": emisor_cargo,
            "con_copia": f"c.c.p. {con_copia.strip()}" if con_copia.strip() else "",
        }
        doc.render(contexto)
    except Exception as e:
        messagebox.showerror("Error de plantilla", f"No se pudo procesar 'oficio machote.docx':\n{e}")
        return None

    if ruta_word is None:
        ruta_word = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Documentos de Word", "*.docx")],
            initialfile=f"{_sanear_nombre_archivo(num_oficio, 'Oficio')}.docx"
        )
        if not ruta_word:
            return None

    try:
        doc.save(ruta_word)
        return ruta_word
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo guardar el archivo Word:\n{e}")
        return None


def generar_disponibilidad_word(datos_dict: dict, ruta_word: str | None = None) -> str | None:
    ruta_plantilla = resource_path("Disponibilidad de horario 2026-2.docx")
    if not os.path.exists(ruta_plantilla):
        messagebox.showerror("Plantilla no encontrada", "No se encontró 'Disponibilidad de horario 2026-2.docx'.")
        return None

    contexto = {k: ("" if v is None else str(v)) for k, v in (datos_dict or {}).items()}
    contexto.setdefault("15", contexto.get("v15", ""))
    contexto.setdefault("v15", contexto.get("15", ""))
    for i in range(len(FRANJAS_HORARIAS)):
        for j in range(len(DIAS_SEMANA)):
            contexto.setdefault(f"h_{i}_{j}", "")

    try:
        doc = DocxTemplate(ruta_plantilla)
        doc.render(contexto)
    except Exception as e:
        messagebox.showerror("Error de plantilla", f"No se pudo procesar la plantilla:\n{e}")
        return None

    if ruta_word is None:
        docente = _sanear_nombre_archivo(contexto.get("v2") or "Docente", "Docente")
        carrera = _sanear_nombre_archivo((contexto.get("_carrera") or "Carrera").replace(".", ""), "Carrera")
        ruta_word = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Documentos de Word", "*.docx")],
            initialfile=f"Disponibilidad_{carrera}_{docente}.docx"
        )
        if not ruta_word:
            return None

    try:
        doc.save(ruta_word)
        return ruta_word
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo guardar el archivo Word:\n{e}")
        return None


def generar_texto_ia(asunto, destinatario):
    if client is None:
        raise RuntimeError("Configura la API key de Groq para usar la generación con IA.")
    prompt = (
        f"Redacta un oficio institucional formal en español para el Tecnológico de Estudios Superiores de Chicoloapan. "
        f"Destinatario: {destinatario}. Asunto: {asunto}. "
        f"Usa lenguaje formal y claro sin encabezados ni firmas extra."
    )
    resp = client.chat.completions.create(
        model="qwen/qwen3.8-27b",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.7
    )
    return resp.choices[0].message.content


# ====================== CRUD ======================
def registrar_usuario(nombre, departamento, correo, contrasena) -> bool:
    try:
        with sqlite3.connect(DB_PATH) as conn:
            conn.execute(
                "INSERT INTO usuarios (nombre, departamento, correo, contrasena) VALUES (?, ?, ?, ?)",
                (nombre, departamento, correo, contrasena)
            )
            conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False


def verificar_usuario(correo, contrasena):
    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()
        c.execute(
            "SELECT id, nombre, departamento, correo FROM usuarios WHERE correo = ? AND contrasena = ?",
            (correo, contrasena)
        )
        return c.fetchone()


def eliminar_usuario_db(correo, contrasena) -> bool:
    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()
        c.execute("DELETE FROM usuarios WHERE correo = ? AND contrasena = ?", (correo, contrasena))
        conn.commit()
        return c.rowcount > 0


def restablecer_contrasena_db(correo: str, nueva_contra: str) -> bool:
    with sqlite3.connect(DB_PATH) as conn:
        c = conn.cursor()
        c.execute("UPDATE usuarios SET contrasena = ? WHERE correo = ?", (nueva_contra, correo))
        conn.commit()
        return c.rowcount > 0


def guardar_oficio(id_usuario, num, destinatario, asunto, tipo, cuerpo, archivo, emisor_nombre, emisor_cargo, con_copia):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """INSERT INTO oficios (
                id_usuario, numero_oficio, destinatario, asunto, tipo, cuerpo,
                fecha, archivo, emisor_nombre, emisor_cargo, con_copia
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (id_usuario, num, destinatario, asunto, tipo, cuerpo, datetime.now().strftime("%Y-%m-%d"), archivo, emisor_nombre, emisor_cargo, con_copia)
        )
        conn.commit()


def guardar_disponibilidad_db(id_usuario, periodo, nombre, licenciatura, carrera, telefono, email, archivo):
    with sqlite3.connect(DB_PATH) as conn:
        conn.execute(
            """INSERT INTO disponibilidad_horario (
                id_usuario, periodo, docente_nombre, licenciatura, carrera, telefono, email, fecha, archivo
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
            (id_usuario, periodo, nombre, licenciatura, carrera, telefono, email, datetime.now().strftime("%Y-%m-%d"), archivo)
        )
        conn.commit()


# ====================== VENTANA DE CORREO ======================
class ConfigCorreoWindow(tk.Toplevel):
    def __init__(self, parent, callback_envio, correo_destino_inicial="", asunto_inicial="", cuerpo_inicial=""):
        super().__init__(parent)
        self.title("Configuración de Correo Electrónico")
        self.geometry("540x610")
        self.callback_envio = callback_envio
        self.cuerpo_inicial = cuerpo_inicial
        self.proveedor_var = tk.StringVar(value="outlook_local")

        tk.Label(self, text="Correo del Destinatario:", font=("Segoe UI", 10, "bold")).pack(pady=(12, 3))
        self.entry_destino = tk.Entry(self, width=56, font=("Segoe UI", 10))
        self.entry_destino.insert(0, correo_destino_inicial)
        self.entry_destino.pack()

        tk.Label(self, text="Asunto del Correo:", font=("Segoe UI", 10, "bold")).pack(pady=(10, 3))
        self.entry_asunto = tk.Entry(self, width=56, font=("Segoe UI", 10))
        self.entry_asunto.insert(0, asunto_inicial)
        self.entry_asunto.pack()

        hdr = tk.Frame(self)
        hdr.pack(fill="x", padx=28, pady=(10, 3))
        tk.Label(hdr, text="Cuerpo del Mensaje:", font=("Segoe UI", 10, "bold")).pack(side="left")
        tk.Button(hdr, text="Restaurar", command=self.restaurar_cuerpo, font=("Segoe UI", 9)).pack(side="right")

        self.txt_cuerpo = tk.Text(self, width=62, height=10, wrap=tk.WORD, font=("Segoe UI", 10))
        self.txt_cuerpo.pack(padx=28)
        self.restaurar_cuerpo()

        prov_frame = tk.Frame(self)
        prov_frame.pack(pady=(10, 4))
        for text, val in [("Outlook Local", "outlook_local"), ("Gmail", "gmail"), ("Outlook SMTP", "outlook")]:
            tk.Radiobutton(prov_frame, text=text, variable=self.proveedor_var, value=val, command=self.toggle_campos).pack(side=tk.LEFT, padx=8)

        tk.Label(self, text="Remitente:", font=("Segoe UI", 10)).pack(pady=(6, 2))
        self.entry_correo = tk.Entry(self, width=56, font=("Segoe UI", 10))
        self.entry_correo.pack()

        tk.Label(self, text="Contraseña / App Password:", font=("Segoe UI", 10)).pack(pady=(6, 2))
        self.entry_pass = tk.Entry(self, show="*", width=56, font=("Segoe UI", 10))
        self.entry_pass.pack()

        tk.Button(self, text="Enviar Correo", command=self.enviar, bg="#28a745", fg="white", font=("Segoe UI", 10, "bold"), padx=16, pady=6).pack(pady=12)
        self.toggle_campos()

    def restaurar_cuerpo(self):
        self.txt_cuerpo.delete("1.0", tk.END)
        self.txt_cuerpo.insert("1.0", self.cuerpo_inicial)

    def toggle_campos(self):
        state = "disabled" if self.proveedor_var.get() == "outlook_local" else "normal"
        self.entry_correo.config(state=state)
        self.entry_pass.config(state=state)

    def enviar(self):
        prov = self.proveedor_var.get()
        destino = self.entry_destino.get().strip()
        asunto = self.entry_asunto.get().strip()
        cuerpo = self.txt_cuerpo.get("1.0", tk.END).strip()
        correo = self.entry_correo.get().strip()
        contra = self.entry_pass.get().strip()

        if not destino or not asunto or not cuerpo:
            messagebox.showwarning("Atención", "Completa destinatario, asunto y mensaje.")
            return
        if prov != "outlook_local" and (not correo or not contra):
            messagebox.showwarning("Atención", "Completa remitente y contraseña.")
            return
        self.callback_envio(destino, asunto, cuerpo, correo, contra, prov, self)


# ====================== DISPONIBILIDAD POR CARRERA ======================
class DisponibilidadCarreraWindow(tk.Toplevel):
    def __init__(self, parent, carrera, id_usuario=None, on_archivo_generado=None):
        super().__init__(parent)
        self.carrera = carrera
        self.id_usuario = id_usuario
        self.on_archivo_generado = on_archivo_generado
        self.title(f"Disponibilidad de Horario - {carrera}")
        self.geometry("820x760")
        self.ruta_generada = None
        self.entries = {}
        self.vars_horario = {}
        self.build_form()

    def build_form(self):
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        canvas = tk.Canvas(self, highlightthickness=0)
        scrollbar = ttk.Scrollbar(self, orient="vertical", command=canvas.yview)
        contenedor = tk.Frame(canvas, padx=16, pady=12)

        contenedor.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        win_id = canvas.create_window((0, 0), window=contenedor, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(win_id, width=e.width))

        canvas.grid(row=0, column=0, sticky="nsew")
        scrollbar.grid(row=0, column=1, sticky="ns")

        tk.Label(contenedor, text=f"Disponibilidad: {self.carrera}", font=("Segoe UI", 13, "bold")).pack(pady=(0, 8))

        frame_campos = tk.LabelFrame(contenedor, text=" Datos del Docente ", font=("Segoe UI", 10, "bold"), padx=12, pady=8)
        frame_campos.pack(fill="x", pady=(0, 10))

        campos = [
            ("v1", "Periodo Escolar:", "2026-2"),
            ("v2", "Nombre Completo del Docente:", ""),
            ("v3", "Fecha de Ingreso al TESCH:", ""),
            ("v4", "Licenciatura:", self.carrera),
            ("v5", "Especialidad:", ""),
            ("v6", "Maestría:", ""),
            ("v7", "% Avance / Cédula Maestría:", ""),
            ("v8", "Doctorado:", ""),
            ("v9", "% Avance / Cédula Doctorado:", ""),
            ("v10", "Experiencia Profesional (Años):", "0"),
            ("v11", "Experiencia Docente (Años):", "0"),
            ("v12", "Domicilio Actual:", ""),
            ("v13", "Teléfono:", ""),
            ("v14", "Correo Electrónico:", ""),
            ("v15", "Observaciones (v15):", ""),
            ("v16", "Asignaturas impartidas:", ""),
            ("v17", "Asignaturas por impartir:", ""),
            ("v18", "Fecha de Elaboración:", datetime.now().strftime("%Y-%m-%d")),
            ("v20", "Horas Periodo Anterior:", "0"),
            ("v21", "Horas Periodo Actual:", "0"),
        ]

        for key, label_text, default_val in campos:
            row = tk.Frame(frame_campos)
            row.pack(fill="x", pady=2)
            tk.Label(row, text=label_text, width=32, anchor="w", font=("Segoe UI", 10)).pack(side="left")
            entry = tk.Entry(row, font=("Segoe UI", 10))
            entry.insert(0, default_val)
            entry.pack(side="right", fill="x", expand=True)
            self.entries[key] = entry

        frame_cuadro = tk.LabelFrame(contenedor, text=" Horario Disponible ", font=("Segoe UI", 10, "bold"), padx=12, pady=8)
        frame_cuadro.pack(fill="x", pady=(0, 10))

        ctrl = tk.Frame(frame_cuadro)
        ctrl.grid(row=0, column=0, columnspan=7, sticky="w", pady=(0, 6))
        tk.Button(ctrl, text="Marcar L-V (7:00-15:00)", command=self._marcar_lv_manana, bg="#007bff", fg="white", font=("Segoe UI", 9, "bold"), padx=8, pady=2).pack(side="left", padx=(0, 6))
        tk.Button(ctrl, text="Limpiar", command=self._limpiar_horario, bg="#6c757d", fg="white", font=("Segoe UI", 9, "bold"), padx=8, pady=2).pack(side="left")

        tk.Label(frame_cuadro, text="HORARIO", font=("Segoe UI", 9, "bold")).grid(row=1, column=0, padx=6, pady=4, sticky="w")
        for col_idx, dia in enumerate(DIAS_SEMANA, start=1):
            tk.Label(frame_cuadro, text=dia, font=("Segoe UI", 9, "bold")).grid(row=1, column=col_idx, padx=8, pady=4)

        for fila_idx, franja in enumerate(FRANJAS_HORARIAS):
            tk.Label(frame_cuadro, text=franja, font=("Segoe UI", 9)).grid(row=fila_idx + 2, column=0, padx=6, pady=2, sticky="w")
            for col_idx in range(len(DIAS_SEMANA)):
                var_chk = tk.BooleanVar(value=False)
                self.vars_horario[(fila_idx, col_idx)] = var_chk
                tk.Checkbutton(frame_cuadro, variable=var_chk).grid(row=fila_idx + 2, column=col_idx + 1, padx=8, pady=2)

        btns = tk.Frame(contenedor)
        btns.pack(pady=10)
        tk.Button(btns, text="Generar Word", command=self.generar_documento, bg="#007bff", fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=6).pack(side=tk.LEFT, padx=6)
        tk.Button(btns, text="Enviar a Jefatura", command=self.abrir_config_correo, bg="#28a745", fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=6).pack(side=tk.LEFT, padx=6)

    def _marcar_lv_manana(self):
        for f in range(0, 8):
            for c in range(0, 5):
                self.vars_horario[(f, c)].set(True)

    def _limpiar_horario(self):
        for var_chk in self.vars_horario.values():
            var_chk.set(False)

    def obtener_datos_dict(self) -> dict:
        datos = {k: e.get().strip() for k, e in self.entries.items()}
        for (f, c), var_chk in self.vars_horario.items():
            datos[f"h_{f}_{c}"] = "X" if var_chk.get() else ""
        datos["v2_nombre"] = datos.get("v2", "")
        datos["15"] = datos.get("v15", "")
        datos["_carrera"] = self.carrera
        return datos

    def generar_documento(self):
        datos = self.obtener_datos_dict()
        ruta = generar_disponibilidad_word(datos)
        if not ruta:
            return
        self.ruta_generada = ruta
        try:
            guardar_disponibilidad_db(
                self.id_usuario, datos.get("v1", ""), datos.get("v2", ""),
                datos.get("v4", ""), self.carrera, datos.get("v13", ""),
                datos.get("v14", ""), self.ruta_generada
            )
        except Exception:
            pass
        if callable(self.on_archivo_generado):
            self.on_archivo_generado(self.ruta_generada)
        messagebox.showinfo("Éxito", f"Documento generado:\n{self.ruta_generada}")

    def abrir_config_correo(self):
        if not self.ruta_generada or not os.path.exists(self.ruta_generada):
            messagebox.showwarning("Aviso", "Primero genera el documento de Word.")
            return
        docente = self.entries["v2"].get().strip()
        periodo = self.entries["v1"].get().strip()
        asunto = f"Disponibilidad de Horario - {self.carrera} - {docente}"
        cuerpo = (
            f"Estimada Jefatura de {self.carrera}:\n\n"
            f"Adjunto disponibilidad de horario correspondiente al periodo {periodo}.\n"
            f"Docente: {docente}\n"
        )
        ConfigCorreoWindow(self, self.enviar_documento_por_correo, CORREOS_JEFATURAS.get(self.carrera, ""), asunto, cuerpo)

    def enviar_documento_por_correo(self, destino, asunto, cuerpo, remitente, contra, prov, win):
        if prov == "outlook_local":
            ok, msg = enviar_correo_outlook_local(destino, asunto, cuerpo, self.ruta_generada)
        else:
            ok, msg = enviar_correo_con_adjunto(remitente, contra, destino, asunto, cuerpo, self.ruta_generada, prov)
        if ok:
            win.destroy()
            with sqlite3.connect(DB_PATH) as conn:
                conn.execute("UPDATE disponibilidad_horario SET enviado_correo=1 WHERE archivo=?", (self.ruta_generada,))
                conn.commit()
            messagebox.showinfo("Enviado", msg)
        else:
            messagebox.showerror("Error", msg)


# ====================== VENTANA PRINCIPAL Y LOGIN ======================
class App(tb.Window):
    def __init__(self):
        super().__init__(themename="darkly")
        self.title("Software TESCH - Gestión Institucional")
        self.geometry("1120x800")
        self.current_user = None
        self.last_word_path = None
        self.container = tk.Frame(self)
        self.container.pack(fill=tk.BOTH, expand=True)
        self.container.grid_rowconfigure(0, weight=1)
        self.container.grid_columnconfigure(0, weight=1)
        self.login_frame = None
        self.main_frame = None
        self.show_login()

    def show_login(self):
        if self.main_frame:
            self.main_frame.destroy()
            self.main_frame = None
        if self.login_frame:
            self.login_frame.destroy()
        self.login_frame = LoginFrame(self.container, self)
        self.login_frame.grid(row=0, column=0, sticky="nsew")

    def show_main(self):
        if self.login_frame:
            self.login_frame.destroy()
            self.login_frame = None
        if self.main_frame:
            self.main_frame.destroy()
        self.main_frame = MainFrame(self.container, self)
        self.main_frame.grid(row=0, column=0, sticky="nsew")


class LoginFrame(tk.Frame):
    def __init__(self, parent, app: App):
        super().__init__(parent)
        self.app = app
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        card = tk.Frame(self, bd=1, relief=tk.GROOVE, padx=24, pady=20)
        card.grid(row=0, column=0, pady=36)

        try:
            img = Image.open(resource_path("logo tesch.jpg")).resize((110, 110))
            photo = ImageTk.PhotoImage(img)
            lbl = tk.Label(card, image=photo)
            lbl.image = photo
            lbl.pack(pady=(0, 10))
        except Exception:
            pass

        tk.Label(card, text="Acceso Institucional TESCH", font=("Segoe UI", 13, "bold")).pack(pady=(0, 8))

        tk.Label(card, text="Correo:", font=("Segoe UI", 10)).pack(anchor="w", pady=(4, 2))
        self.entry_correo = tk.Entry(card, width=38, font=("Segoe UI", 10))
        self.entry_correo.pack()

        tk.Label(card, text="Contraseña:", font=("Segoe UI", 10)).pack(anchor="w", pady=(8, 2))
        self.entry_contra = tk.Entry(card, show="*", width=38, font=("Segoe UI", 10))
        self.entry_contra.pack()

        tb.Button(card, text="Ingresar", bootstyle="success", command=self.acceder).pack(fill="x", pady=(14, 6))

        row = tk.Frame(card)
        row.pack()
        tb.Button(row, text="Registrar", bootstyle="info", command=self.registrar).pack(side=tk.LEFT, padx=4)
        tb.Button(row, text="Restablecer", bootstyle="secondary", command=self.restablecer).pack(side=tk.LEFT, padx=4)
        tb.Button(row, text="Eliminar", bootstyle="warning", command=self.eliminar).pack(side=tk.LEFT, padx=4)

    def acceder(self):
        correo = self.entry_correo.get().strip()
        contra = self.entry_contra.get().strip()
        if not correo or not contra:
            messagebox.showwarning("Aviso", "Completa correo y contraseña.")
            return
        user = verificar_usuario(correo, contra)
        if user:
            self.app.current_user = user
            self.app.show_main()
        else:
            messagebox.showerror("Error", "Credenciales incorrectas.")

    def registrar(self):
        reg = tk.Toplevel(self)
        reg.title("Registrar Usuario")
        reg.geometry("420x300")
        tk.Label(reg, text="Nombre:").pack(pady=(8, 2))
        e_nom = tk.Entry(reg, width=42)
        e_nom.pack()
        tk.Label(reg, text="Departamento:").pack(pady=(8, 2))
        c_dep = ttk.Combobox(reg, values=["Subdirección Académica", "Departamento de Vinculación", "Servicios Escolares"], width=39)
        c_dep.set("Subdirección Académica")
        c_dep.pack()
        tk.Label(reg, text="Correo:").pack(pady=(8, 2))
        e_cor = tk.Entry(reg, width=42)
        e_cor.pack()
        tk.Label(reg, text="Contraseña:").pack(pady=(8, 2))
        e_pas = tk.Entry(reg, show="*", width=42)
        e_pas.pack()

        def guardar():
            if not (e_nom.get().strip() and c_dep.get().strip() and e_cor.get().strip() and e_pas.get().strip()):
                messagebox.showwarning("Aviso", "Completa todos los campos.")
                return
            if registrar_usuario(e_nom.get().strip(), c_dep.get().strip(), e_cor.get().strip(), e_pas.get().strip()):
                messagebox.showinfo("Éxito", "Usuario registrado.")
                reg.destroy()
            else:
                messagebox.showerror("Error", "El correo ya existe.")

        tk.Button(reg, text="Guardar", command=guardar, bg="#198754", fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=5).pack(pady=12)

    def eliminar(self):
        win = tk.Toplevel(self)
        win.title("Eliminar Usuario")
        win.geometry("360x200")
        tk.Label(win, text="Correo:").pack(pady=(10, 2))
        e_cor = tk.Entry(win, width=36)
        e_cor.pack()
        tk.Label(win, text="Contraseña:").pack(pady=(8, 2))
        e_pas = tk.Entry(win, show="*", width=36)
        e_pas.pack()

        def borrar():
            if eliminar_usuario_db(e_cor.get().strip(), e_pas.get().strip()):
                messagebox.showinfo("Eliminado", "Usuario eliminado.")
                win.destroy()
            else:
                messagebox.showerror("Error", "Datos incorrectos.")

        tk.Button(win, text="Eliminar", command=borrar, bg="#dc3545", fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=5).pack(pady=12)

    def restablecer(self):
        win = tk.Toplevel(self)
        win.title("Restablecer Contraseña")
        win.geometry("380x280")

        tk.Label(win, text="Correo registrado:").pack(pady=(10, 2))
        e_cor = tk.Entry(win, width=38)
        e_cor.pack()

        tk.Label(win, text="PIN de Administrador:").pack(pady=(8, 2))
        e_pin = tk.Entry(win, show="*", width=38)
        e_pin.pack()

        tk.Label(win, text="Nueva Contraseña:").pack(pady=(8, 2))
        e_nueva = tk.Entry(win, show="*", width=38)
        e_nueva.pack()

        def guardar_nueva():
            correo = e_cor.get().strip()
            pin = e_pin.get().strip()
            nueva = e_nueva.get().strip()
            if not (correo and pin and nueva):
                messagebox.showwarning("Aviso", "Completa todos los campos.")
                return
            if pin != ADMIN_RESET_PIN:
                messagebox.showerror("Error", "PIN de administrador incorrecto.")
                return
            if restablecer_contrasena_db(correo, nueva):
                messagebox.showinfo("Éxito", "Contraseña actualizada. Ya puedes iniciar sesión.")
                win.destroy()
            else:
                messagebox.showerror("Error", "No existe ningún usuario con ese correo.")

        tk.Button(win, text="Actualizar Contraseña", command=guardar_nueva, bg="#0284c7", fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=5).pack(pady=14)


class MainFrame(tk.Frame):
    def __init__(self, parent, app: App):
        super().__init__(parent)
        self.app = app
        self.grid_rowconfigure(1, weight=1)
        self.grid_columnconfigure(0, weight=1)

        top = tk.Frame(self)
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(10, 6))
        top.grid_columnconfigure(0, weight=1)

        tk.Label(top, text=f"Usuario: {self.app.current_user[1]}", font=("Segoe UI", 13, "bold")).grid(row=0, column=0, sticky="w")
        tk.Button(top, text="Abrir último Word", command=self.abrir_ultimo, bg="#0284c7", fg="white", font=("Segoe UI", 9, "bold"), padx=10, pady=4).grid(row=0, column=1, padx=(0, 8))
        tk.Button(top, text="Cerrar sesión", command=self.cerrar_sesion, bg="#dc3545", fg="white", font=("Segoe UI", 9, "bold"), padx=10, pady=4).grid(row=0, column=2)

        notebook = ttk.Notebook(self)
        notebook.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 12))

        tab_oficios = GeneratorFrame(notebook, self.app)
        notebook.add(tab_oficios, text="  Generador de Oficios  ")

        tab_carreras = tk.Frame(notebook)
        notebook.add(tab_carreras, text="  Disponibilidad por Carrera  ")

        tk.Label(tab_carreras, text="Selecciona una carrera", font=("Segoe UI", 13, "bold")).pack(pady=(24, 14))
        colores = ["#28a745", "#007bff", "#d97706", "#ea580c", "#dc3545"]
        for i, carrera in enumerate(CARRERAS):
            tk.Button(
                tab_carreras,
                text=carrera,
                command=lambda c=carrera: DisponibilidadCarreraWindow(
                    self, c,
                    id_usuario=self.app.current_user[0],
                    on_archivo_generado=lambda r: setattr(self.app, "last_word_path", r)
                ),
                bg=colores[i % len(colores)],
                fg="white",
                font=("Segoe UI", 10, "bold"),
                width=36,
                height=2
            ).pack(pady=6)

    def abrir_ultimo(self):
        p = self.app.last_word_path
        if not p or not os.path.exists(p):
            messagebox.showwarning("Aviso", "No hay un documento Word reciente.")
            return
        _abrir_archivo_sistema(p)

    def cerrar_sesion(self):
        self.app.current_user = None
        self.app.last_word_path = None
        self.app.show_login()


class GeneratorFrame(tk.Frame):
    def __init__(self, parent, app: App):
        super().__init__(parent)
        self.app = app
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        depto_def = self.app.current_user[2] if self.app.current_user else "Subdirección Académica"
        form = tk.LabelFrame(self, text=" Datos del Oficio ", font=("Segoe UI", 10, "bold"), padx=14, pady=10)
        form.grid(row=0, column=0, sticky="nsew", padx=14, pady=10)
        form.grid_columnconfigure(1, weight=1)

        tk.Label(form, text="Departamento Emisor:", font=("Segoe UI", 10)).grid(row=0, column=0, sticky="w", pady=3)
        self.departamento_emisor = ttk.Combobox(form, values=["Dirección General", "Dirección Académica", "División de Ingeniería en Sistemas Computacionales", "Subdirección Académica", "Departamento de vinculacion"], font=("Segoe UI", 10))
        self.departamento_emisor.set(depto_def)
        self.departamento_emisor.grid(row=0, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Número de Oficio:", font=("Segoe UI", 10)).grid(row=1, column=0, sticky="w", pady=3)
        self.num = tk.Entry(form, font=("Segoe UI", 10))
        self.num.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Destinatario:", font=("Segoe UI", 10)).grid(row=2, column=0, sticky="nw", pady=3)
        self.dest = tk.Text(form, height=2, font=("Segoe UI", 10))
        self.dest.grid(row=2, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Con atención a:", font=("Segoe UI", 10)).grid(row=3, column=0, sticky="w", pady=3)
        self.con_atencion = tk.Entry(form, font=("Segoe UI", 10))
        self.con_atencion.grid(row=3, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Asunto:", font=("Segoe UI", 10)).grid(row=4, column=0, sticky="nw", pady=3)
        self.asunto = tk.Text(form, height=2, font=("Segoe UI", 10))
        self.asunto.grid(row=4, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Tipo de Oficio:", font=("Segoe UI", 10)).grid(row=5, column=0, sticky="w", pady=3)
        self.tipo = ttk.Combobox(form, values=["Solicitud", "Incorporación", "Notificación", "Constancia", "Agradecimiento", "Invitación"], font=("Segoe UI", 10), width=30)
        self.tipo.current(0)
        self.tipo.grid(row=5, column=1, sticky="w", padx=(10, 0), pady=3)

        tk.Label(form, text="Cuerpo del Oficio:", font=("Segoe UI", 10)).grid(row=6, column=0, sticky="nw", pady=3)
        self.cuerpo = tk.Text(form, height=6, font=("Segoe UI", 10), wrap=tk.WORD)
        self.cuerpo.grid(row=6, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Nombre del Emisor:", font=("Segoe UI", 10)).grid(row=7, column=0, sticky="w", pady=3)
        self.nombre_emisor = tk.Entry(form, font=("Segoe UI", 10))
        self.nombre_emisor.grid(row=7, column=1, sticky="ew", padx=(10, 0), pady=3)

        tk.Label(form, text="Cargo del Emisor:", font=("Segoe UI", 10)).grid(row=8, column=0, sticky="w", pady=3)
        self.cargo_emisor = ttk.Combobox(form, values=["DIRECTOR GENERAL", "SUBDIRECTOR", "PERSONAL ACADÉMICO", "JEFATURAS DE DIVISIÓN", "SERVICIOS ESCOLARES", "VINCULACION"], font=("Segoe UI", 10), width=30)
        self.cargo_emisor.current(0)
        self.cargo_emisor.grid(row=8, column=1, sticky="w", padx=(10, 0), pady=3)

        tk.Label(form, text="Área (para c.c.p.):", font=("Segoe UI", 10)).grid(row=9, column=0, sticky="w", pady=3)
        self.area_emisor = ttk.Combobox(form, values=["DIRECTOR GENERAL", "SUBDIRECCIÓN ACADÉMICA", "JEFATURAS DE DIVISIÓN", "SERVICIOS ESCOLARES", "VINCULACION"], font=("Segoe UI", 10), width=30)
        self.area_emisor.current(0)
        self.area_emisor.grid(row=9, column=1, sticky="w", padx=(10, 0), pady=3)

        tk.Label(form, text="Con Copia a:", font=("Segoe UI", 10)).grid(row=10, column=0, sticky="w", pady=3)
        self.con_copia = tk.Entry(form, font=("Segoe UI", 10))
        self.con_copia.grid(row=10, column=1, sticky="ew", padx=(10, 0), pady=3)

        btns = tk.Frame(self)
        btns.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 12))
        tk.Button(btns, text="Generar Word", command=self.generar_word_action, bg="#198754", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btns, text="Ver Historial", command=self.historial, bg="#334155", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btns, text="Registrar recibido", command=self.registrar_oficio_recibido, bg="#0284c7", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(btns, text="Texto con IA", command=self.generar_con_ia, bg="#7c3aed", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT)

    def campos(self):
        return (
            self.departamento_emisor.get().strip(),
            self.num.get().strip(),
            self.dest.get("1.0", tk.END).strip(),
            self.asunto.get("1.0", tk.END).strip(),
            self.tipo.get(),
            self.cuerpo.get("1.0", tk.END).strip(),
            self.nombre_emisor.get().strip(),
            self.cargo_emisor.get().strip(),
            f"{self.con_copia.get().strip()} - {self.area_emisor.get().strip()}",
            self.con_atencion.get().strip(),
        )

    def generar_word_action(self):
        dep, n, d, a, t, c, nom, car, cc, att = self.campos()
        if not (n and d and a and c and nom and car and dep):
            messagebox.showwarning("Aviso", "Completa todos los campos obligatorios.")
            return
        archivo = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Documentos de Word", "*.docx")],
            initialfile=f"{_sanear_nombre_archivo(n, 'Oficio')}.docx"
        )
        if not archivo:
            return
        ruta = generar_word(n, d, a, t, c, nom, car, departamento=dep, con_copia=cc, con_atencion=att, ruta_word=archivo)
        if ruta:
            self.app.last_word_path = ruta
            try:
                guardar_oficio(self.app.current_user[0], n, d, a, t, c, ruta, nom, car, cc)
            except Exception:
                pass
            messagebox.showinfo("Éxito", f"Oficio guardado en:\n{ruta}")

    def historial(self):
        h = tk.Toplevel(self)
        h.title("Historial de Oficios Emitidos")
        h.geometry("1120x560")
        h.grid_rowconfigure(0, weight=1)
        h.grid_columnconfigure(0, weight=1)

        style = ttk.Style(h)
        style.configure("Historial.Treeview", rowheight=28, font=("Segoe UI", 10))
        style.configure("Historial.Treeview.Heading", font=("Segoe UI", 10, "bold"))

        cols = ("ID", "Número", "Destinatario", "Asunto", "Fecha", "Archivo")
        anchos = {"ID": 55, "Número": 180, "Destinatario": 210, "Asunto": 320, "Fecha": 110, "Archivo": 220}
        tree = ttk.Treeview(h, columns=cols, show="headings", style="Historial.Treeview")
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=anchos.get(c, 150), minwidth=50, stretch=(c in ("Asunto", "Destinatario", "Archivo")))

        hsb = ttk.Scrollbar(h, orient="horizontal", command=tree.xview)
        tree.configure(xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew", padx=12, pady=(12, 0))
        hsb.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 6))

        with sqlite3.connect(DB_PATH) as conn:
            c = conn.cursor()
            c.execute("SELECT id, numero_oficio, destinatario, asunto, fecha, archivo FROM oficios WHERE id_usuario = ? ORDER BY id DESC", (self.app.current_user[0],))
            rows = c.fetchall()

        rutas = {}
        asuntos_completos = {}
        for r in rows:
            item = tree.insert("", "end", values=(r[0], r[1], r[2], r[3], r[4], os.path.basename(r[5] or "")))
            rutas[item] = r[5] or ""
            asuntos_completos[item] = r[3] or ""

        detalle_var = tk.StringVar(value="Selecciona un oficio para ver el asunto completo y la ruta del archivo.")
        lbl_detalle = tk.Label(h, textvariable=detalle_var, anchor="w", justify="left", wraplength=1080, font=("Segoe UI", 9))
        lbl_detalle.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 6))

        def actualizar_detalle(event=None):
            sel = tree.selection()
            if not sel:
                detalle_var.set("Selecciona un oficio para ver el asunto completo y la ruta del archivo.")
                return
            it = sel[0]
            asunto_txt = asuntos_completos.get(it, "")
            ruta_txt = rutas.get(it, "") or "Sin ruta registrada"
            detalle_var.set(f"Asunto: {asunto_txt}  |  Ruta: {ruta_txt}")

        tree.bind("<<TreeviewSelect>>", actualizar_detalle)

        def abrir_sel(event=None):
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("Aviso", "Selecciona un oficio.")
                return
            ruta = rutas.get(sel[0], "")
            if ruta and os.path.exists(ruta):
                _abrir_archivo_sistema(ruta)
            else:
                messagebox.showwarning("Aviso", "El archivo no existe o no tiene ruta guardada.")

        def _limpiar_celda(val):
            return " ".join(str(val or "").split())

        def exportar_csv():
            destino = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("Archivo CSV", "*.csv")],
                initialfile=f"historial_oficios_{datetime.now().strftime('%Y%m%d')}.csv"
            )
            if not destino:
                return
            with open(destino, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["ID", "Número", "Destinatario", "Asunto", "Fecha", "Archivo"])
                for r in rows:
                    w.writerow([r[0], _limpiar_celda(r[1]), _limpiar_celda(r[2]), _limpiar_celda(r[3]), _limpiar_celda(r[4]), _limpiar_celda(r[5])])
            messagebox.showinfo("Exportado", f"Historial exportado a:\n{destino}")

        def exportar_xlsx():
            if Workbook is None or Font is None or Alignment is None:
                messagebox.showerror("Dependencia faltante", "Instala 'openpyxl' en tu entorno para exportar a Excel (.xlsx):\npip install openpyxl")
                return
            destino = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Libro de Excel", "*.xlsx")],
                initialfile=f"historial_oficios_{datetime.now().strftime('%Y%m%d')}.xlsx"
            )
            if not destino:
                return
            wb = Workbook()
            ws = wb.active
            ws.title = "Historial Oficios"
            ws.append(["ID", "Número", "Destinatario", "Asunto", "Fecha", "Archivo"])
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for r in rows:
                ws.append([
                    r[0],
                    _limpiar_celda(r[1]),
                    _limpiar_celda(r[2]),
                    _limpiar_celda(r[3]),
                    _limpiar_celda(r[4]),
                    _limpiar_celda(r[5]),
                ])
            anchos_excel = {"A": 8, "B": 24, "C": 42, "D": 55, "E": 14, "F": 68}
            for col_letra, ancho in anchos_excel.items():
                ws.column_dimensions[col_letra].width = ancho
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                for idx, cell in enumerate(row, start=1):
                    cell.alignment = Alignment(
                        horizontal="center" if idx == 1 else "left",
                        vertical="center",
                        wrap_text=(idx in (3, 4, 6))
                    )
            try:
                wb.save(destino)
            except PermissionError:
                messagebox.showerror(
                    "Archivo en uso o sin permiso",
                    f"No se pudo sobrescribir:\n{destino}\n\nCiérralo si está abierto en Excel o elige otro nombre o carpeta."
                )
                return
            messagebox.showinfo("Exportado", f"Historial exportado a Excel:\n{destino}")

        def eliminar_sel():
            sel = tree.selection()
            if not sel:
                messagebox.showwarning("Aviso", "Selecciona un registro para eliminar.")
                return
            vals = tree.item(sel[0], "values")
            reg_id = vals[0]
            if not messagebox.askyesno("Confirmar", f"¿Eliminar el oficio ID {reg_id} del historial?"):
                return
            with sqlite3.connect(DB_PATH) as conn:
                conn.execute("DELETE FROM oficios WHERE id = ? AND id_usuario = ?", (reg_id, self.app.current_user[0]))
                conn.commit()
            tree.delete(sel[0])
            rutas.pop(sel[0], None)
            asuntos_completos.pop(sel[0], None)
            actualizar_detalle()

        tree.bind("<Double-1>", abrir_sel)

        bar = tk.Frame(h)
        bar.grid(row=3, column=0, sticky="ew", padx=12, pady=(0, 12))
        tk.Button(bar, text="Abrir Archivo", command=abrir_sel, bg="#0284c7", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(bar, text="Exportar CSV", command=exportar_csv, bg="#198754", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(bar, text="Exportar Excel (.xlsx)", command=exportar_xlsx, bg="#15803d", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(bar, text="Eliminar", command=eliminar_sel, bg="#dc3545", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.LEFT, padx=(0, 6))
        tk.Button(bar, text="Cerrar", command=h.destroy, bg="#6c757d", fg="white", font=("Segoe UI", 10, "bold"), padx=12, pady=5).pack(side=tk.RIGHT)


    def registrar_oficio_recibido(self):
        reg = tk.Toplevel(self)
        reg.title("Registrar Oficio Recibido")
        reg.geometry("420x260")
        tk.Label(reg, text="Número de Oficio:").pack(pady=(8, 2))
        e_num = tk.Entry(reg, width=44)
        e_num.pack()
        tk.Label(reg, text="Remitente:").pack(pady=(6, 2))
        e_rem = tk.Entry(reg, width=44)
        e_rem.pack()
        tk.Label(reg, text="Asunto:").pack(pady=(6, 2))
        e_as = tk.Entry(reg, width=44)
        e_as.pack()
        tk.Label(reg, text="Fecha:").pack(pady=(6, 2))
        e_fec = tk.Entry(reg, width=44)
        e_fec.insert(0, datetime.now().strftime("%Y-%m-%d"))
        e_fec.pack()

        def guardar_rec():
            archivo_csv = "oficios_recibidos tesch 2025.csv"
            existe = os.path.exists(archivo_csv)
            with open(archivo_csv, "a", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                if not existe:
                    w.writerow(["Número de oficio", "Remitente", "Asunto", "Fecha de recepcion"])
                w.writerow([e_num.get(), e_rem.get(), e_as.get(), e_fec.get()])
            reg.destroy()

        tk.Button(reg, text="Guardar", command=guardar_rec, bg="#198754", fg="white", font=("Segoe UI", 10, "bold"), padx=14, pady=5).pack(pady=10)

    def generar_con_ia(self):
        asunto = self.asunto.get("1.0", "end").strip()
        destinatario = self.dest.get("1.0", "end").strip()
        if not asunto or not destinatario:
            messagebox.showwarning("Aviso", "Escribe asunto y destinatario.")
            return
        try:
            texto = generar_texto_ia(asunto, destinatario)
            self.cuerpo.delete("1.0", "end")
            self.cuerpo.insert("1.0", texto)
        except Exception as e:
            messagebox.showerror("Error IA", str(e))


if __name__ == "__main__":
    init_db()
    app = App()
    app.mainloop()