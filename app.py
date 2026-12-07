import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import random
import os
import sys
import re
import datetime
import webbrowser
import threading
import shutil
import base64

try:
    import pandas as pd
except ImportError:
    pd = None

try:
    import barcode
    from barcode.writer import ImageWriter
except ImportError:
    barcode = None

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None


# --- MANEJO DE RUTAS PARA PYINSTALLER (.exe) ---
def get_app_dir():
    """Devuelve la carpeta base donde corre el script o el ejecutable (.exe)."""
    if getattr(sys, 'frozen', False):
        return os.path.dirname(sys.executable)
    return os.path.abspath(os.path.dirname(__file__))


def resource_path(relative_path):
    """Obtiene la ruta absoluta a los recursos, funciona para dev y para PyInstaller."""
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = get_app_dir()
    return os.path.join(base_path, relative_path)


# --- CONFIGURACIÓN DE LA BASE DE DATOS Y RESPALDOS ---
def respaldo_automatico(nombre_bd="almacen_final.db"):
    output_dir = get_app_dir()
    ruta_bd_origen = os.path.join(output_dir, nombre_bd)
    if not os.path.exists(ruta_bd_origen):
        return

    ruta_carpeta_segura = os.path.join(output_dir, "respaldos_automaticos")
    if not os.path.exists(ruta_carpeta_segura):
        os.makedirs(ruta_carpeta_segura)

    fecha_hora = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    nombre_respaldo = f"respaldo_{fecha_hora}.db"
    ruta_destino = os.path.join(ruta_carpeta_segura, nombre_respaldo)
    shutil.copy(ruta_bd_origen, ruta_destino)

    archivos_respaldo = sorted(os.listdir(ruta_carpeta_segura))
    if len(archivos_respaldo) > 10:
        for archivo in archivos_respaldo[:-10]:
            os.remove(os.path.join(ruta_carpeta_segura, archivo))


def conectar_db():
    ruta_db = os.path.join(get_app_dir(), 'almacen_final.db')
    conexion = sqlite3.connect(ruta_db)
    cursor = conexion.cursor()

    cursor.execute('''CREATE TABLE IF NOT EXISTS inventario (
            id INTEGER PRIMARY KEY AUTOINCREMENT, codigo TEXT NOT NULL, nombre TEXT NOT NULL,
            tienda TEXT NOT NULL, cantidad INTEGER NOT NULL, estado TEXT NOT NULL, UNIQUE(codigo, tienda, estado))''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS kits (id INTEGER PRIMARY KEY AUTOINCREMENT, nombre TEXT UNIQUE NOT NULL)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS kit_detalle (
            kit_id INTEGER, codigo_producto TEXT, cantidad INTEGER,
            FOREIGN KEY(kit_id) REFERENCES kits(id), FOREIGN KEY(codigo_producto) REFERENCES inventario(codigo))''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS planos (
            id INTEGER PRIMARY KEY AUTOINCREMENT, codigo TEXT, nombre TEXT NOT NULL, notas TEXT)''')
    cursor.execute('''CREATE TABLE IF NOT EXISTS plano_detalle (
            id INTEGER PRIMARY KEY AUTOINCREMENT, plano_id INTEGER, pertenece_a TEXT, tipo TEXT, 
            codigo_pieza TEXT, cantidad INTEGER, descripcion TEXT,
            FOREIGN KEY(plano_id) REFERENCES planos(id))''')

    try:
        cursor.execute("ALTER TABLE plano_detalle ADD COLUMN pertenece_a TEXT DEFAULT 'General'")
    except sqlite3.OperationalError:
        pass

    conexion.commit()
    return conexion


def ejecutar_consulta(query, parametros=()):
    with conectar_db() as conexion:
        cursor = conexion.cursor()
        cursor.execute(query, parametros)
        conexion.commit()
        return cursor.fetchall()


def limpiar_codigo_leido(texto):
    """Normaliza códigos de escáner o Excel: quita espacios, saltos, '.0' y corrige guiones US/ES."""
    if texto is None:
        return ""
    cod = str(texto).strip().replace("\r", "").replace("\n", "").replace("\t", "")
    cod = cod.replace("'", "-")
    cod = re.sub(r'^(\d+)\.0+$', r'\1', cod)
    return cod.strip()


def buscar_item_o_kit_por_codigo(codigo_limpio):
    """Busca primero en inventario (productos) y luego en kits. Devuelve ('pieza'|'kit', codigo, nombre) o None."""
    if not codigo_limpio:
        return None

    if codigo_limpio.upper().startswith("KIT-"):
        kid = codigo_limpio.upper().replace("KIT-", "").strip()
        res_kit = ejecutar_consulta("SELECT id, nombre FROM kits WHERE CAST(id AS TEXT) = ? LIMIT 1", (kid,))
        if res_kit:
            return ("kit", f"KIT-{res_kit[0][0]}", res_kit[0][1])

    alt_apos = codigo_limpio.replace("-", "'")
    res = ejecutar_consulta(
        """SELECT codigo, nombre FROM inventario 
           WHERE codigo NOT LIKE 'KIT-%' 
             AND (UPPER(TRIM(codigo)) = UPPER(?) 
                  OR UPPER(TRIM(codigo)) = UPPER(?) 
                  OR UPPER(TRIM(codigo)) = UPPER(?))
           LIMIT 1""",
        (codigo_limpio, alt_apos, f"{codigo_limpio}.0")
    )
    if res:
        return ("pieza", limpiar_codigo_leido(res[0][0]), res[0][1])

    res_kit = ejecutar_consulta(
        "SELECT id, nombre FROM kits WHERE CAST(id AS TEXT) = ? OR UPPER(TRIM(nombre)) = UPPER(?) LIMIT 1",
        (codigo_limpio, codigo_limpio)
    )
    if res_kit:
        return ("kit", f"KIT-{res_kit[0][0]}", res_kit[0][1])

    return None


def sanear_base_de_datos():
    # 1. Limpiar cualquier código con '.0' o espacios en inventario, kits y planos
    filas_inv = ejecutar_consulta("SELECT id, codigo, nombre, tienda, cantidad, estado FROM inventario")
    for f_id, cod_raw, nom, tienda, cant, estado in filas_inv:
        cod_limpio = limpiar_codigo_leido(cod_raw)
        if cod_limpio and cod_limpio != cod_raw:
            existe = ejecutar_consulta(
                "SELECT id, cantidad FROM inventario WHERE codigo = ? AND tienda = ? AND estado = ? AND id != ?",
                (cod_limpio, tienda, estado, f_id)
            )
            if existe:
                ejecutar_consulta("UPDATE inventario SET cantidad = ? WHERE id = ?", (existe[0][1] + cant, existe[0][0]))
                ejecutar_consulta("DELETE FROM inventario WHERE id = ?", (f_id,))
            else:
                ejecutar_consulta("UPDATE inventario SET codigo = ? WHERE id = ?", (cod_limpio, f_id))

    for rowid, cod_raw in ejecutar_consulta("SELECT rowid, codigo_producto FROM kit_detalle"):
        cod_limpio = limpiar_codigo_leido(cod_raw)
        if cod_limpio and cod_limpio != cod_raw:
            ejecutar_consulta("UPDATE kit_detalle SET codigo_producto = ? WHERE rowid = ?", (cod_limpio, rowid))

    for d_id, cod_raw in ejecutar_consulta("SELECT id, codigo_pieza FROM plano_detalle"):
        cod_limpio = limpiar_codigo_leido(cod_raw)
        if cod_limpio and cod_limpio != cod_raw:
            ejecutar_consulta("UPDATE plano_detalle SET codigo_pieza = ? WHERE id = ?", (cod_limpio, d_id))

    # 2. Sanear kits fantasma en tabla inventario
    ghost_kits = ejecutar_consulta("SELECT id, codigo, tienda, cantidad FROM inventario WHERE codigo LIKE 'KIT-%'")
    for g_id, k_cod, tienda, cant in ghost_kits:
        kit_id = k_cod.replace("KIT-", "")
        detalles = ejecutar_consulta("SELECT codigo_producto, cantidad FROM kit_detalle WHERE kit_id=?", (kit_id,))
        if detalles:
            for comp_cod, comp_cant in detalles:
                total_agregar = comp_cant * cant
                try:
                    nom_ref = ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo = ? LIMIT 1", (comp_cod,))
                    nom_pieza = nom_ref[0][0] if nom_ref else "Pieza Recuperada"
                    ejecutar_consulta(
                        "INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, ?, ?, 'Buen estado')",
                        (comp_cod, nom_pieza, tienda, total_agregar)
                    )
                except sqlite3.IntegrityError:
                    ejecutar_consulta(
                        "UPDATE inventario SET cantidad = cantidad + ? WHERE codigo=? AND tienda=? AND estado='Buen estado'",
                        (total_agregar, comp_cod, tienda)
                    )
        ejecutar_consulta("DELETE FROM inventario WHERE id=?", (g_id,))


def registrar_en_inventario_y_obtener_codigo(codigo_original, descripcion):
    codigo_original = limpiar_codigo_leido(codigo_original)
    if codigo_original == "N/A" or not codigo_original:
        res = ejecutar_consulta("SELECT codigo FROM inventario WHERE nombre = ? LIMIT 1", (descripcion,))
        if res:
            return limpiar_codigo_leido(res[0][0])
        codigo_nuevo = str(random.randint(1000000000, 9999999999))
        ejecutar_consulta(
            "INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, 'Tienda Principal', 0, 'Buen estado')",
            (codigo_nuevo, descripcion)
        )
        return codigo_nuevo
    else:
        res = ejecutar_consulta("SELECT codigo FROM inventario WHERE codigo = ? LIMIT 1", (codigo_original,))
        if not res:
            ejecutar_consulta(
                "INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, 'Tienda Principal', 0, 'Buen estado')",
                (codigo_original, descripcion)
            )
        return codigo_original


# =========================================================
# MÓDULO: GESTOR DE PLANOS
# =========================================================
class VentanaPlanos(tk.Toplevel):
    def __init__(self, parent, callback_actualizar_main):
        super().__init__(parent)
        self.title("Ingeniería: Gestor de Planos Diemsa")
        self.geometry("1200x750")
        self.configure(bg="#f4f4f4")

        try:
            self.logo_img = tk.PhotoImage(file=resource_path("logo_diemsa.png"))
            self.iconphoto(True, self.logo_img)
        except Exception:
            pass

        self.callback_actualizar_main = callback_actualizar_main

        self.plano_seleccionado_id = None
        self.nombre_plano_var = tk.StringVar()
        self.codigo_plano_var = tk.StringVar()

        self.detalle_id_var = tk.StringVar()
        self.detalle_pertenece_var = tk.StringVar(value="General")
        self.detalle_tipo_var = tk.StringVar(value="Parte")
        self.detalle_codigo_var = tk.StringVar()
        self.detalle_cantidad_var = tk.IntVar(value=1)
        self.detalle_desc_var = tk.StringVar()

        self.crear_widgets()
        self.actualizar_lista_planos()

    def crear_widgets(self):
        frame_izq = tk.Frame(self, bg="#f4f4f4", width=300)
        frame_izq.pack(side="left", fill="y", padx=10, pady=10)
        tk.Button(frame_izq, text="📄 Importar Plano (PDF)", command=self.importar_pdf, bg="#E91E63", fg="white", font=("Arial", 10, "bold"), pady=5).pack(fill="x")
        self.tabla_planos = ttk.Treeview(frame_izq, columns=("id", "codigo", "nombre"), show="headings")
        self.tabla_planos.heading("id", text="ID")
        self.tabla_planos.heading("codigo", text="Código")
        self.tabla_planos.heading("nombre", text="Nombre del Plano Principal")
        self.tabla_planos.column("id", width=30)
        self.tabla_planos.column("codigo", width=60)
        self.tabla_planos.column("nombre", width=180)
        self.tabla_planos.pack(fill="both", expand=True, pady=10)
        self.tabla_planos.bind("<<TreeviewSelect>>", self.seleccionar_plano)
        tk.Button(frame_izq, text="❌ Eliminar Plano Completo", command=self.eliminar_plano, bg="#f44336", fg="white").pack(fill="x")

        frame_der = tk.Frame(self, bg="#f4f4f4")
        frame_der.pack(side="right", fill="both", expand=True, padx=10, pady=10)

        frame_info = tk.LabelFrame(frame_der, text="Información General del Plano", bg="#f4f4f4", padx=10, pady=5)
        frame_info.pack(fill="x", pady=5)
        tk.Label(frame_info, text="Nombre:", bg="#f4f4f4").grid(row=0, column=0, sticky="w")
        tk.Entry(frame_info, textvariable=self.nombre_plano_var, width=50).grid(row=0, column=1, padx=5, pady=2)
        tk.Label(frame_info, text="Código:", bg="#f4f4f4").grid(row=0, column=2, sticky="w", padx=10)
        tk.Entry(frame_info, textvariable=self.codigo_plano_var, width=15).grid(row=0, column=3, pady=2)
        tk.Label(frame_info, text="Notas/Observaciones:", bg="#f4f4f4").grid(row=1, column=0, sticky="nw", pady=5)
        self.notas_text = tk.Text(frame_info, height=3, width=80)
        self.notas_text.grid(row=1, column=1, columnspan=3, pady=5, padx=5)

        tk.Button(frame_info, text="💾 Guardar Cambios", command=self.guardar_info_plano, bg="#4CAF50", fg="white").grid(row=2, column=2, pady=5)
        tk.Button(frame_info, text="📊 Exportar Desglose a Excel", command=self.exportar_excel, bg="#2196F3", fg="white").grid(row=2, column=3, pady=5, sticky="e")

        frame_contenido = tk.LabelFrame(frame_der, text="Desglose Jerárquico: Kits y Partes", bg="#f4f4f4", padx=10, pady=5)
        frame_contenido.pack(fill="both", expand=True, pady=5)
        form_insumos = tk.Frame(frame_contenido, bg="#f4f4f4")
        form_insumos.pack(fill="x", pady=5)
        tk.Label(form_insumos, text="Pertenece a:", bg="#f4f4f4").grid(row=0, column=0, sticky="w", padx=2)
        tk.Entry(form_insumos, textvariable=self.detalle_pertenece_var, width=22).grid(row=0, column=1, padx=2)
        ttk.Combobox(form_insumos, textvariable=self.detalle_tipo_var, values=["Parte", "Accesorio"], state="readonly", width=10).grid(row=0, column=2, padx=2)
        tk.Entry(form_insumos, textvariable=self.detalle_codigo_var, width=10).grid(row=0, column=3, padx=2)
        tk.Entry(form_insumos, textvariable=self.detalle_cantidad_var, width=4).grid(row=0, column=4, padx=2)
        tk.Entry(form_insumos, textvariable=self.detalle_desc_var, width=35).grid(row=0, column=5, padx=2)
        tk.Button(form_insumos, text="➕ Agregar/Editar", command=self.guardar_detalle).grid(row=0, column=6, padx=5)
        tk.Button(form_insumos, text="Limpiar", command=self.limpiar_form_detalle).grid(row=0, column=7)

        self.tabla_detalles = ttk.Treeview(frame_contenido, columns=("id", "pertenece", "tipo", "codigo", "cantidad", "desc"), show="tree headings")
        self.tabla_detalles.heading("#0", text="Estructura del Plano")
        self.tabla_detalles.heading("id", text="ID")
        self.tabla_detalles.heading("pertenece", text="Pertenece A")
        self.tabla_detalles.heading("tipo", text="Clasificación")
        self.tabla_detalles.heading("codigo", text="Código")
        self.tabla_detalles.heading("cantidad", text="Cant.")
        self.tabla_detalles.heading("desc", text="Descripción de la pieza")
        self.tabla_detalles.column("#0", width=180)
        self.tabla_detalles.column("id", width=0, stretch=tk.NO)
        self.tabla_detalles.column("pertenece", width=0, stretch=tk.NO)
        self.tabla_detalles.column("tipo", width=80)
        self.tabla_detalles.column("codigo", width=80, anchor="center")
        self.tabla_detalles.column("cantidad", width=40, anchor="center")
        self.tabla_detalles.column("desc", width=350)
        self.tabla_detalles.pack(fill="both", expand=True, pady=5)
        self.tabla_detalles.bind("<<TreeviewSelect>>", self.seleccionar_detalle)
        tk.Button(frame_contenido, text="❌ Eliminar Fila / Kit Seleccionado", command=self.eliminar_detalle, bg="#FF9800", fg="white").pack(anchor="e")

    def sincronizar_kit_inventario(self, nombre_kit, codigo_pieza, cantidad, descripcion):
        codigo_pieza = limpiar_codigo_leido(codigo_pieza)
        try:
            ejecutar_consulta("INSERT INTO kits (nombre) VALUES (?)", (nombre_kit,))
            kit_id = ejecutar_consulta("SELECT id FROM kits WHERE nombre = ?", (nombre_kit,))[0][0]
        except sqlite3.IntegrityError:
            kit_id = ejecutar_consulta("SELECT id FROM kits WHERE nombre = ?", (nombre_kit,))[0][0]

        if codigo_pieza == "N/A" or not codigo_pieza:
            res = ejecutar_consulta("SELECT codigo FROM inventario WHERE nombre = ? LIMIT 1", (descripcion,))
            if res:
                codigo_pieza = limpiar_codigo_leido(res[0][0])
            else:
                codigo_pieza = str(random.randint(1000000000, 9999999999))
                ejecutar_consulta("INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, 'Tienda Principal', 0, 'Buen estado')", (codigo_pieza, descripcion))
        else:
            res = ejecutar_consulta("SELECT codigo FROM inventario WHERE codigo = ? LIMIT 1", (codigo_pieza,))
            if not res:
                ejecutar_consulta("INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, 'Tienda Principal', 0, 'Buen estado')", (codigo_pieza, descripcion))

        rel = ejecutar_consulta("SELECT cantidad FROM kit_detalle WHERE kit_id = ? AND codigo_producto = ?", (kit_id, codigo_pieza))
        if not rel:
            ejecutar_consulta("INSERT INTO kit_detalle (kit_id, codigo_producto, cantidad) VALUES (?, ?, ?)", (kit_id, codigo_pieza, cantidad))

    def importar_pdf(self):
        if PyPDF2 is None:
            return messagebox.showerror("Error", "Falta instalar PyPDF2.\nEjecuta en tu terminal: pip install PyPDF2")
        archivo = filedialog.askopenfilename(title="Seleccionar Plano Diemsa", filetypes=[("Archivos PDF", "*.pdf")])
        if not archivo:
            return

        self.popup_carga = tk.Toplevel(self)
        self.popup_carga.title("Procesando...")
        self.popup_carga.geometry("350x120")
        self.popup_carga.configure(bg="#ffffff")
        self.popup_carga.grab_set()

        tk.Label(self.popup_carga, text="Analizando Plano y generando Kits...", font=("Arial", 11, "bold"), bg="#ffffff").pack(pady=10)
        self.progreso = ttk.Progressbar(self.popup_carga, mode='indeterminate', length=250)
        self.progreso.pack(pady=10)
        self.progreso.start(15)

        threading.Thread(target=self._procesar_pdf_en_hilo, args=(archivo,)).start()

    def _procesar_pdf_en_hilo(self, archivo):
        try:
            texto_paginas = []
            with open(archivo, "rb") as f:
                reader = PyPDF2.PdfReader(f)
                for page in reader.pages:
                    texto_paginas.append(page.extract_text() + "\n")

            texto_full = "\n".join(texto_paginas)
            match_main = re.search(r'CLASE:\s*(.*?)\n.*?C[IÏ]DIGO(?: KIT)?:\s*([A-Z0-9\-]+)', texto_paginas[0], re.IGNORECASE | re.DOTALL)
            nombre_plano = match_main.group(1).strip() if match_main else "Plano Desconocido"
            codigo_plano = match_main.group(2).strip() if match_main else "S/C"

            info_adicional = []
            notas_match = re.search(r'\*\*\*(.*?)(?:HISTORIAL|\n\n)', texto_paginas[0], re.DOTALL)
            if notas_match:
                info_adicional.append(f"OBSERVACIONES: {notas_match.group(1).strip().replace(chr(10), ' ')}")
            acabados = re.findall(r'(Acabado en.*?(?:Axalta|Formica|Viniflexi|Automotriz))', texto_full, re.IGNORECASE | re.DOTALL)
            for ac in set(acabados):
                info_adicional.append(f"ACABADOS: {ac.replace(chr(10), ' ').strip()}")
            notas_completas = "\n".join(info_adicional)

            ejecutar_consulta("INSERT INTO planos (codigo, nombre, notas) VALUES (?, ?, ?)", (codigo_plano, nombre_plano, notas_completas))
            plano_id = ejecutar_consulta("SELECT id FROM planos ORDER BY id DESC LIMIT 1")[0][0]
            piezas_agregadas = 0

            for pagina in texto_paginas:
                sub_kit_actual = "General"
                match_sub = re.search(r'CLASE:\s*(.*?)\n.*?C[IÏ]DIGO(?: KIT)?:\s*([A-Z0-9\-]+)', pagina, re.IGNORECASE | re.DOTALL)
                if match_sub:
                    sub_kit_actual = f"[{match_sub.group(2).strip()}] {match_sub.group(1).strip()}"

                if "LISTADO DE PARTES" in pagina:
                    bloque_partes = pagina.split("LISTADO DE PARTES")[-1]
                    if "INSUMOS DE COMPRA" in bloque_partes:
                        bloque_partes = bloque_partes.split("INSUMOS DE COMPRA")[0]
                    if "TORNILLERIA" in bloque_partes:
                        bloque_partes = bloque_partes.split("TORNILLERIA")[0]

                    for linea in bloque_partes.split('\n'):
                        linea = linea.strip()
                        if not linea or "DESCRIPCI" in linea.upper() or "CANT" in linea.upper():
                            continue
                        m = re.match(r'^([A-Z0-9\.]+)\s+([A-Z0-9\-]{4,})\s+(\d+)\s+(.*)', linea)
                        if m:
                            cod_original, cant, desc = m.group(2), int(m.group(3)), m.group(4)[:100]
                            cod_real = registrar_en_inventario_y_obtener_codigo(cod_original, desc)
                            ejecutar_consulta(
                                "INSERT INTO plano_detalle (plano_id, pertenece_a, tipo, codigo_pieza, cantidad, descripcion) VALUES (?, ?, 'Parte', ?, ?, ?)",
                                (plano_id, sub_kit_actual, cod_real, cant, desc)
                            )
                            self.sincronizar_kit_inventario(sub_kit_actual, cod_real, cant, desc)
                            piezas_agregadas += 1
                        else:
                            m2 = re.match(r'^([A-Z0-9\.]+)\s+(\d+)\s+(.*)', linea)
                            if m2:
                                cant, desc = int(m2.group(2)), m2.group(3)[:100]
                                cod_real = registrar_en_inventario_y_obtener_codigo("N/A", desc)
                                ejecutar_consulta(
                                    "INSERT INTO plano_detalle (plano_id, pertenece_a, tipo, codigo_pieza, cantidad, descripcion) VALUES (?, ?, 'Parte', ?, ?, ?)",
                                    (plano_id, sub_kit_actual, cod_real, cant, desc)
                                )
                                self.sincronizar_kit_inventario(sub_kit_actual, cod_real, cant, desc)
                                piezas_agregadas += 1

            nombre_master = f"[PLANO] {codigo_plano} - {nombre_plano}"
            try:
                ejecutar_consulta("INSERT INTO kits (nombre) VALUES (?)", (nombre_master,))
                kit_id = ejecutar_consulta("SELECT id FROM kits WHERE nombre=?", (nombre_master,))[0][0]
            except sqlite3.IntegrityError:
                kit_id = ejecutar_consulta("SELECT id FROM kits WHERE nombre=?", (nombre_master,))[0][0]

            agrupado = ejecutar_consulta("SELECT codigo_pieza, SUM(cantidad) FROM plano_detalle WHERE plano_id=? GROUP BY codigo_pieza", (plano_id,))
            for c_pieza, suma_cant in agrupado:
                if not ejecutar_consulta("SELECT cantidad FROM kit_detalle WHERE kit_id=? AND codigo_producto=?", (kit_id, c_pieza)):
                    ejecutar_consulta("INSERT INTO kit_detalle (kit_id, codigo_producto, cantidad) VALUES (?, ?, ?)", (kit_id, c_pieza, suma_cant))

            self.after(0, lambda: self._finalizar_carga_pdf(nombre_plano, piezas_agregadas))

        except Exception as e:
            self.after(0, lambda: self._error_carga_pdf(str(e)))

    def _finalizar_carga_pdf(self, nombre_plano, piezas_agregadas):
        self.popup_carga.destroy()
        self.actualizar_lista_planos()
        self.callback_actualizar_main()
        messagebox.showinfo("Plano Procesado", f"Se importó el plano omitiendo la tornillería: {nombre_plano}\n✅ Partes y Kits generados: {piezas_agregadas}")

    def _error_carga_pdf(self, error):
        self.popup_carga.destroy()
        messagebox.showerror("Error al leer PDF", f"Hubo un problema al procesar el documento:\n{error}")

    def actualizar_lista_planos(self):
        for row in self.tabla_planos.get_children():
            self.tabla_planos.delete(row)
        for p in ejecutar_consulta("SELECT id, codigo, nombre FROM planos ORDER BY id DESC"):
            self.tabla_planos.insert("", "end", values=p)

    def seleccionar_plano(self, event):
        seleccion = self.tabla_planos.selection()
        if not seleccion:
            return
        self.plano_seleccionado_id = self.tabla_planos.item(seleccion[0])['values'][0]
        info = ejecutar_consulta("SELECT codigo, nombre, notas FROM planos WHERE id=?", (self.plano_seleccionado_id,))
        if info:
            self.codigo_plano_var.set(info[0][0] or "")
            self.nombre_plano_var.set(info[0][1])
            self.notas_text.delete("1.0", tk.END)
            self.notas_text.insert(tk.END, info[0][2] or "")
        self.actualizar_detalles()

    def actualizar_detalles(self):
        for row in self.tabla_detalles.get_children():
            self.tabla_detalles.delete(row)
        if not self.plano_seleccionado_id:
            return
        sub_kits = ejecutar_consulta("SELECT DISTINCT pertenece_a FROM plano_detalle WHERE plano_id=? ORDER BY pertenece_a", (self.plano_seleccionado_id,))
        for sub_kit in sub_kits:
            nombre_subkit = sub_kit[0]
            nodo_padre = self.tabla_detalles.insert("", "end", text=nombre_subkit, values=("", nombre_subkit, "Sub-Kit", "---", "", ""), open=True)
            detalles = ejecutar_consulta("SELECT id, pertenece_a, tipo, codigo_pieza, cantidad, descripcion FROM plano_detalle WHERE plano_id=? AND pertenece_a=?", (self.plano_seleccionado_id, nombre_subkit))
            for d in detalles:
                self.tabla_detalles.insert(nodo_padre, "end", text=" ↳", values=(d[0], d[1], d[2], limpiar_codigo_leido(d[3]), d[4], d[5]))
        self.limpiar_form_detalle()

    def guardar_info_plano(self):
        if not self.plano_seleccionado_id:
            return
        ejecutar_consulta("UPDATE planos SET nombre=?, codigo=?, notas=? WHERE id=?", (self.nombre_plano_var.get(), self.codigo_plano_var.get(), self.notas_text.get("1.0", tk.END).strip(), self.plano_seleccionado_id))
        self.actualizar_lista_planos()
        messagebox.showinfo("Éxito", "Información general guardada.")

    def eliminar_plano(self):
        if not self.plano_seleccionado_id:
            return
        if messagebox.askyesno("Confirmar", "¿Eliminar este plano y todo su listado de kits?"):
            ejecutar_consulta("DELETE FROM plano_detalle WHERE plano_id=?", (self.plano_seleccionado_id,))
            ejecutar_consulta("DELETE FROM planos WHERE id=?", (self.plano_seleccionado_id,))
            self.plano_seleccionado_id = None
            self.actualizar_lista_planos()
            self.actualizar_detalles()
            self.callback_actualizar_main()

    def seleccionar_detalle(self, event):
        seleccion = self.tabla_detalles.selection()
        if not seleccion:
            return
        item = self.tabla_detalles.item(seleccion[0])
        val = item['values']
        if not val or val[0] == "":
            self.detalle_pertenece_var.set(item['text'])
            self.detalle_id_var.set("")
            self.detalle_codigo_var.set("")
            self.detalle_cantidad_var.set(1)
            self.detalle_desc_var.set("")
            return
        padre_id = self.tabla_detalles.parent(seleccion[0])
        if padre_id:
            self.detalle_pertenece_var.set(self.tabla_detalles.item(padre_id)['text'])
        self.detalle_id_var.set(val[0])
        self.detalle_tipo_var.set(val[2])
        self.detalle_codigo_var.set(limpiar_codigo_leido(val[3]))
        self.detalle_cantidad_var.set(val[4])
        self.detalle_desc_var.set(val[5])

    def guardar_detalle(self):
        if not self.plano_seleccionado_id:
            return messagebox.showwarning("Aviso", "Selecciona un plano primero.")
        d_id = self.detalle_id_var.get()
        cod_real = registrar_en_inventario_y_obtener_codigo(self.detalle_codigo_var.get(), self.detalle_desc_var.get())
        if d_id:
            ejecutar_consulta(
                "UPDATE plano_detalle SET pertenece_a=?, tipo=?, codigo_pieza=?, cantidad=?, descripcion=? WHERE id=?",
                (self.detalle_pertenece_var.get(), self.detalle_tipo_var.get(), cod_real, self.detalle_cantidad_var.get(), self.detalle_desc_var.get(), d_id)
            )
        else:
            ejecutar_consulta(
                "INSERT INTO plano_detalle (plano_id, pertenece_a, tipo, codigo_pieza, cantidad, descripcion) VALUES (?, ?, ?, ?, ?, ?)",
                (self.plano_seleccionado_id, self.detalle_pertenece_var.get(), self.detalle_tipo_var.get(), cod_real, self.detalle_cantidad_var.get(), self.detalle_desc_var.get())
            )
            self.sincronizar_kit_inventario(self.detalle_pertenece_var.get(), cod_real, self.detalle_cantidad_var.get(), self.detalle_desc_var.get())
            self.callback_actualizar_main()
        self.actualizar_detalles()

    def eliminar_detalle(self):
        seleccion = self.tabla_detalles.selection()
        if not seleccion:
            return
        item = self.tabla_detalles.item(seleccion[0])
        d_id = self.detalle_id_var.get()
        if d_id:
            ejecutar_consulta("DELETE FROM plano_detalle WHERE id=?", (d_id,))
        else:
            if messagebox.askyesno("Confirmar", f"¿Eliminar el sub-kit '{item['text']}' y TODO su contenido interior?"):
                ejecutar_consulta("DELETE FROM plano_detalle WHERE plano_id=? AND pertenece_a=?", (self.plano_seleccionado_id, item['text']))
        self.actualizar_detalles()
        self.callback_actualizar_main()

    def limpiar_form_detalle(self):
        self.detalle_id_var.set("")
        self.detalle_codigo_var.set("")
        self.detalle_cantidad_var.set(1)
        self.detalle_desc_var.set("")

    def exportar_excel(self):
        if not self.plano_seleccionado_id:
            return
        if pd is None:
            return messagebox.showerror("Error", "Instala pandas y openpyxl.")
        archivo = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Archivo Excel", "*.xlsx")], initialfile=f"Plano_Desglose_{self.codigo_plano_var.get()}.xlsx")
        if not archivo:
            return
        datos = ejecutar_consulta("SELECT pertenece_a, tipo, codigo_pieza, cantidad, descripcion FROM plano_detalle WHERE plano_id=? ORDER BY pertenece_a, tipo", (self.plano_seleccionado_id,))
        df = pd.DataFrame(datos, columns=["Pertenece A (Sub-Kit)", "Clasificación", "Código de Pieza", "Cantidad", "Descripción"])
        with pd.ExcelWriter(archivo, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Listado BOM', index=False, startrow=5)
            hoja = writer.sheets['Listado BOM']
            hoja['A1'] = f"REPORTE DE INGENIERÍA: {self.nombre_plano_var.get()}"
            hoja['A2'] = f"CÓDIGO PRINCIPAL: {self.codigo_plano_var.get()}"
            hoja['A3'] = "NOTAS:"
            hoja['B3'] = self.notas_text.get("1.0", tk.END).strip()
        messagebox.showinfo("Éxito", f"Se exportó el desglose a:\n{archivo}")


# =========================================================
# MÓDULO: GESTIÓN DE KITS
# =========================================================
class VentanaKits(tk.Toplevel):
    def __init__(self, parent, callback_actualizar_main):
        super().__init__(parent)
        self.title("Gestión de Kits y Ensambles")
        self.geometry("900x650")
        self.configure(bg="#f4f4f4")

        try:
            self.logo_img = tk.PhotoImage(file=resource_path("logo_diemsa.png"))
            self.iconphoto(True, self.logo_img)
        except Exception:
            pass

        self.callback_actualizar_main = callback_actualizar_main

        self.nombre_kit_var = tk.StringVar()
        self.codigo_prod_var = tk.StringVar()
        self.cantidad_prod_var = tk.IntVar(value=1)
        self.kit_seleccionado_id = None

        self.crear_widgets()
        self.actualizar_lista_kits()

    def crear_widgets(self):
        frame_crear = tk.LabelFrame(self, text="Administración y Edición de Kits", bg="#f4f4f4", padx=10, pady=10)
        frame_crear.pack(fill="x", padx=10, pady=5)

        tk.Label(frame_crear, text="Nombre del Kit:", bg="#f4f4f4").grid(row=0, column=0, padx=5)
        tk.Entry(frame_crear, textvariable=self.nombre_kit_var, width=35).grid(row=0, column=1, padx=5)

        tk.Button(frame_crear, text="💾 Guardar Cambios", command=self.guardar_cambios_kit, bg="#FF9800", fg="white").grid(row=0, column=2, padx=5)
        tk.Button(frame_crear, text="Crear Nuevo Kit", command=self.crear_kit, bg="#4CAF50", fg="white").grid(row=0, column=3, padx=5)
        tk.Button(frame_crear, text="Eliminar Kit", command=self.eliminar_kit, bg="#f44336", fg="white").grid(row=0, column=4, padx=5)

        frame_lista = tk.Frame(self, bg="#f4f4f4")
        frame_lista.pack(fill="both", expand=True, padx=10, pady=5)
        self.tabla_kits = ttk.Treeview(frame_lista, columns=("id", "nombre"), show="headings", height=5)
        self.tabla_kits.heading("id", text="ID")
        self.tabla_kits.heading("nombre", text="Nombre del Kit")
        self.tabla_kits.column("id", width=50, anchor="center")
        self.tabla_kits.column("nombre", width=400)
        self.tabla_kits.pack(side="left", fill="both", expand=True)
        self.tabla_kits.bind("<<TreeviewSelect>>", self.seleccionar_kit)

        self.frame_detalles = tk.LabelFrame(self, text="Productos en el Kit Seleccionado (Doble clic para editar cantidad)", bg="#f4f4f4", padx=10, pady=10)
        self.frame_detalles.pack(fill="both", expand=True, padx=10, pady=5)

        controles_detalle = tk.Frame(self.frame_detalles, bg="#f4f4f4")
        controles_detalle.pack(fill="x", pady=5)
        tk.Label(controles_detalle, text="Cód. Producto:", bg="#f4f4f4").pack(side="left", padx=5)
        tk.Entry(controles_detalle, textvariable=self.codigo_prod_var, width=15).pack(side="left", padx=5)
        tk.Label(controles_detalle, text="Cantidad Req.:", bg="#f4f4f4").pack(side="left", padx=5)
        tk.Entry(controles_detalle, textvariable=self.cantidad_prod_var, width=8).pack(side="left", padx=5)

        tk.Button(controles_detalle, text="➕ Agregar/Actualizar Producto", command=self.agregar_producto_a_kit, bg="#2196F3", fg="white").pack(side="left", padx=10)
        tk.Button(controles_detalle, text="❌ Quitar Producto", command=self.quitar_producto_kit, bg="#f44336", fg="white").pack(side="left", padx=5)

        self.tabla_detalles = ttk.Treeview(self.frame_detalles, columns=("codigo", "nombre", "cantidad"), show="headings", height=6)
        self.tabla_detalles.heading("codigo", text="Código")
        self.tabla_detalles.heading("nombre", text="Producto")
        self.tabla_detalles.heading("cantidad", text="Cantidad Req.")
        self.tabla_detalles.column("codigo", width=150, anchor="center")
        self.tabla_detalles.column("nombre", width=300)
        self.tabla_detalles.column("cantidad", width=100, anchor="center")
        self.tabla_detalles.pack(fill="both", expand=True, pady=5)
        self.tabla_detalles.bind("<Double-1>", self.seleccionar_producto_detalle)

    def crear_kit(self):
        if not self.nombre_kit_var.get().strip():
            return
        try:
            ejecutar_consulta("INSERT INTO kits (nombre) VALUES (?)", (self.nombre_kit_var.get().strip(),))
            self.nombre_kit_var.set("")
            self.actualizar_lista_kits()
            self.callback_actualizar_main()
            messagebox.showinfo("Éxito", "Nuevo kit creado.")
        except Exception:
            messagebox.showwarning("Error", "Ya existe un kit con ese nombre.")

    def guardar_cambios_kit(self):
        if not self.kit_seleccionado_id:
            return messagebox.showwarning("Aviso", "Selecciona un kit para editar.")
        nuevo_nombre = self.nombre_kit_var.get().strip()
        if nuevo_nombre:
            try:
                ejecutar_consulta("UPDATE kits SET nombre=? WHERE id=?", (nuevo_nombre, self.kit_seleccionado_id))
                self.actualizar_lista_kits()
                self.callback_actualizar_main()
                messagebox.showinfo("Éxito", "Nombre del kit actualizado.")
            except Exception:
                messagebox.showwarning("Error", "Ese nombre ya existe en otro kit.")

    def eliminar_kit(self):
        if not self.kit_seleccionado_id:
            return
        if messagebox.askyesno("Confirmar", "¿Eliminar este kit y todos sus detalles?"):
            ejecutar_consulta("DELETE FROM kit_detalle WHERE kit_id = ?", (self.kit_seleccionado_id,))
            ejecutar_consulta("DELETE FROM kits WHERE id = ?", (self.kit_seleccionado_id,))
            self.kit_seleccionado_id = None
            self.nombre_kit_var.set("")
            self.actualizar_lista_kits()
            self.callback_actualizar_main()
            for row in self.tabla_detalles.get_children():
                self.tabla_detalles.delete(row)

    def actualizar_lista_kits(self):
        for row in self.tabla_kits.get_children():
            self.tabla_kits.delete(row)
        for k in ejecutar_consulta("SELECT * FROM kits"):
            self.tabla_kits.insert("", "end", values=k)

    def seleccionar_kit(self, event):
        seleccion = self.tabla_kits.selection()
        if not seleccion:
            return
        val = self.tabla_kits.item(seleccion[0])['values']
        self.kit_seleccionado_id = val[0]
        self.nombre_kit_var.set(val[1])
        self.frame_detalles.config(text=f"Productos en el Kit: {val[1]}")
        self.actualizar_detalles_kit()

    def seleccionar_producto_detalle(self, event):
        seleccion = self.tabla_detalles.selection()
        if not seleccion:
            return
        val = self.tabla_detalles.item(seleccion[0])['values']
        self.codigo_prod_var.set(limpiar_codigo_leido(val[0]))
        self.cantidad_prod_var.set(val[2])

    def agregar_producto_a_kit(self):
        if not self.kit_seleccionado_id:
            return messagebox.showwarning("Error", "Selecciona un kit de la lista.")
        codigo = limpiar_codigo_leido(self.codigo_prod_var.get())
        cantidad = self.cantidad_prod_var.get()
        if not ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo = ? LIMIT 1", (codigo,)):
            return messagebox.showwarning("Error", "El código no existe en el inventario general.")

        existe = ejecutar_consulta("SELECT cantidad FROM kit_detalle WHERE kit_id=? AND codigo_producto=?", (self.kit_seleccionado_id, codigo))
        if existe:
            ejecutar_consulta("UPDATE kit_detalle SET cantidad=? WHERE kit_id=? AND codigo_producto=?", (cantidad, self.kit_seleccionado_id, codigo))
        else:
            ejecutar_consulta("INSERT INTO kit_detalle (kit_id, codigo_producto, cantidad) VALUES (?, ?, ?)", (self.kit_seleccionado_id, codigo, cantidad))

        self.codigo_prod_var.set("")
        self.cantidad_prod_var.set(1)
        self.actualizar_detalles_kit()
        self.callback_actualizar_main()

    def quitar_producto_kit(self):
        codigo = limpiar_codigo_leido(self.codigo_prod_var.get())
        if not self.kit_seleccionado_id or not codigo:
            return
        ejecutar_consulta("DELETE FROM kit_detalle WHERE kit_id=? AND codigo_producto=?", (self.kit_seleccionado_id, codigo))
        self.codigo_prod_var.set("")
        self.cantidad_prod_var.set(1)
        self.actualizar_detalles_kit()
        self.callback_actualizar_main()

    def actualizar_detalles_kit(self):
        for row in self.tabla_detalles.get_children():
            self.tabla_detalles.delete(row)
        if not self.kit_seleccionado_id:
            return
        query = """SELECT i.codigo, i.nombre, k.cantidad FROM kit_detalle k JOIN inventario i ON k.codigo_producto = i.codigo WHERE k.kit_id = ? GROUP BY i.codigo"""
        for d in ejecutar_consulta(query, (self.kit_seleccionado_id,)):
            self.tabla_detalles.insert("", "end", values=(limpiar_codigo_leido(d[0]), d[1], d[2]))


# =========================================================
# MÓDULO: PUNTO DE VENTA Y ÓRDENES (ESCANEA Y AGREGA AL PEDIDO)
# =========================================================
class VentanaPedidos(tk.Toplevel):
    def __init__(self, parent, callback_actualizar_main):
        super().__init__(parent)
        self.title("Punto de Venta y Creación de Órdenes de Compra")
        self.geometry("1000x720")
        self.configure(bg="#f4f4f4")

        try:
            self.logo_img = tk.PhotoImage(file=resource_path("logo_diemsa.png"))
            self.iconphoto(True, self.logo_img)
        except Exception:
            pass

        self.callback_actualizar_main = callback_actualizar_main
        self.carrito = []
        self._timer_escaneo = None

        self.tipo_busqueda = tk.StringVar(value="Pieza Individual")
        self.busqueda_var = tk.StringVar()
        self.cantidad_var = tk.IntVar(value=1)

        self.tienda_origen_var = tk.StringVar(value="Tienda Principal")
        self.comprador_var = tk.StringVar(value="")

        self.crear_widgets()
        self.bind("<Key>", self._capturar_escaneo_global_pedido)
        self.after(150, self.enfocar_escaneo_pedido)

    def enfocar_escaneo_pedido(self):
        self.entry_buscar.config(bg="#E8F5E9")
        self.entry_buscar.bind("<FocusOut>", lambda e: self.entry_buscar.config(bg="white"))
        self.entry_buscar.focus_force()
        self.entry_buscar.select_range(0, tk.END)

    def crear_widgets(self):
        frame_buscador = tk.LabelFrame(self, text="Escáner Rápido de Etiquetas (Agrega directo al pedido)", bg="#f4f4f4", padx=10, pady=10)
        frame_buscador.pack(fill="x", padx=10, pady=5)

        tk.Label(frame_buscador, text="Tipo:", bg="#f4f4f4").grid(row=0, column=0, padx=5, pady=5)
        self.combo_tipo_pedido = ttk.Combobox(frame_buscador, textvariable=self.tipo_busqueda, values=["Pieza Individual", "Kit o Plano"], state="readonly", width=18)
        self.combo_tipo_pedido.grid(row=0, column=1, padx=5)

        tk.Label(frame_buscador, text="Código o Nombre:", bg="#f4f4f4").grid(row=0, column=2, padx=5)
        self.entry_buscar = tk.Entry(frame_buscador, textvariable=self.busqueda_var, width=38, font=("Arial", 11))
        self.entry_buscar.grid(row=0, column=3, padx=5)
        self.entry_buscar.bind("<KeyRelease>", self.mostrar_sugerencias)

        for tecla in ("<Return>", "<KP_Enter>", "<Tab>", "<Control-j>", "<Control-J>"):
            self.entry_buscar.bind(tecla, self._al_presionar_enter_escaner)

        tk.Label(frame_buscador, text="Cantidad:", bg="#f4f4f4").grid(row=0, column=4, padx=5)
        self.entry_cantidad_pedido = tk.Entry(frame_buscador, textvariable=self.cantidad_var, width=7, font=("Arial", 11))
        self.entry_cantidad_pedido.grid(row=0, column=5, padx=5)

        tk.Button(frame_buscador, text="➕ Agregar", command=self.agregar_al_carrito, bg="#2196F3", fg="white", font=("Arial", 9, "bold")).grid(row=0, column=6, padx=5)
        tk.Button(frame_buscador, text="🎯 Escáner", command=self.enfocar_escaneo_pedido, bg="#333", fg="white", font=("Arial", 9, "bold")).grid(row=0, column=7, padx=5)

        self.lbl_estado_escaneo = tk.Label(frame_buscador, text="🟢 Listo: escanea la etiqueta del producto para agregarlo a la lista.", bg="#f4f4f4", fg="#2E7D32", font=("Arial", 9, "bold"))
        self.lbl_estado_escaneo.grid(row=1, column=0, columnspan=8, sticky="w", padx=5, pady=(4, 0))

        self.lista_sugerencias = tk.Listbox(self, width=70, height=5, font=("Arial", 10))
        self.lista_sugerencias.bind("<<ListboxSelect>>", self.seleccionar_sugerencia)
        self.lista_sugerencias.place_forget()

        frame_carrito = tk.Frame(self, bg="#f4f4f4")
        frame_carrito.pack(fill="both", expand=True, padx=10, pady=5)

        self.tabla_carrito = ttk.Treeview(frame_carrito, columns=("tipo", "codigo", "descripcion", "cant"), show="headings", height=10)
        self.tabla_carrito.heading("tipo", text="Tipo")
        self.tabla_carrito.heading("codigo", text="Código / ID Kit")
        self.tabla_carrito.heading("descripcion", text="Descripción")
        self.tabla_carrito.heading("cant", text="Cantidad Req.")
        self.tabla_carrito.column("tipo", width=100, anchor="center")
        self.tabla_carrito.column("codigo", width=150, anchor="center")
        self.tabla_carrito.column("descripcion", width=500)
        self.tabla_carrito.column("cant", width=100, anchor="center")
        self.tabla_carrito.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(frame_carrito, orient=tk.VERTICAL, command=self.tabla_carrito.yview)
        self.tabla_carrito.configure(yscroll=scrollbar.set)
        scrollbar.pack(side="right", fill="y")

        frame_fin = tk.LabelFrame(self, text="Datos de la Orden de Compra", bg="#f4f4f4", padx=10, pady=10)
        frame_fin.pack(fill="x", padx=10, pady=10)

        tk.Button(frame_fin, text="❌ Quitar Seleccionado", command=self.quitar_del_carrito, bg="#f44336", fg="white").pack(anchor="ne", pady=5)

        tk.Label(frame_fin, text="Tienda / Sucursal de Origen:", bg="#f4f4f4", font=("Arial", 10)).pack(anchor="w")
        self.entry_tienda_pedido = tk.Entry(frame_fin, textvariable=self.tienda_origen_var, width=40, font=("Arial", 11))
        self.entry_tienda_pedido.pack(anchor="w", pady=2)

        tk.Label(frame_fin, text="Nombre del Comprador / Solicitante:", bg="#f4f4f4", font=("Arial", 10)).pack(anchor="w", pady=(10, 0))
        self.entry_comprador_pedido = tk.Entry(frame_fin, textvariable=self.comprador_var, width=40, font=("Arial", 11))
        self.entry_comprador_pedido.pack(anchor="w", pady=2)

        tk.Button(frame_fin, text="🛒 Confirmar Pedido, Descontar Stock e Imprimir", command=self.procesar_orden, bg="#FF9800", fg="white", font=("Arial", 14, "bold"), pady=10).pack(fill="x", pady=15)

    def _capturar_escaneo_global_pedido(self, event):
        widget_actual = self.focus_get()
        if widget_actual in (self.entry_buscar, self.entry_cantidad_pedido, self.entry_tienda_pedido, self.entry_comprador_pedido, self.combo_tipo_pedido):
            return
        if event.char and len(event.char) == 1 and event.char.isprintable():
            self._cancelar_timer_escaneo()
            self.entry_buscar.focus_force()
            self.busqueda_var.set(event.char)
            self.entry_buscar.icursor(tk.END)
            self.mostrar_sugerencias(event)
            return "break"

    def _cancelar_timer_escaneo(self):
        if self._timer_escaneo is not None:
            self.after_cancel(self._timer_escaneo)
            self._timer_escaneo = None

    def _al_presionar_enter_escaner(self, event):
        self._cancelar_timer_escaneo()
        if self.busqueda_var.get().strip():
            self.agregar_al_carrito()
        return "break"

    def _verificar_escaneo_sin_enter(self):
        self._timer_escaneo = None
        texto = limpiar_codigo_leido(self.busqueda_var.get())
        if len(texto) >= 2 and buscar_item_o_kit_por_codigo(texto):
            self.agregar_al_carrito()

    def mostrar_sugerencias(self, event):
        if event.keysym in ("Return", "KP_Enter", "Tab"):
            return

        self._cancelar_timer_escaneo()
        texto = limpiar_codigo_leido(self.busqueda_var.get())
        self.lista_sugerencias.delete(0, tk.END)

        if not texto:
            self.lista_sugerencias.place_forget()
            return

        self._timer_escaneo = self.after(150, self._verificar_escaneo_sin_enter)

        self.lista_sugerencias.place(x=310, y=85)
        self.lista_sugerencias.lift()

        tipo = "Kit o Plano" if texto.upper().startswith("KIT-") else self.tipo_busqueda.get()

        if tipo == "Pieza Individual":
            res = ejecutar_consulta(
                "SELECT codigo, nombre, SUM(cantidad) FROM inventario WHERE codigo NOT LIKE 'KIT-%' AND (codigo LIKE ? OR nombre LIKE ?) GROUP BY codigo LIMIT 6",
                (f"%{texto}%", f"%{texto}%")
            )
            if not res:
                self.lista_sugerencias.insert(tk.END, "No se encontraron resultados.")
            for c, n, cant in res:
                self.lista_sugerencias.insert(tk.END, f"{limpiar_codigo_leido(c)} | {n} | Disp: {cant or 0}")
        else:
            texto_kit = texto.upper().replace("KIT-", "")
            res = ejecutar_consulta("SELECT id, nombre FROM kits WHERE CAST(id AS TEXT) = ? OR nombre LIKE ? LIMIT 6", (texto_kit, f"%{texto}%"))
            if not res:
                self.lista_sugerencias.insert(tk.END, "No se encontraron kits.")
            for kid, n in res:
                self.lista_sugerencias.insert(tk.END, f"KIT-{kid} | {n}")

    def seleccionar_sugerencia(self, event):
        if not self.lista_sugerencias.curselection():
            return
        seleccion = self.lista_sugerencias.get(self.lista_sugerencias.curselection())
        if "No se encontraron" in seleccion:
            return

        self._cancelar_timer_escaneo()
        codigo = limpiar_codigo_leido(seleccion.split(" | ")[0])
        self.busqueda_var.set(codigo)
        self.lista_sugerencias.place_forget()
        self.cantidad_var.set(1)
        self.agregar_al_carrito()

    def _insertar_o_sumar_carrito(self, tipo, codigo, nombre, cantidad, kit_id=None):
        codigo = limpiar_codigo_leido(codigo)
        for idx, item in enumerate(self.carrito):
            if item['tipo'] == tipo and str(item['codigo']).upper() == str(codigo).upper():
                item['cant'] += cantidad
                row_id = self.tabla_carrito.get_children()[idx]
                self.tabla_carrito.item(row_id, values=(tipo, codigo, nombre, item['cant']))
                self.tabla_carrito.selection_set(row_id)
                self.tabla_carrito.see(row_id)
                self.lbl_estado_escaneo.config(text=f"✅ Agregado al pedido: [{codigo}] {nombre} → Cantidad en lista: {item['cant']}", fg="#2E7D32")
                return

        nuevo = {'tipo': tipo, 'codigo': codigo, 'nombre': nombre, 'cant': cantidad}
        if kit_id is not None:
            nuevo['kit_id'] = kit_id
        self.carrito.append(nuevo)
        row_id = self.tabla_carrito.insert("", "end", values=(tipo, codigo, nombre, cantidad))
        self.tabla_carrito.selection_set(row_id)
        self.tabla_carrito.see(row_id)
        self.lbl_estado_escaneo.config(text=f"✅ Agregado al pedido: [{codigo}] {nombre} (Cant: {cantidad})", fg="#2E7D32")

    def agregar_al_carrito(self):
        self._cancelar_timer_escaneo()
        self.lista_sugerencias.place_forget()
        busqueda = limpiar_codigo_leido(self.busqueda_var.get())
        try:
            cantidad = int(self.cantidad_var.get())
        except Exception:
            cantidad = 1

        if not busqueda or cantidad <= 0:
            self.enfocar_escaneo_pedido()
            return messagebox.showwarning("Error", "Ingresa un producto válido y cantidad mayor a 0.")

        encontrado = buscar_item_o_kit_por_codigo(busqueda)
        if not encontrado:
            if self.tipo_busqueda.get() == "Pieza Individual":
                res_nom = ejecutar_consulta("SELECT codigo, nombre FROM inventario WHERE codigo NOT LIKE 'KIT-%' AND nombre LIKE ? LIMIT 1", (f"%{busqueda}%",))
                if res_nom:
                    encontrado = ("pieza", limpiar_codigo_leido(res_nom[0][0]), res_nom[0][1])
            else:
                res_kit = ejecutar_consulta("SELECT id, nombre FROM kits WHERE nombre LIKE ? LIMIT 1", (f"%{busqueda}%",))
                if res_kit:
                    encontrado = ("kit", f"KIT-{res_kit[0][0]}", res_kit[0][1])

        if not encontrado:
            self.lbl_estado_escaneo.config(text=f"❌ Código leído [{busqueda}] no existe en inventario.", fg="#C62828")
            self.busqueda_var.set("")
            self.enfocar_escaneo_pedido()
            return messagebox.showerror("Código no encontrado", f"Se leyó el código: {busqueda}\n\nNo está registrado en el inventario.")

        clase, cod_real, nom_real = encontrado
        if clase == "pieza":
            self._insertar_o_sumar_carrito('Pieza', cod_real, nom_real, cantidad)
        else:
            kit_id = int(cod_real.replace("KIT-", ""))
            self._insertar_o_sumar_carrito('Kit', cod_real, nom_real, cantidad, kit_id=kit_id)

        self.bell()
        self.busqueda_var.set("")
        self.cantidad_var.set(1)
        self.enfocar_escaneo_pedido()

    def quitar_del_carrito(self):
        seleccion = self.tabla_carrito.selection()
        if not seleccion:
            return
        idx = self.tabla_carrito.index(seleccion[0])
        del self.carrito[idx]
        self.tabla_carrito.delete(seleccion[0])
        self.enfocar_escaneo_pedido()

    def procesar_orden(self):
        if not self.carrito:
            return messagebox.showwarning("Error", "El carrito está vacío.")
        tienda = self.tienda_origen_var.get().strip()
        comprador = self.comprador_var.get().strip()
        if not tienda or not comprador:
            return messagebox.showwarning("Error", "Ingresa tienda y comprador.")

        necesidades = {}
        for item in self.carrito:
            if item['tipo'] == 'Kit':
                detalles = ejecutar_consulta("SELECT codigo_producto, cantidad FROM kit_detalle WHERE kit_id=?", (item['kit_id'],))
                if not detalles:
                    return messagebox.showerror("Error", f"El kit '{item['nombre']}' no tiene piezas asignadas.")
                for comp_cod, comp_cant in detalles:
                    necesidades[comp_cod] = necesidades.get(comp_cod, 0) + (comp_cant * item['cant'])
            else:
                necesidades[item['codigo']] = necesidades.get(item['codigo'], 0) + item['cant']

        for cod, cant_req in necesidades.items():
            stock = ejecutar_consulta("SELECT SUM(cantidad), nombre FROM inventario WHERE codigo = ? AND tienda = ? AND estado = 'Buen estado'", (cod, tienda))
            cantidad_actual = stock[0][0] if stock and stock[0][0] is not None else 0

            if cantidad_actual < cant_req:
                nom_ref = ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo = ? LIMIT 1", (cod,))
                n = nom_ref[0][0] if nom_ref else cod

                otro_stock = ejecutar_consulta("SELECT tienda, SUM(cantidad) FROM inventario WHERE codigo = ? AND estado = 'Buen estado' AND cantidad > 0 GROUP BY tienda", (cod,))

                msg = f"Stock insuficiente para '{n}' ({cod}) en la sucursal '{tienda}'.\n\n"
                msg += f"Requieres: {cant_req}\n"
                msg += f"Tienes en {tienda}: {cantidad_actual}\n\n"

                if otro_stock:
                    msg += "¡Aviso! SÍ tienes inventario en estas ubicaciones:\n"
                    for t, c in otro_stock:
                        msg += f" - {t}: {c} unidades\n"
                    msg += "\nPor favor, cambia la 'Tienda de Origen' en la parte inferior de la ventana."
                else:
                    msg += "No tienes stock suficiente en ninguna sucursal registrada."

                return messagebox.showerror("Alerta de Stock Inteligente", msg)

        for cod, cant_req in necesidades.items():
            stock_actual = ejecutar_consulta("SELECT cantidad FROM inventario WHERE codigo = ? AND tienda = ? AND estado = 'Buen estado'", (cod, tienda))[0][0]
            ejecutar_consulta("UPDATE inventario SET cantidad = ? WHERE codigo = ? AND tienda = ? AND estado = 'Buen estado'", (stock_actual - cant_req, cod, tienda))

        self.generar_documento_html(comprador, tienda)

        self.carrito.clear()
        self.tabla_carrito.delete(*self.tabla_carrito.get_children())
        self.callback_actualizar_main()
        messagebox.showinfo("Pedido Completado", "El stock ha sido descontado y la orden generada.")
        self.destroy()

    def generar_documento_html(self, comprador, tienda):
        fecha_actual = datetime.date.today().strftime('%d/%m/%Y')
        fecha_hora = datetime.datetime.now().strftime('%d/%m/%Y %H:%M')
        folio = random.randint(10000, 99999)
        oc_num = f"OC 6-2-5060584-{random.randint(100000,999999)}"

        output_dir = get_app_dir()
        nombre_archivo = os.path.join(output_dir, f"Orden_Compra_{folio}.html")
        ruta_barcode = os.path.join(output_dir, f"codigo_orden_{folio}")

        if barcode is not None:
            try:
                codigo_barras = barcode.get('code128', str(folio), writer=ImageWriter())
                codigo_barras.save(ruta_barcode)
            except Exception:
                pass

        logo_b64 = ""
        ruta_logo = resource_path("logo_diemsa.png")
        if os.path.exists(ruta_logo):
            with open(ruta_logo, "rb") as img_file:
                logo_b64 = "data:image/png;base64," + base64.b64encode(img_file.read()).decode('utf-8')

        barcode_b64 = ""
        ruta_barcode_completa = f"{ruta_barcode}.png"
        if os.path.exists(ruta_barcode_completa):
            with open(ruta_barcode_completa, "rb") as img_file:
                barcode_b64 = "data:image/png;base64," + base64.b64encode(img_file.read()).decode('utf-8')

        filas_html = ""
        total_articulos = 0
        for i, item in enumerate(self.carrito, 1):
            codigo = limpiar_codigo_leido(item['codigo'])
            filas_html += f"<tr><td>{i}</td><td>{codigo}</td><td>{item['nombre']}</td><td>DIEMSA</td><td>{item['cant']}</td></tr>"
            total_articulos += item['cant']

        html_content = f"""
        <html>
        <head>
            <meta charset="UTF-8"><title>Orden de Compra {folio}</title>
            <style>
                body {{ font-family: 'Arial', sans-serif; font-size: 11px; margin: 20px; }}
                .header-container {{ display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px; border-bottom: 2px solid #000; padding-bottom: 10px; }}
                .header-logo {{ height: 60px; }}
                .header-title {{ text-align: center; margin: 0; font-size: 18px; flex-grow: 1; }}
                .header-barcode {{ height: 60px; }}
                .header-table {{ width: 100%; font-size: 10px; margin-bottom: 20px; }}
                .header-table td {{ padding: 3px; }}
                .main-table {{ width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 11px; }}
                .main-table th, .main-table td {{ border: 1px solid #000; padding: 6px; text-align: left; }}
                .main-table th {{ background-color: #f2f2f2; }}
                .btn-print {{ margin-top: 30px; padding: 10px 20px; font-size: 14px; cursor: pointer; background-color: #4CAF50; color: white; border: none; border-radius: 5px; }}
                @media print {{ .btn-print {{ display: none; }} }}
            </style>
        </head>
        <body>
            <div class="header-container">
                <img src="{logo_b64}" class="header-logo" alt="Logo Diemsa">
                <h2 class="header-title">FORMATO DE ORDEN DE COMPRA</h2>
                <img src="{barcode_b64}" class="header-barcode" alt="Codigo Barras Orden">
            </div>
            <table class="header-table">
                <tr><td><b>ORDEN DE COMPRA:</b> {oc_num}</td><td><b>FECHA DE ENTREGA:</b> {fecha_actual}</td></tr>
                <tr><td><b>PROVEEDOR:</b> (323) MOBILIARIO DIEMSA MR SA DE CV</td><td><b>BOD / CENTRO ENTREGA:</b> 98 - TIENDAS NUEVAS</td></tr>
                <tr><td><b>TIPO DE PEDIDO:</b> TIENDAS NUEVAS</td><td><b>FOLIO:</b> {folio}</td></tr>
                <tr><td><b>COMPRADOR:</b> {comprador}</td><td><b>TIENDA:</b> {tienda}</td></tr>
                <tr><td><b>FECHA:</b> {fecha_hora}</td><td></td></tr>
            </table>
            <table class="main-table">
                <tr><th>No.</th><th>Código</th><th>Descripción</th><th>Marca</th><th>Cant.</th></tr>
                {filas_html}
                <tr><td colspan="4" style="text-align: right;"><b>TOTAL ARTÍCULOS:</b></td><td><b>{total_articulos}</b></td></tr>
            </table>
            <center><button class="btn-print" onclick="window.print()">🖨️ Imprimir Formato a PDF</button></center>
        </body></html>
        """
        with open(nombre_archivo, "w", encoding="utf-8") as file:
            file.write(html_content)
        webbrowser.open("file:///" + os.path.abspath(nombre_archivo).replace("\\", "/"))


# =========================================================
# APP PRINCIPAL (INVENTARIO: AUTORRELLENA CÓDIGO Y NOMBRE)
# =========================================================
class AppInventario:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Almacén - Mobiliaria")
        self.root.geometry("1200x760")
        self.root.configure(bg="#f4f4f4")

        try:
            self.logo_img = tk.PhotoImage(file=resource_path("logo_diemsa.png"))
            self.root.iconphoto(True, self.logo_img)
        except Exception:
            pass

        sanear_base_de_datos()

        self.codigo_var = tk.StringVar()
        self.nombre_var = tk.StringVar()
        self.tienda_var = tk.StringVar(value="Tienda Principal")
        self.cantidad_var = tk.IntVar(value=1)
        self.estado_var = tk.StringVar(value="Buen estado")
        self.busqueda_var = tk.StringVar()
        self.escaneo_rapido_var = tk.BooleanVar(value=True)
        self._timer_escaneo_main = None
        self._scan_completado = False

        self.codigos_recientes = set()

        self.crear_widgets()
        self.root.bind("<Key>", self._capturar_escaneo_global_main)
        self.actualizar_tabla()

    def crear_widgets(self):
        frame_modulos = tk.Frame(self.root, bg="#333", pady=5)
        frame_modulos.pack(fill="x")

        tk.Button(frame_modulos, text="📦 Gestionar Kits", command=self.abrir_kits, bg="#9C27B0", fg="white", font=("Arial", 10, "bold")).pack(side="left", padx=10, pady=5)
        tk.Button(frame_modulos, text="🛒 Hacer Pedido", command=self.abrir_pedidos, bg="#FF9800", fg="white", font=("Arial", 10, "bold")).pack(side="left", padx=10, pady=5)
        tk.Button(frame_modulos, text="📥 Importar Excel", command=self.importar_excel_inteligente, bg="#4CAF50", fg="white", font=("Arial", 10, "bold")).pack(side="left", padx=10, pady=5)
        tk.Button(frame_modulos, text="🖨️ Generar Códigos de Barras", command=self.generar_barcodes, bg="#2196F3", fg="white", font=("Arial", 10, "bold")).pack(side="left", padx=10, pady=5)
        tk.Button(frame_modulos, text="📐 Planos de Ingeniería", command=self.abrir_planos, bg="#E91E63", fg="white", font=("Arial", 10, "bold")).pack(side="left", padx=10, pady=5)

        tk.Button(frame_modulos, text="🗑️ Limpiar Todo", command=self.limpiar_todo_inventario, bg="#D32F2F", fg="white", font=("Arial", 10, "bold")).pack(side="right", padx=10, pady=5)

        frame_busqueda = tk.Frame(self.root, bg="#444", pady=10, padx=10)
        frame_busqueda.pack(fill="x")
        tk.Label(frame_busqueda, text="🔍 Buscar (Código/Nombre):", bg="#444", fg="white", font=("Arial", 10, "bold")).pack(side="left", padx=5)

        self.entry_busqueda_main = tk.Entry(frame_busqueda, textvariable=self.busqueda_var, width=30, font=("Arial", 10))
        self.entry_busqueda_main.pack(side="left", padx=5)
        self.entry_busqueda_main.bind("<KeyRelease>", self.mostrar_sugerencias_main)
        self.entry_busqueda_main.bind("<Return>", lambda event: self.buscar_en_tabla())

        tk.Button(frame_busqueda, text="Buscar", command=self.buscar_en_tabla, bg="#2196F3", fg="white").pack(side="left", padx=5)
        tk.Button(frame_busqueda, text="Mostrar Todo", command=self.mostrar_todo, bg="#607D8B", fg="white").pack(side="left", padx=5)

        self.lista_sugerencias_main = tk.Listbox(self.root, width=60, height=6, font=("Arial", 10))
        self.lista_sugerencias_main.bind("<<ListboxSelect>>", self.seleccionar_sugerencia_main)
        self.lista_sugerencias_main.place_forget()

        frame_form = tk.LabelFrame(self.root, text="Registro y Movimientos Físicos", bg="#f4f4f4", padx=10, pady=10)
        frame_form.pack(fill="x", padx=10, pady=10)

        tk.Label(frame_form, text="Código de Barras:", bg="#f4f4f4").grid(row=0, column=0, sticky="w", pady=5)
        self.entry_codigo = tk.Entry(frame_form, textvariable=self.codigo_var, width=25, font=("Arial", 12))
        self.entry_codigo.grid(row=0, column=1, padx=5, pady=5)
        self.entry_codigo.bind("<KeyPress>", self._preparar_nuevo_escaneo_en_entry)
        self.entry_codigo.bind("<KeyRelease>", self._al_escribir_codigo_main)
        for tecla in ("<Return>", "<KP_Enter>", "<Tab>", "<Control-j>", "<Control-J>"):
            self.entry_codigo.bind(tecla, self.autocompletar_por_codigo)

        tk.Label(frame_form, text="Cód. Tienda / Sucursal:", bg="#f4f4f4").grid(row=0, column=2, sticky="w", padx=10, pady=5)
        self.entry_tienda = tk.Entry(frame_form, textvariable=self.tienda_var, width=20)
        self.entry_tienda.grid(row=0, column=3, sticky="w", padx=5, pady=5)

        tk.Label(frame_form, text="Nombre del Mueble:", bg="#f4f4f4").grid(row=1, column=0, sticky="w", pady=5)
        self.entry_nombre = tk.Entry(frame_form, textvariable=self.nombre_var, width=32)
        self.entry_nombre.grid(row=1, column=1, padx=5, pady=5)
        self.entry_nombre.bind("<Return>", lambda e: self.registrar_nuevo())

        tk.Label(frame_form, text="Estado actual:", bg="#f4f4f4").grid(row=1, column=2, sticky="w", padx=10, pady=5)
        self.combo_estado = ttk.Combobox(frame_form, textvariable=self.estado_var, values=["Buen estado", "Procesando", "En reparación", "Dañado"], state="readonly", width=17)
        self.combo_estado.grid(row=1, column=3, sticky="w", padx=5, pady=5)

        tk.Label(frame_form, text="Cantidad:", bg="#f4f4f4").grid(row=2, column=0, sticky="w", pady=5)
        self.entry_cantidad = tk.Entry(frame_form, textvariable=self.cantidad_var, width=10)
        self.entry_cantidad.grid(row=2, column=1, sticky="w", padx=5, pady=5)

        frame_escaner_ctrl = tk.Frame(frame_form, bg="#f4f4f4")
        frame_escaner_ctrl.grid(row=2, column=2, columnspan=2, sticky="e", padx=5)
        tk.Checkbutton(
            frame_escaner_ctrl,
            text="⚡ Auto-sumar (+1) al escanear",
            variable=self.escaneo_rapido_var,
            command=self.enfocar_escaner,
            bg="#f4f4f4",
            font=("Arial", 9, "bold"),
            fg="#2E7D32"
        ).pack(side="left", padx=8)
        tk.Button(frame_escaner_ctrl, text="🎯 Modo Escáner", command=self.enfocar_escaner, bg="#333", fg="white").pack(side="left")

        self.lbl_estado_main = tk.Label(frame_form, text="🟢 Escáner activo: autorrellena código y nombre del mobiliario/kit al escanear.", bg="#f4f4f4", fg="#2E7D32", font=("Arial", 9, "bold"))
        self.lbl_estado_main.grid(row=3, column=0, columnspan=4, sticky="w", pady=(4, 0))

        frame_botones = tk.Frame(frame_form, bg="#f4f4f4")
        frame_botones.grid(row=4, column=0, columnspan=4, pady=12)
        tk.Button(frame_botones, text="Registrar Nuevo", command=self.registrar_nuevo, bg="#4CAF50", fg="white").pack(side="left", padx=5)
        tk.Button(frame_botones, text="💾 Guardar Cambios", command=self.guardar_cambios, bg="#9C27B0", fg="white").pack(side="left", padx=5)
        tk.Button(frame_botones, text="Entrada (+)", command=self.entrada_stock, bg="#2196F3", fg="white").pack(side="left", padx=5)
        tk.Button(frame_botones, text="Salida (-)", command=self.salida_stock, bg="#f44336", fg="white").pack(side="left", padx=5)
        tk.Button(frame_botones, text="Limpiar", command=self.limpiar_campos).pack(side="left", padx=5)

        frame_tabla = tk.Frame(self.root)
        frame_tabla.pack(fill="both", expand=True, padx=10, pady=5)

        columnas = ("codigo", "nombre", "cantidad", "estado", "tienda")
        self.tabla = ttk.Treeview(frame_tabla, columns=columnas, show="tree headings", selectmode="browse")

        self.tabla.tag_configure("reciente", background="#D4EDDA")

        self.tabla.heading("#0", text="")
        self.tabla.heading("codigo", text="Código")
        self.tabla.heading("nombre", text="Mobiliario / Kit")
        self.tabla.heading("cantidad", text="Stock Físico / Armable")
        self.tabla.heading("estado", text="Estado")
        self.tabla.heading("tienda", text="Tienda")
        self.tabla.column("#0", width=30, stretch=tk.NO)
        self.tabla.column("codigo", width=130, anchor="center")
        self.tabla.column("nombre", width=350)
        self.tabla.column("cantidad", width=130, anchor="center")
        self.tabla.column("estado", width=120, anchor="center")
        self.tabla.column("tienda", width=110, anchor="center")
        self.tabla.bind("<Double-1>", self.cargar_datos)

        scrollbar = ttk.Scrollbar(frame_tabla, orient=tk.VERTICAL, command=self.tabla.yview)
        self.tabla.configure(yscroll=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.tabla.pack(side="left", fill="both", expand=True)

        self.enfocar_escaner()

    def _preparar_nuevo_escaneo_en_entry(self, event):
        if not self._scan_completado:
            return
        if event.keysym in ("Return", "KP_Enter", "Tab", "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R"):
            return
        self._scan_completado = False
        if event.char and len(event.char) == 1 and event.char.isprintable():
            self.codigo_var.set("")
            self.nombre_var.set("")

    def _capturar_escaneo_global_main(self, event):
        widget_actual = self.root.focus_get()
        if widget_actual is not None and widget_actual.winfo_toplevel() != self.root:
            return
        if widget_actual in (self.entry_codigo, self.entry_nombre, self.entry_tienda, self.entry_cantidad, self.entry_busqueda_main, self.combo_estado):
            return
        if event.char and len(event.char) == 1 and event.char.isprintable():
            self._cancelar_timer_escaneo_main()
            self._scan_completado = False
            self.entry_codigo.focus_force()
            self.codigo_var.set(event.char)
            self.nombre_var.set("")
            self.entry_codigo.icursor(tk.END)
            self._al_escribir_codigo_main(event)
            return "break"

    def limpiar_todo_inventario(self):
        respuesta1 = messagebox.askyesno("⚠️ ADVERTENCIA CRÍTICA", "¿Estás completamente seguro de querer ELIMINAR TODO el inventario, kits y planos de la base de datos?\n\nEsta acción no se puede deshacer.")
        if not respuesta1:
            return

        respuesta2 = messagebox.askyesno("⚠️ CONFIRMACIÓN FINAL", "Estás a punto de vaciar por completo el sistema Diemsa.\n\n¿Deseas proceder con el borrado total?")
        if not respuesta2:
            return

        try:
            with conectar_db() as conexion:
                cursor = conexion.cursor()
                cursor.execute("DELETE FROM inventario")
                cursor.execute("DELETE FROM kit_detalle")
                cursor.execute("DELETE FROM kits")
                cursor.execute("DELETE FROM plano_detalle")
                cursor.execute("DELETE FROM planos")
                conexion.commit()

            self.codigos_recientes.clear()
            self.actualizar_tabla()
            messagebox.showinfo("Inventario Limpio", "Se ha vaciado todo el sistema correctamente. La base de datos está limpia.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo limpiar la base de datos:\n{e}")

    def mostrar_sugerencias_main(self, event):
        texto = limpiar_codigo_leido(self.busqueda_var.get())
        self.lista_sugerencias_main.delete(0, tk.END)

        if not texto:
            self.lista_sugerencias_main.place_forget()
            self.actualizar_tabla()
            return

        self.lista_sugerencias_main.place(x=200, y=95)
        self.lista_sugerencias_main.lift()

        res_inv = ejecutar_consulta("SELECT codigo, nombre FROM inventario WHERE codigo NOT LIKE 'KIT-%' AND (codigo LIKE ? OR nombre LIKE ?) GROUP BY codigo LIMIT 5", (f"%{texto}%", f"%{texto}%"))
        res_kits = ejecutar_consulta("SELECT id, nombre FROM kits WHERE CAST(id AS TEXT) LIKE ? OR nombre LIKE ? LIMIT 5", (f"%{texto}%", f"%{texto}%"))

        if not res_inv and not res_kits:
            self.lista_sugerencias_main.insert(tk.END, "No se encontraron resultados.")
            return

        for c, n in res_inv:
            self.lista_sugerencias_main.insert(tk.END, f"{limpiar_codigo_leido(c)} | {n}")
        for kid, n in res_kits:
            self.lista_sugerencias_main.insert(tk.END, f"KIT-{kid} | {n}")

    def seleccionar_sugerencia_main(self, event):
        if not self.lista_sugerencias_main.curselection():
            return
        seleccion = self.lista_sugerencias_main.get(self.lista_sugerencias_main.curselection())
        if "No se encontraron" in seleccion:
            return

        codigo = limpiar_codigo_leido(seleccion.split(" | ")[0])
        self.busqueda_var.set(codigo)
        self.lista_sugerencias_main.place_forget()
        self.buscar_en_tabla()

    def abrir_kits(self):
        VentanaKits(self.root, self.actualizar_tabla)

    def abrir_pedidos(self):
        VentanaPedidos(self.root, self.actualizar_tabla)

    def abrir_planos(self):
        VentanaPlanos(self.root, self.actualizar_tabla)

    def importar_excel_inteligente(self):
        if pd is None:
            return messagebox.showerror("Error", "Instala pandas y openpyxl.")
        archivo = filedialog.askopenfilename(filetypes=[("Todos los archivos", "*.*"), ("Archivos Excel", "*.xlsx *.xls *.xlsm *.csv")])
        if not archivo:
            return

        self.popup_carga = tk.Toplevel(self.root)
        self.popup_carga.title("Procesando Excel...")
        self.popup_carga.geometry("350x120")
        self.popup_carga.configure(bg="#ffffff")
        self.popup_carga.grab_set()

        tk.Label(self.popup_carga, text="Analizando Excel", font=("Arial", 11, "bold"), bg="#ffffff").pack(pady=10)
        progreso = ttk.Progressbar(self.popup_carga, mode='indeterminate', length=250)
        progreso.pack(pady=10)
        progreso.start(15)

        threading.Thread(target=self._procesar_excel_en_hilo, args=(archivo,)).start()

    def _procesar_excel_en_hilo(self, archivo):
        try:
            # Leer todo como texto exacto (dtype=str, keep_default_na=False) para que Excel no agregue '.0'
            if archivo.lower().endswith('.csv'):
                dict_dfs = {'Hoja1': pd.read_csv(archivo, dtype=str, keep_default_na=False)}
            else:
                dict_dfs = pd.read_excel(archivo, sheet_name=None, dtype=str, keep_default_na=False)

            articulos_procesados = 0
            piezas_kit_procesadas = 0
            hojas_validas = 0
            codigos_importados = set()

            for nombre_hoja, df in dict_dfs.items():
                col_kit = col_cod = col_nom = col_cant = None

                for c in df.columns:
                    c_lower = str(c).lower().strip()
                    if not col_kit and any(x in c_lower for x in ['kit', 'pertenece', 'ensamble', 'padre', 'mueble', 'agrupador', 'familia']):
                        col_kit = c
                    elif not col_cod and any(x in c_lower for x in ['cod', 'código', 'codigo', 'id', 'clave', 'artículo', 'articulo', 'parte', 'sku', 'barcode', 'barras', 'modelo', 'ref']):
                        col_cod = c
                    elif not col_nom and any(x in c_lower for x in ['nom', 'descrip', 'producto', 'material', 'pieza']):
                        col_nom = c
                    elif not col_cant and any(x in c_lower for x in ['cant', 'stock', 'existencia', 'total', 'req', 'uso']):
                        col_cant = c

                if col_kit and col_cod and col_nom:
                    df[col_kit] = df[col_kit].replace("", pd.NA).ffill().fillna("")

                    for _, row in df.iterrows():
                        nombre_kit = str(row[col_kit]).strip()
                        codigo = limpiar_codigo_leido(row[col_cod])
                        nombre = str(row[col_nom]).strip()

                        if not codigo or not nombre or codigo.lower() in ['cod', 'codigo', 'código', 'nan', 'none'] or nombre_kit.lower() in ['nan', 'none', '']:
                            continue

                        try:
                            val_cant = str(row[col_cant]).strip() if col_cant else "1"
                            cantidad = int(float(val_cant)) if val_cant and val_cant.lower() != 'nan' else 1
                        except Exception:
                            cantidad = 1

                        nombre_kit_real = nombre_kit if nombre_kit.upper().startswith("KIT") else f"KIT: {nombre_kit}"
                        try:
                            ejecutar_consulta("INSERT INTO kits (nombre) VALUES (?)", (nombre_kit_real,))
                            kit_id = ejecutar_consulta("SELECT id FROM kits WHERE nombre = ?", (nombre_kit_real,))[0][0]
                        except sqlite3.IntegrityError:
                            kit_id = ejecutar_consulta("SELECT id FROM kits WHERE nombre = ?", (nombre_kit_real,))[0][0]

                        res = ejecutar_consulta("SELECT codigo FROM inventario WHERE codigo = ? LIMIT 1", (codigo,))
                        if not res:
                            ejecutar_consulta("INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, 'Tienda Principal', 0, 'Buen estado')", (codigo, nombre))

                        rel = ejecutar_consulta("SELECT cantidad FROM kit_detalle WHERE kit_id=? AND codigo_producto=?", (kit_id, codigo))
                        if rel:
                            ejecutar_consulta("UPDATE kit_detalle SET cantidad=? WHERE kit_id=? AND codigo_producto=?", (cantidad, kit_id, codigo))
                        else:
                            ejecutar_consulta("INSERT INTO kit_detalle (kit_id, codigo_producto, cantidad) VALUES (?, ?, ?)", (kit_id, codigo, cantidad))

                        codigos_importados.add(f"KIT-{kit_id}")
                        piezas_kit_procesadas += 1
                    hojas_validas += 1

                elif col_cod and col_nom:
                    for _, row in df.iterrows():
                        codigo = limpiar_codigo_leido(row[col_cod])
                        nombre = str(row[col_nom]).strip()

                        if not codigo or not nombre or codigo.lower() in ['cod', 'codigo', 'código', 'nan', 'none'] or nombre.lower() in ['nan', 'none']:
                            continue

                        try:
                            val_cant = str(row[col_cant]).strip() if col_cant else "0"
                            cantidad = int(float(val_cant)) if val_cant and val_cant.lower() != 'nan' else 0
                        except Exception:
                            cantidad = 0

                        res = ejecutar_consulta("SELECT cantidad FROM inventario WHERE codigo = ? AND tienda = 'Tienda Principal' AND estado = 'Buen estado'", (codigo,))
                        if res:
                            ejecutar_consulta(
                                "UPDATE inventario SET cantidad = ?, nombre = ? WHERE codigo = ? AND tienda = 'Tienda Principal' AND estado = 'Buen estado'",
                                (res[0][0] + cantidad, nombre, codigo)
                            )
                        else:
                            ejecutar_consulta(
                                "INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, 'Tienda Principal', ?, 'Buen estado')",
                                (codigo, nombre, cantidad)
                            )

                        codigos_importados.add(codigo)
                        articulos_procesados += 1
                    hojas_validas += 1

            self.root.after(0, lambda: self._finalizar_carga_excel(hojas_validas, articulos_procesados, piezas_kit_procesadas, codigos_importados))

        except Exception as e:
            self.root.after(0, lambda: self._error_carga_excel(str(e)))

    def _finalizar_carga_excel(self, hojas, articulos, piezas_kit, codigos_importados):
        self.popup_carga.destroy()

        if hojas == 0:
            messagebox.showwarning("Archivo Descartado", "Ninguna hoja del Excel parece ser un catálogo de inventario ni de Kits.\n\nNo se detectaron columnas clave como 'Código', 'Nombre' o 'Kit'.")
        else:
            self.codigos_recientes = codigos_importados
            self.actualizar_tabla(destacar_recientes=True)
            msg = f"Excel importado inteligentemente ({hojas} hojas analizadas).\n\n"
            if articulos > 0:
                msg += f"📦 Artículos de inventario sumados: {articulos}\n"
            if piezas_kit > 0:
                msg += f"🧩 Piezas de Kits y Ensambles agregadas: {piezas_kit}"
            messagebox.showinfo("Importación Exitosa", msg)

    def _error_carga_excel(self, error):
        self.popup_carga.destroy()
        messagebox.showerror("Error de Importación", f"Hubo un problema al procesar el archivo:\n{error}")

    def generar_barcodes(self):
        if barcode is None:
            return messagebox.showerror("Error", "Instala python-barcode y pillow.")

        sanear_base_de_datos()
        productos = ejecutar_consulta("SELECT DISTINCT codigo, nombre FROM inventario WHERE codigo NOT LIKE 'KIT-%'")
        kits = ejecutar_consulta("SELECT id, nombre FROM kits")
        if not productos and not kits:
            return messagebox.showinfo("Aviso", "No hay productos ni kits registrados para generar códigos.")

        carpeta = os.path.join(get_app_dir(), "codigos_generados")
        if not os.path.exists(carpeta):
            os.makedirs(carpeta)

        # Eliminar imágenes duplicadas viejas con '.0' en la carpeta
        for archivo in os.listdir(carpeta):
            if re.match(r'^\d+\.0+\s*-.*\.png$', archivo, re.IGNORECASE):
                try:
                    os.remove(os.path.join(carpeta, archivo))
                except Exception:
                    pass

        total_generados = 0
        for cod, nom in productos:
            try:
                cod_limpio = limpiar_codigo_leido(cod)
                if not cod_limpio:
                    continue
                codigo_barras = barcode.get('code128', cod_limpio, writer=ImageWriter())
                nombre_limpio = ''.join([c for c in nom if c.isalnum() or c in ' _-'])[:30].strip()
                ruta = os.path.join(carpeta, f"{cod_limpio} - {nombre_limpio}")
                codigo_barras.save(ruta)
                total_generados += 1
            except Exception:
                pass

        for kid, knom in kits:
            try:
                cod_kit = f"KIT-{kid}"
                codigo_barras = barcode.get('code128', cod_kit, writer=ImageWriter())
                nombre_limpio = ''.join([c for c in knom if c.isalnum() or c in ' _-'])[:30].strip()
                ruta = os.path.join(carpeta, f"{cod_kit} - {nombre_limpio}")
                codigo_barras.save(ruta)
                total_generados += 1
            except Exception:
                pass

        messagebox.showinfo("Éxito", f"Se generaron {total_generados} imágenes Code128 limpias en:\n{carpeta}")

    def enfocar_escaner(self):
        self.entry_codigo.config(bg="#E8F5E9")
        self.entry_codigo.bind("<FocusOut>", lambda e: self.entry_codigo.config(bg="white"))
        self.entry_codigo.focus_force()
        self.entry_codigo.select_range(0, tk.END)

    def _seleccionar_en_tabla(self, codigo_buscado):
        for item_id in self.tabla.get_children():
            vals = self.tabla.item(item_id)['values']
            if vals and limpiar_codigo_leido(vals[0]).upper() == limpiar_codigo_leido(codigo_buscado).upper():
                self.tabla.selection_set(item_id)
                self.tabla.see(item_id)
                return

    def _cancelar_timer_escaneo_main(self):
        if self._timer_escaneo_main is not None:
            self.root.after_cancel(self._timer_escaneo_main)
            self._timer_escaneo_main = None

    def _al_escribir_codigo_main(self, event):
        if event.keysym in ("Return", "KP_Enter", "Tab"):
            return
        self._cancelar_timer_escaneo_main()
        codigo = limpiar_codigo_leido(self.codigo_var.get())
        if len(codigo) >= 2:
            self._timer_escaneo_main = self.root.after(150, self._verificar_escaneo_sin_enter_main)

    def _verificar_escaneo_sin_enter_main(self):
        self._timer_escaneo_main = None
        codigo = limpiar_codigo_leido(self.codigo_var.get())
        if len(codigo) >= 2 and buscar_item_o_kit_por_codigo(codigo):
            self.autocompletar_por_codigo()

    def autocompletar_por_codigo(self, event=None):
        self._cancelar_timer_escaneo_main()
        codigo = limpiar_codigo_leido(self.codigo_var.get())
        if not codigo:
            return "break" if event else None

        self.codigo_var.set(codigo)
        encontrado = buscar_item_o_kit_por_codigo(codigo)

        if encontrado:
            clase, cod_real, nom_real = encontrado
            self.codigo_var.set(cod_real)
            self.nombre_var.set(nom_real)
            self.codigo_original = cod_real

            if clase == "kit":
                self.root.bell()
                self.codigos_recientes = {cod_real}
                self.busqueda_var.set("")
                self.actualizar_tabla(destacar_recientes=True)
                self._seleccionar_en_tabla(cod_real)
                self.lbl_estado_main.config(
                    text=f"📦 Kit escaneado: [{cod_real}] {nom_real}",
                    fg="#6A1B9A"
                )
                self._scan_completado = True
                self.enfocar_escaner()
                return "break" if event else None

            if self.escaneo_rapido_var.get():
                tienda = self.tienda_var.get().strip() or "Tienda Principal"
                estado = self.estado_var.get().strip() or "Buen estado"

                existe_en_tienda = ejecutar_consulta(
                    "SELECT cantidad FROM inventario WHERE codigo = ? AND tienda = ? AND estado = ?",
                    (cod_real, tienda, estado)
                )
                if not existe_en_tienda:
                    otras = ejecutar_consulta("SELECT DISTINCT tienda FROM inventario WHERE codigo = ?", (cod_real,))
                    if len(otras) == 1:
                        tienda = otras[0][0]
                        self.tienda_var.set(tienda)

                try:
                    cant_sumar = int(self.cantidad_var.get())
                    if cant_sumar <= 0:
                        cant_sumar = 1
                except Exception:
                    cant_sumar = 1

                reg = ejecutar_consulta(
                    "SELECT cantidad FROM inventario WHERE codigo = ? AND tienda = ? AND estado = ?",
                    (cod_real, tienda, estado)
                )
                if reg:
                    nuevo_stock = reg[0][0] + cant_sumar
                    ejecutar_consulta(
                        "UPDATE inventario SET cantidad = ? WHERE codigo = ? AND tienda = ? AND estado = ?",
                        (nuevo_stock, cod_real, tienda, estado)
                    )
                else:
                    nuevo_stock = cant_sumar
                    ejecutar_consulta(
                        "INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, ?, ?, ?)",
                        (cod_real, nom_real, tienda, nuevo_stock, estado)
                    )

                self.root.bell()
                self.codigos_recientes = {cod_real}
                self.busqueda_var.set("")
                self.actualizar_tabla(destacar_recientes=True)
                self._seleccionar_en_tabla(cod_real)
                self.lbl_estado_main.config(
                    text=f"✅ Escaneado: [{cod_real}] {nom_real} → +{cant_sumar} agregado (Total en {tienda}: {nuevo_stock})",
                    fg="#2E7D32"
                )
                self.cantidad_var.set(1)
                self._scan_completado = True
                self.enfocar_escaner()
                return "break" if event else None

            self._seleccionar_en_tabla(cod_real)
            self.lbl_estado_main.config(text=f"🔍 Producto encontrado: [{cod_real}] {nom_real}", fg="#1565C0")
            self._scan_completado = True
            self.enfocar_escaner()
        else:
            self.nombre_var.set("")
            self._scan_completado = False
            self.lbl_estado_main.config(text=f"⚠️ Código nuevo [{codigo}]: escribe el nombre del mobiliario y presiona Enter.", fg="#E65100")
            self.entry_nombre.focus_force()

        return "break" if event else None

    def cargar_datos(self, event):
        self._cancelar_timer_escaneo_main()
        self._scan_completado = False
        seleccion = self.tabla.selection()
        if not seleccion:
            return
        val = self.tabla.item(seleccion[0])['values']
        codigo = limpiar_codigo_leido(val[0])
        self.codigo_var.set(codigo)
        self.codigo_original = codigo
        item_text = self.tabla.item(seleccion[0])['text']

        if codigo.startswith("KIT-") and item_text == "📦":
            self.is_kit_node = True
            self.is_bom_node = False
            self.selected_inv_id = None
            self.nombre_var.set(str(val[1]).replace("KIT: ", ""))
            self.cantidad_var.set(val[2])
            self.estado_var.set(val[3])
            self.tienda_var.set(val[4])
            self.original_tienda = val[4]
            res = ejecutar_consulta("SELECT id FROM inventario WHERE codigo=? AND tienda=? AND estado=? LIMIT 1", (codigo, val[4], val[3]))
            self.selected_inv_id = res[0][0] if res else None
            return

        self.is_kit_node = False
        self.is_bom_node = (val[3] == "Req. por unidad")

        nombre = str(val[1]).replace("↳", "").strip()
        cantidad = val[2]
        estado = val[3]
        tienda = val[4]

        if estado in ["Múltiples", "Req. por unidad"]:
            estado = "Buen estado"
        if not tienda:
            tienda = "Tienda Principal"

        nom_ref = ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo = ? LIMIT 1", (codigo,))
        self.nombre_var.set(nom_ref[0][0] if nom_ref else nombre)
        self.cantidad_var.set(cantidad)
        self.estado_var.set(estado)
        self.tienda_var.set(tienda)
        self.original_tienda = tienda

        res = ejecutar_consulta("SELECT id FROM inventario WHERE codigo=? AND tienda=? AND estado=? LIMIT 1", (codigo, tienda, estado))
        self.selected_inv_id = res[0][0] if res else None

    def guardar_cambios(self):
        codigo_nuevo = limpiar_codigo_leido(self.codigo_var.get())
        nombre = self.nombre_var.get().strip()
        cantidad = self.cantidad_var.get()
        tienda = self.tienda_var.get().strip()
        estado = self.estado_var.get().strip()

        if not codigo_nuevo or not nombre:
            return messagebox.showwarning("Error", "Faltan datos (Código o Nombre).")

        if tienda == "Global" or not tienda:
            tienda = "Tienda Principal"
            self.tienda_var.set("Tienda Principal")

        if getattr(self, 'is_bom_node', False):
            return messagebox.showwarning("Aviso de Seguridad", "Estás intentando editar un ingrediente de un Kit desde el menú principal.\n\nPara modificar las piezas que conforman un Kit, usa el botón morado '📦 Gestionar Kits'.")

        try:
            codigo_original = limpiar_codigo_leido(getattr(self, 'codigo_original', codigo_nuevo))

            if getattr(self, 'is_kit_node', False):
                if codigo_nuevo != codigo_original:
                    messagebox.showwarning("Aviso", "El código de un Kit es su ID interno y no se puede editar.\n\nPara cambiar la estructura crea un Kit Nuevo.")
                    self.codigo_var.set(codigo_original)
                    return
            else:
                if codigo_nuevo != codigo_original:
                    try:
                        ejecutar_consulta("UPDATE inventario SET codigo=? WHERE codigo=?", (codigo_nuevo, codigo_original))
                        ejecutar_consulta("UPDATE kit_detalle SET codigo_producto=? WHERE codigo_producto=?", (codigo_nuevo, codigo_original))
                        ejecutar_consulta("UPDATE plano_detalle SET codigo_pieza=? WHERE codigo_pieza=?", (codigo_nuevo, codigo_original))
                    except sqlite3.IntegrityError:
                        return messagebox.showwarning("Error", "El nuevo código ya está siendo utilizado por otro producto independiente.")

            ejecutar_consulta("UPDATE inventario SET nombre=? WHERE codigo=?", (nombre, codigo_nuevo))

            if getattr(self, 'is_kit_node', False):
                kit_id = codigo_nuevo.replace("KIT-", "")
                ejecutar_consulta("UPDATE kits SET nombre=? WHERE id=?", (nombre, kit_id))

            if hasattr(self, 'selected_inv_id') and self.selected_inv_id:
                try:
                    ejecutar_consulta(
                        "UPDATE inventario SET tienda=?, estado=?, cantidad=? WHERE id=?",
                        (tienda, estado, cantidad, self.selected_inv_id)
                    )
                except sqlite3.IntegrityError:
                    ejecutar_consulta(
                        "UPDATE inventario SET cantidad = ? WHERE codigo=? AND tienda=? AND estado=?",
                        (cantidad, codigo_nuevo, tienda, estado)
                    )
                    ejecutar_consulta("DELETE FROM inventario WHERE id=?", (self.selected_inv_id,))
                self.selected_inv_id = None
            else:
                try:
                    ejecutar_consulta("INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, ?, ?, ?)", (codigo_nuevo, nombre, tienda, cantidad, estado))
                except sqlite3.IntegrityError:
                    ejecutar_consulta("UPDATE inventario SET cantidad=? WHERE codigo=? AND tienda=? AND estado=?", (cantidad, codigo_nuevo, tienda, estado))

            self.codigos_recientes = {codigo_nuevo}
            messagebox.showinfo("Éxito", "El inventario ha sido actualizado correctamente.")

            self.actualizar_tabla(destacar_recientes=True)
            self.limpiar_campos()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron guardar los cambios:\n{e}")

    def registrar_nuevo(self):
        codigo = limpiar_codigo_leido(self.codigo_var.get())
        nombre = self.nombre_var.get().strip()
        tienda = self.tienda_var.get().strip() or "Tienda Principal"
        cantidad = self.cantidad_var.get()
        estado = self.estado_var.get()
        if not codigo:
            codigo = str(random.randint(1000000000, 9999999999))
            self.codigo_var.set(codigo)

        if codigo.startswith("KIT-"):
            return messagebox.showwarning("Aviso", "Los kits no se pueden registrar manualmente como artículos sueltos. Ve a 'Gestionar Kits' para crear nuevos.")

        if not nombre or not tienda:
            return messagebox.showwarning("Error", "Faltan datos.")
        try:
            ejecutar_consulta("INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, ?, ?, ?)", (codigo, nombre, tienda, cantidad, estado))
            self.codigos_recientes = {codigo}
            self.actualizar_tabla(destacar_recientes=True)
            self._seleccionar_en_tabla(codigo)
            self.lbl_estado_main.config(text=f"✅ Registrado y guardado: [{codigo}] {nombre} (Cant: {cantidad})", fg="#2E7D32")
            self.limpiar_campos()
        except sqlite3.IntegrityError:
            messagebox.showwarning("Aviso", "El código ya existe en esa sucursal y estado. Usa Entrada (+).")

    def entrada_stock(self):
        self._modificar_stock("entrada")

    def salida_stock(self):
        self._modificar_stock("salida")

    def _modificar_stock(self, op):
        codigo = limpiar_codigo_leido(self.codigo_var.get())
        tienda = self.tienda_var.get().strip()
        estado = self.estado_var.get()
        cant = self.cantidad_var.get()
        if not codigo or cant <= 0:
            return messagebox.showwarning("Aviso", "Ingresa un código y una cantidad mayor a 0.")

        res = ejecutar_consulta("SELECT cantidad FROM inventario WHERE codigo = ? AND tienda = ? AND estado = ?", (codigo, tienda, estado))
        if res:
            nuevo = res[0][0] + cant if op == "entrada" else res[0][0] - cant
            if nuevo < 0:
                return messagebox.showwarning("Error", "Stock insuficiente para realizar la salida.")
            ejecutar_consulta("UPDATE inventario SET cantidad = ? WHERE codigo = ? AND tienda = ? AND estado = ?", (nuevo, codigo, tienda, estado))
        else:
            if op == "entrada":
                nombre = self.nombre_var.get().strip() or (ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo = ? LIMIT 1", (codigo,)) or [("Desc",)])[0][0]
                ejecutar_consulta("INSERT INTO inventario (codigo, nombre, tienda, cantidad, estado) VALUES (?, ?, ?, ?, ?)", (codigo, nombre, tienda, cant, estado))
            else:
                return messagebox.showwarning("Error", "No hay stock para descontar.")

        self.codigos_recientes = {codigo}
        self.actualizar_tabla(destacar_recientes=True)
        self._seleccionar_en_tabla(codigo)
        self.limpiar_campos()

    def buscar_en_tabla(self):
        self.lista_sugerencias_main.place_forget()
        self.actualizar_tabla(limpiar_codigo_leido(self.busqueda_var.get()))

    def mostrar_todo(self):
        self.lista_sugerencias_main.place_forget()
        self.busqueda_var.set("")
        self.actualizar_tabla()

    def actualizar_tabla(self, filtro_texto="", destacar_recientes=False):
        for fila in self.tabla.get_children():
            self.tabla.delete(fila)
        filtro_sql = f"%{filtro_texto}%" if filtro_texto else "%"

        recientes = self.codigos_recientes if destacar_recientes and hasattr(self, 'codigos_recientes') else set()

        query_inv = "SELECT codigo, nombre, tienda FROM inventario WHERE codigo NOT LIKE 'KIT-%' AND (codigo LIKE ? OR nombre LIKE ?) GROUP BY codigo, tienda"
        for c, n, t in ejecutar_consulta(query_inv, (filtro_sql, filtro_sql)):
            c_limpio = limpiar_codigo_leido(c)
            total = ejecutar_consulta("SELECT SUM(cantidad) FROM inventario WHERE codigo = ? AND tienda = ?", (c, t))[0][0] or 0
            if total == 0:
                continue

            es_rec = c_limpio in recientes
            idx = 0 if es_rec else tk.END
            tags = ("reciente",) if es_rec else ()

            pid = self.tabla.insert("", idx, text="", values=(c_limpio, n, total, "Múltiples", t), tags=tags)
            det = ejecutar_consulta("SELECT estado, cantidad FROM inventario WHERE codigo = ? AND tienda = ? AND cantidad > 0", (c, t))
            if len(det) == 1:
                self.tabla.item(pid, values=(c_limpio, n, det[0][1], det[0][0], t))
            else:
                for e, qty in det:
                    self.tabla.insert(pid, tk.END, text="↳", values=(c_limpio, f"   {e}", qty, e, t), tags=tags)

        kits = ejecutar_consulta("SELECT id, nombre FROM kits WHERE nombre LIKE ? OR CAST(id AS TEXT) LIKE ?", (filtro_sql, filtro_sql.replace('KIT-', '')))

        for k_id, k_nom in kits:
            c_kit = f"KIT-{k_id}"
            es_rec = c_kit in recientes
            idx = 0 if es_rec else tk.END
            tags = ("reciente",) if es_rec else ()

            inventario_kit = ejecutar_consulta("SELECT tienda, cantidad, estado FROM inventario WHERE codigo = ?", (c_kit,))
            detalles = ejecutar_consulta("SELECT codigo_producto, cantidad FROM kit_detalle WHERE kit_id=?", (k_id,))

            if not inventario_kit:
                pid = self.tabla.insert("", idx, text="📦", values=(c_kit, f"KIT: {k_nom}", 0, "Buen estado", "Global"), tags=tags)
                for d_cod, d_cant in detalles:
                    d_cod_limpio = limpiar_codigo_leido(d_cod)
                    nom_ref = ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo=?", (d_cod,))
                    nom_pieza = nom_ref[0][0] if nom_ref else "Desconocido"
                    self.tabla.insert(pid, tk.END, text="↳", values=(d_cod_limpio, f"   {nom_pieza}", d_cant, "Req. por unidad", ""), tags=tags)
            else:
                for t_tienda, t_cant, t_est in inventario_kit:
                    pid = self.tabla.insert("", idx, text="📦", values=(c_kit, f"KIT: {k_nom}", t_cant, t_est, t_tienda), tags=tags)
                    for d_cod, d_cant in detalles:
                        d_cod_limpio = limpiar_codigo_leido(d_cod)
                        nom_ref = ejecutar_consulta("SELECT nombre FROM inventario WHERE codigo=?", (d_cod,))
                        nom_pieza = nom_ref[0][0] if nom_ref else "Desconocido"
                        self.tabla.insert(pid, tk.END, text="↳", values=(d_cod_limpio, f"   {nom_pieza}", d_cant, "Req. por unidad", ""), tags=tags)

    def limpiar_campos(self):
        self._cancelar_timer_escaneo_main()
        self._scan_completado = False
        self.codigo_var.set("")
        self.nombre_var.set("")
        self.cantidad_var.set(1)
        self.estado_var.set("Buen estado")
        self.codigo_original = ""
        self.is_kit_node = False
        self.is_bom_node = False
        self.selected_inv_id = None
        self.enfocar_escaner()


if __name__ == "__main__":
    respaldo_automatico("almacen_final.db")
    root = tk.Tk()
    style = ttk.Style()
    style.configure("Treeview.Heading", font=('Arial', 10, 'bold'))
    app = AppInventario(root)
    root.mainloop()