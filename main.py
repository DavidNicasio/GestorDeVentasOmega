"""
main.py — ERP Farmacia
Sidebar con 6 pantallas: Inicio / Inventario / Alertas / Sincronizar / Rotación / Separar
"""

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import backend
import threading
import math
from pathlib import Path

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

# ── Paleta ───────────────────────────────────────────────────
VERDE   = "#17A262"
AZUL    = "#2F6EBA"
NARANJA = "#E07B2A"
ROJO    = "#C0392B"
MORADO  = "#7D3C98"
CAFE    = "#7B3F00"
GRIS_OS = "#1C1C1E"
GRIS_2  = "#2C2C2E"
GRIS_3  = "#3A3A3C"
BLANCO  = "#F5F5F7"


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Farmacia — Control de Inventario")
        self.geometry("1440x860")
        self.minsize(1100, 700)
        self.configure(fg_color=GRIS_OS)

        # Estado general
        self.df_crudo      = None
        self.df_visual     = None
        self.alertas       = []
        self.cols_visibles = []
        self.cols_config   = []
        self.pagina        = 1
        self.por_pagina    = 25
        self.total_pags    = 1
        self.pagina_alertas     = 1
        self.total_pags_alertas = 1
        self.chk_vars      = {}

        # Estado rotación
        self._rot_existencias = None
        self._rot_ventas      = []      # lista de rutas
        self._rot_ventas_lbls = []      # lista de labels (widgets)

        # Estado separar
        self._sep_origen  = None
        self._sep_destino = None

        self.SUCURSALES = backend.SUCURSALES

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self._crear_sidebar()
        self._crear_contenido()
        self._aplicar_estilo_tabla()

    # ════════════════════════════════════════════════════════
    # SIDEBAR
    # ════════════════════════════════════════════════════════
    def _crear_sidebar(self):
        sb = ctk.CTkFrame(self, width=220, fg_color=GRIS_2, corner_radius=0)
        sb.grid(row=0, column=0, sticky="nsew")
        sb.grid_propagate(False)
        sb.grid_rowconfigure(11, weight=1)

        ctk.CTkLabel(sb, text="💊", font=("Arial", 36)).grid(row=0, column=0, pady=(28, 2))
        ctk.CTkLabel(sb, text="FARMACIA", font=("Arial", 15, "bold"),
                     text_color=BLANCO).grid(row=1, column=0)
        ctk.CTkLabel(sb, text="Control de Inventario", font=("Arial", 10),
                     text_color="#888").grid(row=2, column=0, pady=(0, 18))
        ctk.CTkFrame(sb, height=1, fg_color=GRIS_3).grid(
            row=3, column=0, sticky="ew", padx=15, pady=4)

        self.nav_btns = {}
        nav = [
            ("🏠  Inicio",              "inicio"),
            ("📦  Inventario",           "inventario"),
            ("🔔  Alertas",              "alertas"),
            ("🔄  Sincronizar",          "sync"),
            ("🔁  Rotación",             "rotacion"),
            ("✂️   Separar Sucursales",  "separar"),
        ]
        for i, (texto, key) in enumerate(nav, 4):
            btn = ctk.CTkButton(
                sb, text=texto, anchor="w",
                fg_color="transparent", text_color=BLANCO,
                hover_color=GRIS_3, corner_radius=8, height=40,
                font=("Arial", 13),
                command=lambda k=key: self._navegar(k))
            btn.grid(row=i, column=0, sticky="ew", padx=10, pady=2)
            self.nav_btns[key] = btn

        self.lbl_archivo = ctk.CTkLabel(
            sb, text="Sin archivo cargado",
            font=("Arial", 10), text_color="#888", wraplength=180)
        self.lbl_archivo.grid(row=11, column=0, padx=15, pady=16, sticky="s")

    # ════════════════════════════════════════════════════════
    # CONTENIDO
    # ════════════════════════════════════════════════════════
    def _crear_contenido(self):
        self.frame_contenido = ctk.CTkFrame(
            self, fg_color=GRIS_OS, corner_radius=0)
        self.frame_contenido.grid(row=0, column=1, sticky="nsew")
        self.frame_contenido.grid_columnconfigure(0, weight=1)
        self.frame_contenido.grid_rowconfigure(0, weight=1)

        self.pantallas = {}
        for nombre, fn in [
            ("inicio",     self._pantalla_inicio),
            ("inventario", self._pantalla_inventario),
            ("alertas",    self._pantalla_alertas),
            ("sync",       self._pantalla_sync),
            ("rotacion",   self._pantalla_rotacion),
            ("separar",    self._pantalla_separar),
        ]:
            f = ctk.CTkFrame(self.frame_contenido, fg_color=GRIS_OS, corner_radius=0)
            f.grid(row=0, column=0, sticky="nsew")
            fn(f)
            self.pantallas[nombre] = f

        self._navegar("inicio")

    def _navegar(self, destino):
        for key, frame in self.pantallas.items():
            frame.grid() if key == destino else frame.grid_remove()
        for key, btn in self.nav_btns.items():
            btn.configure(
                fg_color=AZUL     if key == destino else "transparent",
                font=("Arial", 13, "bold") if key == destino else ("Arial", 13))

    # ════════════════════════════════════════════════════════
    # PANTALLA INICIO
    # ════════════════════════════════════════════════════════
    def _pantalla_inicio(self, frame):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)

        centro = ctk.CTkFrame(frame, fg_color="transparent")
        centro.grid(row=0, column=0)

        ctk.CTkLabel(centro, text="Bienvenido al sistema de Inventario",
                     font=("Arial", 26, "bold"), text_color=BLANCO).pack(pady=(0, 8))
        ctk.CTkLabel(centro,
                     text="Carga el archivo Excel maestro para comenzar.",
                     font=("Arial", 14), text_color="#888").pack(pady=(0, 36))

        card = ctk.CTkFrame(centro, fg_color=GRIS_2, corner_radius=16, width=500, height=240)
        card.pack(pady=8)
        card.pack_propagate(False)
        ctk.CTkLabel(card, text="📂", font=("Arial", 46)).pack(pady=(28, 4))
        ctk.CTkLabel(card, text="Archivo Maestro de Inventario",
                     font=("Arial", 16, "bold")).pack()
        ctk.CTkLabel(card, text="Formatos aceptados: .xlsx  .xls  .xlsm",
                     font=("Arial", 11), text_color="#888").pack(pady=4)
        self.btn_cargar_inicio = ctk.CTkButton(
            card, text="Seleccionar archivo...",
            command=self.cargar_maestro,
            fg_color=AZUL, hover_color="#245a99",
            height=44, width=220, font=("Arial", 14, "bold"), corner_radius=10)
        self.btn_cargar_inicio.pack(pady=14)

        self.lbl_progreso = ctk.CTkLabel(
            centro, text="", font=("Arial", 13), text_color="#888")
        self.lbl_progreso.pack(pady=8)

        ctk.CTkLabel(centro, text="¿Cómo funciona?",
                     font=("Arial", 16, "bold")).pack(pady=(28, 10))
        pasos_f = ctk.CTkFrame(centro, fg_color="transparent")
        pasos_f.pack()
        for num, titulo, desc, color in [
            ("1", "Carga el archivo",   "Sube tu Excel maestro",           AZUL),
            ("2", "Revisa el stock",    "Ve existencias y alertas",        VERDE),
            ("3", "Genera Rotación",    "Detecta productos sin movimiento", CAFE),
        ]:
            p = ctk.CTkFrame(pasos_f, fg_color=GRIS_2, corner_radius=12, width=155, height=118)
            p.pack(side="left", padx=12)
            p.pack_propagate(False)
            ctk.CTkLabel(p, text=num, font=("Arial", 28, "bold"),
                         text_color=color).pack(pady=(14, 2))
            ctk.CTkLabel(p, text=titulo, font=("Arial", 12, "bold")).pack()
            ctk.CTkLabel(p, text=desc, font=("Arial", 10), text_color="#888",
                         wraplength=130).pack(padx=8)

    # ════════════════════════════════════════════════════════
    # PANTALLA INVENTARIO (colores mejorados en tabla)
    # ════════════════════════════════════════════════════════
    def _pantalla_inventario(self, frame):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(2, weight=1)

        top = ctk.CTkFrame(frame, fg_color=GRIS_2, height=54, corner_radius=0)
        top.grid(row=0, column=0, sticky="ew")
        top.grid_columnconfigure(3, weight=1)

        ctk.CTkLabel(top, text="📦 Inventario",
                     font=("Arial", 16, "bold")).grid(row=0, column=0, padx=20, pady=10)
        self.entry_busq = ctk.CTkEntry(
            top, placeholder_text="🔍  Buscar por nombre o clave...",
            width=300, height=34, corner_radius=8)
        self.entry_busq.grid(row=0, column=1, padx=10)
        self.entry_busq.bind("<KeyRelease>", lambda e: self.refrescar_tabla())

        ctk.CTkButton(top, text="Columnas", fg_color=GRIS_3,
                      hover_color="#505055", height=34, width=100,
                      command=self.abrir_filtro_columnas).grid(row=0, column=2, padx=5)

        self.btn_guardar = ctk.CTkButton(
            top, text="💾  Guardar", fg_color=VERDE, hover_color="#128A4E",
            height=34, width=120, state="disabled", command=self.guardar_cambios)
        self.btn_guardar.grid(row=0, column=4, padx=20)

        # Leyenda de colores — más completa y visual
        ley = ctk.CTkFrame(frame, fg_color=GRIS_2, height=36, corner_radius=0)
        ley.grid(row=1, column=0, sticky="ew")
        ctk.CTkLabel(ley, text="  Leyenda:", font=("Arial", 11, "bold"),
                     text_color="#888").pack(side="left", padx=(12, 6))
        for txt, color in [
            ("❌ Sin stock",      ROJO),
            ("⚠️ Stock bajo 1-2", NARANJA),
            ("➖ Normal 3-4",     "#888888"),
            ("✅ Sobra 5+",       VERDE),
        ]:
            ctk.CTkLabel(ley, text=f"  {txt}  ", font=("Arial", 11),
                         text_color=color).pack(side="left")

        # Tabla
        tabla_f = ctk.CTkFrame(frame, fg_color=GRIS_2, corner_radius=10)
        tabla_f.grid(row=2, column=0, sticky="nsew", padx=14, pady=(4, 4))
        tabla_f.grid_rowconfigure(0, weight=1)
        tabla_f.grid_columnconfigure(0, weight=1)

        self.tabla = ttk.Treeview(tabla_f, show="headings")
        self.tabla.grid(row=0, column=0, sticky="nsew")
        sc_y = ttk.Scrollbar(tabla_f, orient="vertical", command=self.tabla.yview)
        sc_y.grid(row=0, column=1, sticky="ns")
        sc_x = ttk.Scrollbar(tabla_f, orient="horizontal", command=self.tabla.xview)
        sc_x.grid(row=1, column=0, sticky="ew")
        self.tabla.configure(yscrollcommand=sc_y.set, xscrollcommand=sc_x.set)
        self.tabla.bind("<Shift-MouseWheel>",
                        lambda e: self.tabla.xview_scroll(-1*(e.delta//120)*4, "units"))

        # Tags de color para filas de la tabla
        self.tabla.tag_configure("critico",  background="#4A1515", foreground="#FF8A8A")
        self.tabla.tag_configure("bajo",     background="#3D2E00", foreground="#FFD966")
        self.tabla.tag_configure("sobra",    background="#0D3320", foreground="#6BCB77")
        self.tabla.tag_configure("normal",   background="#2C2C2E", foreground="#F5F5F7")
        self.tabla.tag_configure("par",      background="#242426", foreground="#F5F5F7")

        self.menu_ctx = tk.Menu(self, tearoff=0, bg=GRIS_2, fg=BLANCO)
        self.menu_ctx.add_command(label="📋  Copiar Clave",  command=self._copiar_clave)
        self.menu_ctx.add_command(label="📋  Copiar Nombre", command=self._copiar_nombre)
        self.tabla.bind("<Button-3>", lambda e: (
            self.tabla.selection_set(self.tabla.identify_row(e.y)),
            self.menu_ctx.post(e.x_root, e.y_root)))

        # Paginación
        pag = ctk.CTkFrame(frame, fg_color="transparent", height=36)
        pag.grid(row=3, column=0, sticky="ew", padx=20, pady=(2, 6))
        self.btn_prev = ctk.CTkButton(pag, text="← Anterior", width=100,
                                      fg_color=GRIS_3, state="disabled",
                                      command=self._pag_anterior)
        self.btn_prev.pack(side="left")
        self.lbl_pag_tabla = ctk.CTkLabel(pag, text="—", font=("Arial", 12))
        self.lbl_pag_tabla.pack(side="left", padx=20)
        self.btn_next = ctk.CTkButton(pag, text="Siguiente →", width=100,
                                      fg_color=GRIS_3, state="disabled",
                                      command=self._pag_siguiente)
        self.btn_next.pack(side="left")

    # ════════════════════════════════════════════════════════
    # PANTALLA ALERTAS
    # ════════════════════════════════════════════════════════
    def _pantalla_alertas(self, frame):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(2, weight=1)

        top = ctk.CTkFrame(frame, fg_color=GRIS_2, height=54, corner_radius=0)
        top.grid(row=0, column=0, sticky="ew")
        top.grid_columnconfigure(2, weight=1)

        ctk.CTkLabel(top, text="🔔 Alertas y Sugerencias",
                     font=("Arial", 16, "bold")).grid(row=0, column=0, padx=20)
        self.combo_filtro_alertas = ctk.CTkComboBox(
            top, values=["Todas las alertas"], width=250, height=34,
            command=lambda _: self._renderizar_alertas())
        self.combo_filtro_alertas.grid(row=0, column=1, padx=10)
        self.btn_exportar = ctk.CTkButton(
            top, text="📄  Exportar para chofer",
            fg_color=MORADO, hover_color="#6A2F82",
            height=34, width=180, state="disabled",
            command=self.exportar_traspasos)
        self.btn_exportar.grid(row=0, column=3, padx=20)

        self.frame_badges = ctk.CTkFrame(frame, fg_color="transparent", height=70)
        self.frame_badges.grid(row=1, column=0, sticky="ew", padx=20, pady=6)

        self.scroll_alertas = ctk.CTkScrollableFrame(frame, fg_color="transparent")
        self.scroll_alertas.grid(row=2, column=0, sticky="nsew", padx=14, pady=(0, 4))

        pag = ctk.CTkFrame(frame, fg_color="transparent", height=36)
        pag.grid(row=3, column=0, sticky="ew", padx=20, pady=(2, 6))
        self.btn_a_prev = ctk.CTkButton(pag, text="← Anterior", width=100,
                                        fg_color=GRIS_3, state="disabled",
                                        command=self._alerta_anterior)
        self.btn_a_prev.pack(side="left")
        self.lbl_pag_alertas = ctk.CTkLabel(pag, text="—", font=("Arial", 12))
        self.lbl_pag_alertas.pack(side="left", padx=20)
        self.btn_a_next = ctk.CTkButton(pag, text="Siguiente →", width=100,
                                        fg_color=GRIS_3, state="disabled",
                                        command=self._alerta_siguiente)
        self.btn_a_next.pack(side="left")

    # ════════════════════════════════════════════════════════
    # PANTALLA SINCRONIZACIÓN
    # ════════════════════════════════════════════════════════
    def _pantalla_sync(self, frame):
        frame.grid_columnconfigure((0, 1), weight=1)
        frame.grid_rowconfigure(2, weight=1)

        ctk.CTkLabel(frame, text="🔄 Sincronización de Datos",
                     font=("Arial", 20, "bold")).grid(
            row=0, column=0, columnspan=2, pady=(22, 4), padx=28, sticky="w")
        ctk.CTkLabel(frame,
                     text="Actualiza existencias físicas o agrega ventas de un mes.",
                     font=("Arial", 12), text_color="#888").grid(
            row=1, column=0, columnspan=2, pady=(0, 14), padx=28, sticky="w")

        c1 = self._tarjeta(frame, "📦 Actualizar Existencias Físicas",
                           "Sube el reporte de una tienda para actualizar cuántas cajas hay.", AZUL)
        c1.grid(row=2, column=0, sticky="n", padx=(22, 10), pady=8)

        ctk.CTkLabel(c1, text="Sucursal:", font=("Arial", 12)).pack(anchor="w", padx=20)
        self.combo_suc_fisica = ctk.CTkComboBox(
            c1, values=self.SUCURSALES, width=280, height=36)
        self.combo_suc_fisica.pack(pady=6, padx=20, anchor="w")
        self.btn_subir_fisico = ctk.CTkButton(
            c1, text="📂  Subir archivo de tienda",
            fg_color=AZUL, height=42, width=260, font=("Arial", 13, "bold"),
            command=self.ejecutar_update_fisico)
        self.btn_subir_fisico.pack(pady=10, padx=20)
        self.lbl_st_fisico = ctk.CTkLabel(c1, text="", font=("Arial", 11))
        self.lbl_st_fisico.pack(pady=4)

        c2 = self._tarjeta(frame, "📈 Agregar Ventas del Mes",
                           "Añade el historial de ventas de un mes para mejorar las sugerencias.", VERDE)
        c2.grid(row=2, column=1, sticky="n", padx=(10, 22), pady=8)

        for lbl, attr, vals in [
            ("Sucursal:", "combo_suc_ventas", ["GLOBAL"] + self.SUCURSALES),
            ("Mes:",      "combo_mes_ventas", backend.MESES),
            ("Año:",      "combo_anio_ventas", ["2024", "2025", "2026", "2027"]),
        ]:
            ctk.CTkLabel(c2, text=lbl, font=("Arial", 12)).pack(anchor="w", padx=20)
            combo = ctk.CTkComboBox(c2, values=vals, width=280, height=36)
            combo.pack(pady=4, padx=20, anchor="w")
            setattr(self, attr, combo)

        self.btn_subir_ventas = ctk.CTkButton(
            c2, text="📂  Subir reporte de ventas",
            fg_color=VERDE, height=42, width=260, font=("Arial", 13, "bold"),
            command=self.ejecutar_update_ventas)
        self.btn_subir_ventas.pack(pady=10, padx=20)
        self.lbl_st_ventas = ctk.CTkLabel(c2, text="", font=("Arial", 11))
        self.lbl_st_ventas.pack(pady=4)

    def _tarjeta(self, parent, titulo, subtitulo, color):
        card = ctk.CTkFrame(parent, fg_color=GRIS_2, corner_radius=14)
        ctk.CTkFrame(card, fg_color=color, height=5, corner_radius=3).pack(fill="x")
        ctk.CTkLabel(card, text=titulo,
                     font=("Arial", 15, "bold")).pack(anchor="w", padx=20, pady=(14, 2))
        ctk.CTkLabel(card, text=subtitulo, font=("Arial", 11), text_color="#888",
                     wraplength=340, justify="left").pack(anchor="w", padx=20, pady=(0, 12))
        return card

    # ════════════════════════════════════════════════════════
    # PANTALLA ROTACIÓN ← NUEVA
    # ════════════════════════════════════════════════════════
    def _pantalla_rotacion(self, frame):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)

        scroll = ctk.CTkScrollableFrame(frame, fg_color="transparent")
        scroll.grid(row=0, column=0, sticky="nsew")
        scroll.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(scroll, text="🔁  Reporte de Rotación",
                     font=("Arial", 24, "bold")).grid(
            row=0, column=0, pady=(20, 4), sticky="w", padx=30)
        ctk.CTkLabel(scroll,
                     text="Detecta automáticamente productos sin movimiento en los últimos meses\n"
                          "y genera el Excel de rotación igual al proceso manual.",
                     font=("Arial", 13), text_color="#888",
                     justify="left").grid(row=1, column=0, sticky="w", padx=30, pady=(0, 20))

        card = ctk.CTkFrame(scroll, fg_color=GRIS_2, corner_radius=16)
        card.grid(row=2, column=0, sticky="ew", padx=24, pady=4)
        card.grid_columnconfigure(0, weight=1)

        # ── PASO 1: existencias ──────────────────────────────
        self._paso_rot(card, 0, "PASO 1", "Archivo de existencias",
                       "El que tiene: Código | Artículo | Existencia\n"
                       "Ej: EXIS_ABAST.xls")
        self.lbl_rot_exis = ctk.CTkLabel(card, text="Sin archivo seleccionado",
                                         text_color="#888", font=("Arial", 11))
        self.lbl_rot_exis.grid(row=1, column=0, sticky="w", padx=36, pady=(0, 4))
        ctk.CTkButton(card, text="📂  Elegir archivo de existencias",
                      fg_color=GRIS_3, height=36, width=260,
                      command=self._elegir_rot_exis).grid(
            row=2, column=0, sticky="w", padx=36, pady=(0, 14))

        ctk.CTkFrame(card, height=1, fg_color=GRIS_3).grid(
            row=3, column=0, sticky="ew", padx=24, pady=4)

        # ── PASO 2: archivos de ventas ───────────────────────
        self._paso_rot(card, 4, "PASO 2", "Archivos de ventas por año",
                       "Cada archivo debe tener una hoja por sucursal con columnas de meses.\n"
                       "Agrega un archivo por cada año (ej: VTAS_2025 y VTA_ENE_2026).")

        self.frame_ventas_lista = ctk.CTkFrame(card, fg_color="transparent")
        self.frame_ventas_lista.grid(row=5, column=0, sticky="ew", padx=36, pady=(0, 6))

        ctk.CTkButton(card, text="➕  Agregar archivo de ventas",
                      fg_color=GRIS_3, height=36, width=260,
                      command=self._agregar_rot_ventas).grid(
            row=6, column=0, sticky="w", padx=36, pady=(4, 14))

        ctk.CTkFrame(card, height=1, fg_color=GRIS_3).grid(
            row=7, column=0, sticky="ew", padx=24, pady=4)

        # ── PASO 3: parámetros ───────────────────────────────
        self._paso_rot(card, 8, "PASO 3", "Parámetro: meses sin movimiento",
                       "Cuántos meses recientes sin venta = producto candidato a traspaso.")

        f_param = ctk.CTkFrame(card, fg_color="transparent")
        f_param.grid(row=9, column=0, sticky="w", padx=36, pady=(4, 14))
        ctk.CTkLabel(f_param, text="Últimos", font=("Arial", 13)).pack(side="left")
        self.combo_meses_rot = ctk.CTkComboBox(
            f_param, values=["2", "3", "4", "5", "6"], width=80, height=34)
        self.combo_meses_rot.set("3")
        self.combo_meses_rot.pack(side="left", padx=8)
        ctk.CTkLabel(f_param, text="meses sin venta = sin movimiento",
                     font=("Arial", 13)).pack(side="left")

        ctk.CTkFrame(card, height=1, fg_color=GRIS_3).grid(
            row=10, column=0, sticky="ew", padx=24, pady=4)

        # ── PASO 4: carpeta destino y generar ────────────────
        self._paso_rot(card, 11, "PASO 4", "Generar el reporte",
                       "Elige dónde guardar y presiona el botón.")

        self.lbl_rot_dest = ctk.CTkLabel(card, text="Sin carpeta seleccionada",
                                         text_color="#888", font=("Arial", 11))
        self.lbl_rot_dest.grid(row=12, column=0, sticky="w", padx=36, pady=(0, 4))

        f_btns = ctk.CTkFrame(card, fg_color="transparent")
        f_btns.grid(row=13, column=0, sticky="w", padx=36, pady=(0, 16))

        ctk.CTkButton(f_btns, text="📁  Elegir carpeta",
                      fg_color=GRIS_3, height=38, width=180,
                      command=self._elegir_rot_dest).pack(side="left", padx=(0, 12))

        self.btn_generar_rot = ctk.CTkButton(
            f_btns, text="🔁  Generar Rotación",
            fg_color=CAFE, hover_color="#5A2E00",
            height=38, width=200, font=("Arial", 14, "bold"),
            command=self.ejecutar_rotacion)
        self.btn_generar_rot.pack(side="left")

        self.lbl_rot_status = ctk.CTkLabel(
            card, text="", font=("Arial", 12), wraplength=560, justify="left")
        self.lbl_rot_status.grid(row=14, column=0, padx=36, pady=(0, 20))

        self._rot_destino = None

    def _paso_rot(self, parent, row, num, titulo, desc):
        f = ctk.CTkFrame(parent, fg_color="transparent")
        f.grid(row=row, column=0, sticky="w", padx=24, pady=(16, 2))
        ctk.CTkLabel(f, text=f"  {num} ", font=("Arial", 10, "bold"),
                     text_color=CAFE, fg_color=GRIS_3,
                     corner_radius=4, width=54).pack(side="left")
        ctk.CTkLabel(f, text=f"  {titulo}",
                     font=("Arial", 14, "bold")).pack(side="left")
        ctk.CTkLabel(parent, text=desc, font=("Arial", 11), text_color="#888",
                     justify="left", wraplength=560).grid(
            row=row + 1 if False else row, column=0,
            sticky="w", padx=36, pady=(0, 0))
        # Descripción debajo del título
        lbl = ctk.CTkLabel(parent, text=desc, font=("Arial", 11),
                           text_color="#888", justify="left", wraplength=560)
        lbl.grid(row=row, column=0, sticky="w", padx=90, pady=(16, 0))

    def _elegir_rot_exis(self):
        ruta = filedialog.askopenfilename(
            title="Archivo de existencias",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")])
        if ruta:
            self._rot_existencias = ruta
            self.lbl_rot_exis.configure(
                text=f"✅  {Path(ruta).name}", text_color=VERDE)

    def _agregar_rot_ventas(self):
        ruta = filedialog.askopenfilename(
            title="Archivo de ventas",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")])
        if not ruta:
            return
        self._rot_ventas.append(ruta)
        idx = len(self._rot_ventas)
        nombre = Path(ruta).name
        f = ctk.CTkFrame(self.frame_ventas_lista, fg_color="transparent")
        f.pack(fill="x", pady=2)
        ctk.CTkLabel(f, text=f"Año {idx}: ✅  {nombre}",
                     font=("Arial", 11), text_color=VERDE).pack(side="left")
        ctk.CTkButton(f, text="✕", width=28, height=24, fg_color=ROJO,
                      command=lambda r=ruta, fr=f: self._quitar_rot_ventas(r, fr)).pack(
            side="left", padx=6)

    def _quitar_rot_ventas(self, ruta, frame_row):
        if ruta in self._rot_ventas:
            self._rot_ventas.remove(ruta)
        frame_row.destroy()

    def _elegir_rot_dest(self):
        carpeta = filedialog.askdirectory(title="Carpeta de destino")
        if carpeta:
            self._rot_destino = carpeta
            self.lbl_rot_dest.configure(text=f"✅  {carpeta}", text_color=VERDE)

    def ejecutar_rotacion(self):
        if not self._rot_existencias:
            self.lbl_rot_status.configure(
                text="⚠️ Falta el archivo de existencias (Paso 1).", text_color=NARANJA)
            return
        if not self._rot_ventas:
            self.lbl_rot_status.configure(
                text="⚠️ Agrega al menos un archivo de ventas (Paso 2).", text_color=NARANJA)
            return
        if not self._rot_destino:
            self.lbl_rot_status.configure(
                text="⚠️ Elige la carpeta de destino (Paso 4).", text_color=NARANJA)
            return

        n_meses = int(self.combo_meses_rot.get())
        ts = __import__('datetime').datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta_out = str(Path(self._rot_destino) / f"ROTACION_{ts}.xlsx")

        self.btn_generar_rot.configure(state="disabled", text="Generando...")
        self.lbl_rot_status.configure(
            text="⏳ Procesando datos, por favor espera...", text_color="#888")
        self.update()

        def hilo():
            ok, ruta, resumen = backend.generar_rotacion(
                ruta_existencias=self._rot_existencias,
                ruta_ventas_lista=self._rot_ventas,
                meses_sin_movimiento=n_meses,
                ruta_salida=ruta_out,
            )
            self.after(0, lambda: self._post_rotacion(ok, ruta, resumen))

        threading.Thread(target=hilo, daemon=True).start()

    def _post_rotacion(self, ok, ruta, resumen):
        self.btn_generar_rot.configure(state="normal", text="🔁  Generar Rotación")
        if ok:
            txt = (f"✅ Reporte generado exitosamente\n"
                   f"   {resumen['total']:,} productos procesados\n"
                   f"   🟡 {resumen['sin_mov']:,} sin movimiento (últimos {resumen['ultimos_n']} meses)\n"
                   f"   🔴 {resumen['nulo']:,} con nulo desplazamiento total\n"
                   f"   ✅ {resumen['con_mov']:,} con movimiento reciente\n"
                   f"   📄 {ruta}")
            self.lbl_rot_status.configure(text=txt, text_color=VERDE)
            messagebox.showinfo("✅ Rotación generada", txt)
        else:
            self.lbl_rot_status.configure(text=f"❌ {resumen}", text_color=ROJO)
            messagebox.showerror("Error", resumen)

    # ════════════════════════════════════════════════════════
    # PANTALLA SEPARAR
    # ════════════════════════════════════════════════════════
    def _pantalla_separar(self, frame):
        frame.grid_columnconfigure(0, weight=1)
        frame.grid_rowconfigure(0, weight=1)

        centro = ctk.CTkFrame(frame, fg_color="transparent")
        centro.grid(row=0, column=0)

        ctk.CTkLabel(centro, text="✂️  Separar por Sucursales",
                     font=("Arial", 24, "bold")).pack(pady=(0, 8))
        ctk.CTkLabel(
            centro,
            text="Toma un archivo maestro con columnas por sucursal\n"
                 "y genera un Excel con una pestaña dedicada a cada una.",
            font=("Arial", 13), text_color="#888", justify="center").pack(pady=(0, 30))

        card = ctk.CTkFrame(centro, fg_color=GRIS_2, corner_radius=16, width=520)
        card.pack()

        def paso(num, txt):
            f = ctk.CTkFrame(card, fg_color="transparent")
            f.pack(anchor="w", padx=24, pady=(16, 0))
            ctk.CTkLabel(f, text=f"  {num} ", font=("Arial", 10, "bold"),
                         text_color=NARANJA, fg_color=GRIS_3,
                         corner_radius=4, width=54).pack(side="left")
            ctk.CTkLabel(f, text=f"  {txt}",
                         font=("Arial", 13, "bold")).pack(side="left")

        paso("PASO 1", "Selecciona el archivo fuente")
        self.lbl_sep_origen = ctk.CTkLabel(card, text="Sin archivo seleccionado",
                                           text_color="#888", font=("Arial", 11))
        self.lbl_sep_origen.pack(pady=4)
        ctk.CTkButton(card, text="📂  Elegir archivo",
                      fg_color=GRIS_3, height=36, width=200,
                      command=self._elegir_origen_sep).pack(pady=8)

        ctk.CTkFrame(card, height=1, fg_color=GRIS_3).pack(fill="x", padx=24, pady=10)

        paso("PASO 2", "Elige dónde guardar el resultado")
        self.lbl_sep_destino = ctk.CTkLabel(card, text="Sin carpeta seleccionada",
                                            text_color="#888", font=("Arial", 11))
        self.lbl_sep_destino.pack(pady=4)
        ctk.CTkButton(card, text="📁  Elegir carpeta",
                      fg_color=GRIS_3, height=36, width=200,
                      command=self._elegir_destino_sep).pack(pady=8)

        ctk.CTkFrame(card, height=1, fg_color=GRIS_3).pack(fill="x", padx=24, pady=10)

        paso("PASO 3", "Generar el archivo separado")
        self.btn_separar = ctk.CTkButton(
            card, text="✂️  Separar en Pestañas por Sucursal",
            fg_color=NARANJA, hover_color="#C06A1A",
            height=46, width=300, font=("Arial", 14, "bold"),
            command=self.ejecutar_separar)
        self.btn_separar.pack(pady=14)
        self.lbl_sep_status = ctk.CTkLabel(
            card, text="", font=("Arial", 12), wraplength=460, justify="center")
        self.lbl_sep_status.pack(pady=(0, 20))

    def _elegir_origen_sep(self):
        ruta = filedialog.askopenfilename(
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")])
        if ruta:
            self._sep_origen = ruta
            self.lbl_sep_origen.configure(
                text=f"✅  {Path(ruta).name}", text_color=VERDE)

    def _elegir_destino_sep(self):
        carpeta = filedialog.askdirectory()
        if carpeta:
            self._sep_destino = carpeta
            self.lbl_sep_destino.configure(text=f"✅  {carpeta}", text_color=VERDE)

    def ejecutar_separar(self):
        if not self._sep_origen:
            self.lbl_sep_status.configure(
                text="⚠️ Selecciona el archivo fuente.", text_color=NARANJA); return
        if not self._sep_destino:
            self.lbl_sep_status.configure(
                text="⚠️ Selecciona la carpeta de destino.", text_color=NARANJA); return

        ts = __import__('datetime').datetime.now().strftime("%Y%m%d_%H%M")
        ruta_out = f"{self._sep_destino}/Inventario_Por_Sucursal_{ts}.xlsx"
        self.btn_separar.configure(state="disabled", text="Procesando...")
        self.lbl_sep_status.configure(text="Separando datos...", text_color="#888")
        self.update()

        threading.Thread(
            target=lambda: self.after(
                0, lambda: self._post_separar(
                    *backend.separar_por_sucursales(self._sep_origen, ruta_out))),
            daemon=True).start()

    def _post_separar(self, ok, msg):
        self.btn_separar.configure(state="normal",
                                   text="✂️  Separar en Pestañas por Sucursal")
        self.lbl_sep_status.configure(text=msg, text_color=VERDE if ok else ROJO)
        if ok: messagebox.showinfo("¡Listo!", msg)

    # ════════════════════════════════════════════════════════
    # CARGA MAESTRO
    # ════════════════════════════════════════════════════════
    def cargar_maestro(self):
        ruta = filedialog.askopenfilename(
            title="Selecciona el archivo Maestro",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm *.xlsb"),
                       ("Todos", "*.*")])
        if not ruta: return
        nombre = Path(ruta).name
        self.btn_cargar_inicio.configure(state="disabled", text="Cargando...")
        self.lbl_progreso.configure(text=f"⏳ Procesando {nombre}…", text_color="#888")
        self.update()
        threading.Thread(
            target=lambda: self._hilo_cargar(ruta, nombre), daemon=True).start()

    def _hilo_cargar(self, ruta, nombre):
        df, msg = backend.cargar_excel_inteligente(ruta)
        if df is not None:
            df_vis, alertas = backend.calcular_analisis_completo(df)
            self.after(0, lambda: self._post_carga(df, df_vis, alertas, msg, nombre))
        else:
            self.after(0, lambda: self._post_carga(None, None, [], msg, nombre))

    def _post_carga(self, df, df_vis, alertas, msg, nombre):
        self.btn_cargar_inicio.configure(state="normal", text="Seleccionar archivo...")
        if df is not None:
            self.df_crudo = df; self.df_visual = df_vis; self.alertas = alertas
            self.cols_visibles = list(df.columns); self.cols_config = []
            self.lbl_progreso.configure(text=f"✅ {msg}", text_color=VERDE)
            self.lbl_archivo.configure(text=f"📄 {nombre}", text_color=VERDE)
            self.btn_guardar.configure(state="normal")
            self.btn_exportar.configure(
                state="normal" if any(a['tipo'] == 'TRASPASO' for a in alertas)
                else "disabled")
            self.refrescar_tabla()
            self._actualizar_combo_alertas()
            self._renderizar_alertas()
            self._navegar("inventario")
        else:
            self.lbl_progreso.configure(text="❌ Error al cargar", text_color=ROJO)
            messagebox.showerror("Error al cargar", msg)

    # ════════════════════════════════════════════════════════
    # TABLA DE INVENTARIO (colores mejorados)
    # ════════════════════════════════════════════════════════
    def refrescar_tabla(self):
        if self.df_visual is None: return
        texto = self.entry_busq.get().lower() if hasattr(self, 'entry_busq') else ""
        df_pd = self.df_visual.copy()
        col_n = next((c for c in ['Artículo','Articulos','Descripción']
                      if c in df_pd.columns), 'Clave')

        if texto:
            mask  = (df_pd[col_n].astype(str).str.lower().str.contains(texto, na=False) |
                     df_pd['Clave'].astype(str).str.contains(texto, na=False))
            df_pd = df_pd[mask]

        total = len(df_pd)
        self.total_pags = max(1, math.ceil(total / self.por_pagina))
        if self.pagina > self.total_pags: self.pagina = self.total_pags

        ini   = (self.pagina - 1) * self.por_pagina
        cols  = [c for c in self.cols_visibles if c in df_pd.columns]
        df_sh = df_pd[cols].iloc[ini: ini + self.por_pagina]

        if cols != self.cols_config:
            self.tabla["columns"] = cols
            for col in cols:
                self.tabla.heading(col, text=col)
                w = 110 if col == 'Clave' else 300 if col == col_n else 100
                self.tabla.column(col, width=w, minwidth=50, stretch=False)
            self.cols_config = cols

        self.tabla.delete(*self.tabla.get_children())
        suc_cols = [c for c in cols if c.upper() in [s.upper() for s in backend.SUCURSALES]]

        for i, row in enumerate(df_sh.itertuples(index=False)):
            vals = ["" if str(x) in ("nan", "None") else x for x in row]

            # Determinar tag de color según peor existencia en sucursales
            tag = "par" if i % 2 == 0 else "normal"
            for col in suc_cols:
                idx = cols.index(col)
                v   = str(vals[idx])
                if "❌" in v: tag = "critico"; break
                if "⚠️" in v: tag = "bajo"
            else:
                if tag not in ("critico", "bajo"):
                    for col in suc_cols:
                        idx = cols.index(col)
                        if "✅" in str(vals[idx]):
                            tag = "sobra"

            self.tabla.insert("", "end", values=vals, tags=(tag,))

        self.lbl_pag_tabla.configure(
            text=f"Página {self.pagina} de {self.total_pags}  •  {total:,} productos")
        self.btn_prev.configure(state="normal" if self.pagina > 1 else "disabled")
        self.btn_next.configure(state="normal" if self.pagina < self.total_pags else "disabled")

    def _pag_anterior(self):
        if self.pagina > 1: self.pagina -= 1; self.refrescar_tabla()

    def _pag_siguiente(self):
        if self.pagina < self.total_pags: self.pagina += 1; self.refrescar_tabla()

    def _copiar_clave(self):
        sel = self.tabla.selection()
        if sel: self.clipboard_clear(); self.clipboard_append(str(self.tabla.item(sel[0])['values'][0]))

    def _copiar_nombre(self):
        sel = self.tabla.selection()
        if sel: self.clipboard_clear(); self.clipboard_append(str(self.tabla.item(sel[0])['values'][1]))

    def abrir_filtro_columnas(self):
        if self.df_crudo is None: return
        top = ctk.CTkToplevel(self)
        top.title("Columnas visibles")
        top.geometry("340x520")
        top.attributes("-topmost", True)

        ctk.CTkLabel(top, text="Columnas a mostrar:",
                     font=("Arial", 13, "bold")).pack(pady=12)
        f_b = ctk.CTkFrame(top, fg_color="transparent")
        f_b.pack(fill="x", padx=15, pady=4)
        ctk.CTkButton(f_b, text="✅ Todas", width=80,
                      command=lambda: [v.set(True)  for v in self.chk_vars.values()]).pack(side="left", padx=5)
        ctk.CTkButton(f_b, text="❌ Ninguna", width=80,
                      command=lambda: [v.set(False) for v in self.chk_vars.values()]).pack(side="right", padx=5)

        scroll = ctk.CTkScrollableFrame(top)
        scroll.pack(fill="both", expand=True, padx=10, pady=8)

        col_n = next((c for c in ['Artículo','Articulos'] if c in self.df_crudo.columns), 'Clave')
        fijas = {'Clave', col_n}
        self.chk_vars = {}
        for col in self.df_crudo.columns:
            if col in fijas: continue
            var = ctk.BooleanVar(value=col in self.cols_visibles)
            ctk.CTkCheckBox(scroll, text=col, variable=var).pack(anchor="w", pady=4)
            self.chk_vars[col] = var

        ctk.CTkButton(top, text="Aplicar", fg_color=VERDE, height=38,
                      command=lambda: self._aplicar_cols(top, list(fijas))).pack(pady=10)

    def _aplicar_cols(self, top, fijas):
        self.cols_visibles = fijas + [c for c, v in self.chk_vars.items() if v.get()]
        self.cols_config   = []
        self.refrescar_tabla()
        top.destroy()

    # ════════════════════════════════════════════════════════
    # ALERTAS
    # ════════════════════════════════════════════════════════
    def _actualizar_combo_alertas(self):
        destinos = sorted({a['destino'] for a in self.alertas
                           if a['destino'] not in ('VARIAS', 'VARIAS SUCURSALES')})
        self.combo_filtro_alertas.configure(
            values=["Todas las alertas", "⚠️ Solo compras urgentes"] + destinos)
        self.combo_filtro_alertas.set("Todas las alertas")

        for w in self.frame_badges.winfo_children(): w.destroy()
        t = sum(1 for a in self.alertas if a['tipo'] == 'TRASPASO')
        c = sum(1 for a in self.alertas if a['tipo'] == 'COMPRA')
        for txt, val, color in [
            ("Traspasos sugeridos", t, AZUL), ("Compras urgentes", c, ROJO)]:
            badge = ctk.CTkFrame(self.frame_badges, fg_color=GRIS_2, corner_radius=10)
            badge.pack(side="left", padx=10, pady=6)
            ctk.CTkLabel(badge, text=str(val), font=("Arial", 22, "bold"),
                         text_color=color).pack(padx=20, pady=(8, 0))
            ctk.CTkLabel(badge, text=txt, font=("Arial", 11),
                         text_color="#888").pack(padx=20, pady=(0, 8))

    def _renderizar_alertas(self):
        filtro = self.combo_filtro_alertas.get()
        if filtro == "Todas las alertas":      lista = self.alertas
        elif "compras" in filtro.lower():      lista = [a for a in self.alertas if a['tipo'] == 'COMPRA']
        else:                                  lista = [a for a in self.alertas if a['destino'] == filtro]

        total = len(lista)
        self.total_pags_alertas = max(1, math.ceil(total / 20))
        if self.pagina_alertas > self.total_pags_alertas:
            self.pagina_alertas = self.total_pags_alertas

        ini   = (self.pagina_alertas - 1) * 20
        items = lista[ini: ini + 20]

        for w in self.scroll_alertas.winfo_children(): w.destroy()

        if not items:
            ctk.CTkLabel(self.scroll_alertas,
                         text="✅ Sin alertas pendientes",
                         font=("Arial", 14), text_color=VERDE).pack(pady=40)
        else:
            cols = ctk.CTkFrame(self.scroll_alertas, fg_color="transparent")
            cols.pack(fill="both", expand=True)
            cols.grid_columnconfigure((0, 1), weight=1)
            for i, item in enumerate(items):
                self._crear_tarjeta(cols, item, *divmod(i, 2))

        self.lbl_pag_alertas.configure(
            text=f"Página {self.pagina_alertas} / {self.total_pags_alertas}  •  {total} alertas")
        self.btn_a_prev.configure(state="normal" if self.pagina_alertas > 1 else "disabled")
        self.btn_a_next.configure(
            state="normal" if self.pagina_alertas < self.total_pags_alertas else "disabled")

    def _crear_tarjeta(self, parent, item, row, col):
        es_t  = item['tipo'] == 'TRASPASO'
        color = AZUL if es_t else ROJO
        card  = ctk.CTkFrame(parent, fg_color=GRIS_2, corner_radius=10,
                             border_width=1, border_color=color)
        card.grid(row=row, column=col, padx=8, pady=6, sticky="ew")
        ctk.CTkFrame(card, fg_color=color, height=4, corner_radius=2).pack(fill="x")
        ctk.CTkLabel(card, text=item['producto'][:46],
                     font=("Arial", 12, "bold"), anchor="w").pack(fill="x", padx=12, pady=(8, 0))
        ctk.CTkLabel(card, text=f"Clave: {item['clave']}",
                     font=("Arial", 10), text_color="#888", anchor="w").pack(fill="x", padx=12)
        fila = ctk.CTkFrame(card, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=8)
        if es_t:
            ctk.CTkLabel(fila, text=item['origen'],  fg_color=GRIS_3,
                         corner_radius=6, width=80).pack(side="left", padx=4)
            ctk.CTkLabel(fila, text=f"  →  Pasar {item['cantidad']}  →",
                         font=("Arial", 11, "bold"), text_color=AZUL).pack(side="left")
            ctk.CTkLabel(fila, text=item['destino'], fg_color=VERDE,
                         text_color="white", corner_radius=6, width=80).pack(side="right", padx=4)
        else:
            ctk.CTkLabel(fila, text="🛒 PROVEEDOR", fg_color=MORADO,
                         text_color="white", corner_radius=6, width=90).pack(side="left", padx=4)
            ctk.CTkLabel(fila, text="  →  COMPRAR  →",
                         font=("Arial", 11, "bold"), text_color=ROJO).pack(side="left")
            ctk.CTkLabel(fila, text="URGENTE", fg_color=ROJO,
                         text_color="white", corner_radius=6, width=70).pack(side="right", padx=4)

    def _alerta_anterior(self):
        if self.pagina_alertas > 1: self.pagina_alertas -= 1; self._renderizar_alertas()

    def _alerta_siguiente(self):
        if self.pagina_alertas < self.total_pags_alertas:
            self.pagina_alertas += 1; self._renderizar_alertas()

    # ════════════════════════════════════════════════════════
    # SINCRONIZACIÓN
    # ════════════════════════════════════════════════════════
    def ejecutar_update_fisico(self):
        if self.df_crudo is None:
            messagebox.showwarning("Atención", "Primero carga el archivo maestro."); return
        suc  = self.combo_suc_fisica.get()
        ruta = filedialog.askopenfilename(
            title=f"Reporte físico de {suc}",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")])
        if not ruta: return
        self.lbl_st_fisico.configure(text="⏳ Sincronizando...", text_color="#888")
        self.btn_subir_fisico.configure(state="disabled"); self.update()
        threading.Thread(
            target=lambda: self.after(0, lambda: self._post_sync(
                *backend.actualizar_sucursal(self.df_crudo, ruta, suc),
                self.lbl_st_fisico, self.btn_subir_fisico)),
            daemon=True).start()

    def ejecutar_update_ventas(self):
        if self.df_crudo is None:
            messagebox.showwarning("Atención", "Primero carga el archivo maestro."); return
        suc = self.combo_suc_ventas.get(); mes = self.combo_mes_ventas.get()
        anio = self.combo_anio_ventas.get(); col = f"Ventas_{suc}_{mes}_{anio}"
        ruta = filedialog.askopenfilename(
            title=f"Ventas {suc} — {mes}/{anio}",
            filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("Todos", "*.*")])
        if not ruta: return
        self.lbl_st_ventas.configure(text="⏳ Inyectando...", text_color="#888")
        self.btn_subir_ventas.configure(state="disabled"); self.update()
        threading.Thread(
            target=lambda: self.after(0, lambda: self._post_sync(
                *backend.actualizar_ventas_mes(self.df_crudo, ruta, col),
                self.lbl_st_ventas, self.btn_subir_ventas, col)),
            daemon=True).start()

    def _post_sync(self, df_new, msg, lbl, btn, nueva_col=None):
        btn.configure(state="normal")
        if df_new is not None:
            self.df_crudo = df_new
            self.df_visual, self.alertas = backend.calcular_analisis_completo(self.df_crudo)
            lbl.configure(text=f"✅ {msg}", text_color=VERDE)
            if nueva_col and nueva_col not in self.cols_visibles:
                self.cols_visibles.append(nueva_col); self.cols_config = []
            self.refrescar_tabla(); self._actualizar_combo_alertas(); self._renderizar_alertas()
            self.btn_exportar.configure(
                state="normal" if any(a['tipo'] == 'TRASPASO' for a in self.alertas)
                else "disabled")
        else:
            lbl.configure(text="❌ Error", text_color=ROJO)
            messagebox.showerror("Error de Sincronización", msg)

    # ════════════════════════════════════════════════════════
    # EXPORTAR / GUARDAR
    # ════════════════════════════════════════════════════════
    def exportar_traspasos(self):
        carpeta = filedialog.askdirectory(title="¿Dónde guardar?")
        if not carpeta: return
        ok, msg = backend.exportar_ordenes_traspaso(self.alertas, carpeta)
        if ok: messagebox.showinfo("Exportado", msg)
        else:  messagebox.showerror("Error", msg)

    def guardar_cambios(self):
        backend.crear_respaldo_automatico(self.df_crudo)
        ruta = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile="Master_Farmacia_Actualizado.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if ruta:
            ok, msg = backend.guardar_excel(self.df_crudo, ruta)
            if ok: messagebox.showinfo("Guardado",
                                       "✅ Excel guardado.\n\n🛡️ Respaldo automático en 'Respaldos_Farmacia'.")
            else:  messagebox.showerror("Error", msg)

    # ════════════════════════════════════════════════════════
    # ESTILOS TABLA
    # ════════════════════════════════════════════════════════
    def _aplicar_estilo_tabla(self):
        s = ttk.Style()
        s.theme_use("clam")
        s.configure("Treeview",
                    background=GRIS_2, foreground=BLANCO,
                    fieldbackground=GRIS_2, rowheight=28,
                    font=("Segoe UI", 10))
        s.configure("Treeview.Heading",
                    background=GRIS_3, foreground=BLANCO,
                    font=("Segoe UI", 10, "bold"), relief="flat")
        s.map("Treeview",
              background=[('selected', AZUL)],
              foreground=[('selected', BLANCO)])


if __name__ == "__main__":
    app = App()
    app.mainloop()