import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import backend
import threading
import math

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Farmacia - ERP")
        self.geometry("1400x850")

        self.df_crudo = None
        self.df_visual = None
        self.alertas_globales = []

        self.columnas_visibles = []
        self.cols_configuradas_actualmente = []

        self.pagina_actual = 1
        self.items_por_pagina = 20
        self.total_paginas = 1

        self.todas_las_sucursales = ['General', 'Moll', 'Reforma', 'Santarosa', 'Viguera', 'Etla', 'Atzompa', 'Tlacolula', 'Matriz', 'Xoxo', 'Rosario', 'Centro', 'Abastos', 'Torre medica']

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=1)

        self.tabs = ctk.CTkTabview(self)
        self.tabs.grid(row=0, column=0, sticky="nsew", padx=10, pady=5)

        self.tabs.add("Inventario Maestro")
        self.tabs.add("Sincronización (Físico & Ventas)")

        self.setup_tablero()
        self.setup_sincronizador()
        self.aplicar_estilo_tabla("Dark")

    def setup_tablero(self):
        tab = self.tabs.tab("Inventario Maestro")
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_columnconfigure(1, weight=0)
        tab.grid_rowconfigure(1, weight=1)

        frame_top = ctk.CTkFrame(tab, fg_color="transparent")
        frame_top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))

        self.btn_cargar = ctk.CTkButton(frame_top, text="📂 Cargar Archivo Maestro", command=self.cargar_maestro, font=("Arial", 12, "bold"), width=180, height=35)
        self.btn_cargar.pack(side="left", padx=5)

        self.entry_busqueda = ctk.CTkEntry(frame_top, placeholder_text="🔍 Buscar producto...", width=220, height=35)
        self.entry_busqueda.pack(side="left", padx=5)
        self.entry_busqueda.bind("<KeyRelease>", self.filtrar_tabla_texto)

        self.btn_filtro = ctk.CTkButton(frame_top, text="👁️ Ocultar Columnas", command=self.abrir_filtro_columnas, fg_color="#444", width=140, height=35)
        self.btn_filtro.pack(side="left", padx=5)

        self.switch_tema = ctk.CTkSwitch(frame_top, text="Modo Claro", command=self.cambiar_tema)
        self.switch_tema.pack(side="left", padx=10)

        lbl_guia = ctk.CTkLabel(frame_top, text="❌ Crítico(0)   ⚠️ Bajo(1-2)   ✅ Sobra(5+)", text_color="gray", font=("Arial", 11, "bold"))
        lbl_guia.pack(side="left", padx=10)

        self.btn_guardar = ctk.CTkButton(frame_top, text="💾 Guardar Excel", command=self.guardar_cambios, fg_color="#106A43", state="disabled", font=("Arial", 12, "bold"), height=35)
        self.btn_guardar.pack(side="right", padx=10)

        frame_tabla = ctk.CTkFrame(tab)
        frame_tabla.grid(row=1, column=0, sticky="nsew", padx=(0, 5))
        frame_tabla.grid_rowconfigure(0, weight=1)
        frame_tabla.grid_columnconfigure(0, weight=1)

        self.tabla = ttk.Treeview(frame_tabla)
        self.tabla.grid(row=0, column=0, sticky="nsew")

        sc_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tabla.yview)
        sc_y.grid(row=0, column=1, sticky="ns")
        sc_x = ttk.Scrollbar(frame_tabla, orient="horizontal", command=self.tabla.xview)
        sc_x.grid(row=1, column=0, sticky="ew")
        self.tabla.configure(yscrollcommand=sc_y.set, xscrollcommand=sc_x.set)

        self.tabla.bind("<Shift-MouseWheel>", self.scroll_horizontal_turbo)

        self.menu = tk.Menu(self, tearoff=0, bg="#2b2b2b", fg="white", font=("Arial", 10))
        self.menu.add_command(label="📋 Copiar Clave (ID)", command=self.copiar_clave)
        self.menu.add_command(label="📋 Copiar Nombre", command=self.copiar_nombre)
        self.tabla.bind("<Button-3>", self.mostrar_menu_contextual)

        # PANEL ALERTAS
        self.frame_alertas = ctk.CTkFrame(tab, width=360, fg_color=("gray90", "#181818"))
        self.frame_alertas.grid(row=1, column=1, sticky="nsew")
        self.frame_alertas.grid_propagate(False)

        ctk.CTkLabel(self.frame_alertas, text="SUGERENCIAS ", font=("Arial", 14, "bold"), text_color="#3B8ED0").pack(pady=(15, 5))

        self.combo_sugerencias = ctk.CTkComboBox(self.frame_alertas, values=["Todas"], command=self.reiniciar_paginacion)
        self.combo_sugerencias.pack(pady=5, padx=15, fill="x")

        self.scroll_cards = ctk.CTkScrollableFrame(self.frame_alertas, fg_color="transparent")
        self.scroll_cards.pack(fill="both", expand=True, padx=5, pady=5)

        frame_pag = ctk.CTkFrame(self.frame_alertas, height=50, fg_color="transparent")
        frame_pag.pack(fill="x", pady=5)
        self.btn_prev = ctk.CTkButton(frame_pag, text="< Ant", width=60, command=self.pag_anterior, state="disabled", fg_color="transparent", border_width=1, text_color=("black", "white"))
        self.btn_prev.pack(side="left", padx=10)
        self.lbl_pag = ctk.CTkLabel(frame_pag, text="1/1", font=("Arial", 12, "bold"))
        self.lbl_pag.pack(side="left", expand=True)
        self.btn_next = ctk.CTkButton(frame_pag, text="Sig >", width=60, command=self.pag_siguiente, state="disabled", fg_color="transparent", border_width=1, text_color=("black", "white"))
        self.btn_next.pack(side="right", padx=10)

        # NUEVO BOTÓN: EXPORTAR PARA EL CHOFER
        self.btn_exportar = ctk.CTkButton(self.frame_alertas, text="📄 Imprimir Órdenes de Traspaso", command=self.exportar_traspasos, fg_color="#8E44AD", hover_color="#732D91", state="disabled", font=("Arial", 12, "bold"), height=40)
        self.btn_exportar.pack(pady=10, padx=15, fill="x")

    def setup_sincronizador(self):
        tab = self.tabs.tab("Sincronización (Físico & Ventas)")

        # MÓDULO 1: EXISTENCIAS
        f_izq = ctk.CTkFrame(tab, fg_color=("gray85", "#252525"), corner_radius=15)
        f_izq.place(relx=0.25, rely=0.5, anchor="center", relwidth=0.45, relheight=0.7)

        ctk.CTkLabel(f_izq, text="📦 ACTUALIZAR INVENTARIO FÍSICO", font=("Arial", 18, "bold")).pack(pady=(40, 10))
        ctk.CTkLabel(f_izq, text="Actualiza la cantidad de cajas actuales en tienda.", font=("Arial", 12), text_color="gray").pack(pady=5)

        self.combo_update_suc = ctk.CTkComboBox(f_izq, values=self.todas_las_sucursales, width=280, height=35)
        self.combo_update_suc.pack(pady=20)

        self.btn_update = ctk.CTkButton(f_izq, text="📂 Subir Excel de Tienda", command=self.ejecutar_actualizacion_sucursal, height=45, width=280, font=("Arial", 14, "bold"))
        self.btn_update.pack(pady=10)

        self.lbl_status_suc = ctk.CTkLabel(f_izq, text="", text_color="gray")
        self.lbl_status_suc.pack(pady=20)

        # MÓDULO 2: VENTAS PRECISAS (SUCURSAL, MES, AÑO)
        f_der = ctk.CTkFrame(tab, fg_color=("gray85", "#202A35"), corner_radius=15)
        f_der.place(relx=0.75, rely=0.5, anchor="center", relwidth=0.45, relheight=0.7)

        ctk.CTkLabel(f_der, text="📈 INYECTAR VENTAS DEL MES", font=("Arial", 18, "bold"), text_color="#4facfe").pack(pady=(30, 5))
        ctk.CTkLabel(f_der, text="Añade historial de ventas exacto para sugerencias.", font=("Arial", 12), text_color="gray").pack(pady=(0, 15))

        self.combo_ventas_sucursal = ctk.CTkComboBox(f_der, values=["GLOBAL"] + self.todas_las_sucursales, width=280, height=35)
        self.combo_ventas_sucursal.set("Selecciona la Sucursal")
        self.combo_ventas_sucursal.pack(pady=5)

        self.combo_ventas_mes = ctk.CTkComboBox(f_der, values=['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN', 'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC'], width=280, height=35)
        self.combo_ventas_mes.set("Selecciona el Mes")
        self.combo_ventas_mes.pack(pady=5)

        self.combo_ventas_anio = ctk.CTkComboBox(f_der, values=['2025', '2026', '2027'], width=280, height=35)
        self.combo_ventas_anio.set("Selecciona el Año")
        self.combo_ventas_anio.pack(pady=5)

        self.btn_update_ventas = ctk.CTkButton(f_der, text="📂 Subir Reporte de Ventas", command=self.ejecutar_actualizacion_ventas, height=45, width=280, font=("Arial", 14, "bold"), fg_color="#2E86C1", hover_color="#2471A3")
        self.btn_update_ventas.pack(pady=15)

        self.lbl_status_ven = ctk.CTkLabel(f_der, text="", text_color="gray")
        self.lbl_status_ven.pack(pady=5)

    def mostrar_menu_contextual(self, event):
        item = self.tabla.identify_row(event.y)
        if item:
            self.tabla.selection_set(item)
            self.menu.post(event.x_root, event.y_root)

    def copiar_clave(self):
        seleccion = self.tabla.selection()
        if not seleccion: return
        self.clipboard_clear(); self.clipboard_append(str(self.tabla.item(seleccion[0])['values'][0]))

    def copiar_nombre(self):
        seleccion = self.tabla.selection()
        if not seleccion: return
        self.clipboard_clear(); self.clipboard_append(str(self.tabla.item(seleccion[0])['values'][1]))

    def scroll_horizontal_turbo(self, event):
        if event.delta: self.tabla.xview_scroll(-1 * (event.delta // 120) * 4, "units")
        return "break"

    def cambiar_tema(self):
        modo = "Light" if self.switch_tema.get() == 1 else "Dark"
        ctk.set_appearance_mode(modo)
        self.aplicar_estilo_tabla(modo)

    def aplicar_estilo_tabla(self, modo):
        style = ttk.Style()
        style.theme_use("clam")
        if modo == "Dark": bg = "#2b2b2b"; fg = "white"; head = "#1f538d"; sel = "#106A43"
        else: bg = "white"; fg = "black"; head = "#d1d5db"; sel = "#4facfe"
        style.configure("Treeview", background=bg, foreground=fg, fieldbackground=bg, rowheight=28, font=("Segoe UI", 10))
        style.configure("Treeview.Heading", background=head, foreground="white" if modo=="Dark" else "black", font=("Segoe UI", 10, "bold"), relief="flat")
        style.map("Treeview", background=[('selected', sel)], foreground=[('selected', 'white')])

    def cargar_maestro(self):
        ruta = filedialog.askopenfilename(title="Selecciona el archivo Maestro Original")
        if not ruta: return
        self.btn_cargar.configure(state="disabled", text="Procesando...")
        threading.Thread(target=self.hilo_cargar, args=(ruta,)).start()

    def hilo_cargar(self, ruta):
        df, msg = backend.cargar_excel_inteligente(ruta)
        if df is not None:
            df_visual, alertas = backend.calcular_analisis_completo(df)
            self.after(0, lambda: self.post_carga(df, df_visual, alertas, msg))
        else:
            self.after(0, lambda: self.post_carga(None, None, [], msg))

    def post_carga(self, df_crudo, df_visual, alertas, msg):
        self.btn_cargar.configure(state="normal", text="📂 Cargar Archivo Maestro")

        if df_crudo is not None:
            self.df_crudo = df_crudo
            self.df_visual = df_visual
            self.alertas_globales = alertas
            self.btn_guardar.configure(state="normal")

            if any(a['tipo'] == 'TRASPASO' for a in alertas):
                self.btn_exportar.configure(state="normal")
            else:
                self.btn_exportar.configure(state="disabled")

            self.columnas_visibles = list(df_crudo.columns)
            self.cols_configuradas_actualmente = []

            messagebox.showinfo("Carga Exitosa", msg)
            self.refrescar_tabla()
            self.post_alertas()
        else:
            messagebox.showerror("Error de Carga", msg)

    def filtrar_tabla_texto(self, event=None):
        self.refrescar_tabla()

    def refrescar_tabla(self):
        if self.df_visual is None: return
        texto = self.entry_busqueda.get().lower()
        df_view = self.df_visual.copy()

        col_nom = 'Clave'
        for c in ['Articulos', 'Artículo', 'Descripción']:
            if c in df_view.columns: col_nom = c; break

        if texto:
            mask = df_view[col_nom].astype(str).str.lower().str.contains(texto) | df_view['Clave'].astype(str).str.contains(texto)
            df_view = df_view[mask]

        cols_validas = [c for c in self.columnas_visibles if c in df_view.columns]
        df_display = df_view[cols_validas].head(100)

        if cols_validas != self.cols_configuradas_actualmente:
            self.tabla.delete(*self.tabla.get_children())
            self.tabla["columns"] = cols_validas
            self.tabla["show"] = "headings"

            for col in cols_validas:
                self.tabla.heading(col, text=col)
                if col == 'Clave': w = 110
                elif col == col_nom: w = 320
                elif any(x.lower() == str(col).lower() for x in self.todas_las_sucursales): w = 90
                else: w = 90 # Un poco más ancho para nombres como "Ventas_Moll_MAR"
                self.tabla.column(col, width=w, minwidth=50, stretch=False)

            self.cols_configuradas_actualmente = cols_validas

        self.tabla.delete(*self.tabla.get_children())
        for row in df_display.itertuples(index=False):
            vals = ["" if str(x) == "nan" else x for x in list(row)]
            self.tabla.insert("", "end", values=vals)

    def abrir_filtro_columnas(self):
        if self.df_crudo is None: return
        top = ctk.CTkToplevel(self)
        top.title("Mostrar/Ocultar Columnas")
        top.geometry("350x550")
        top.attributes("-topmost", True)

        fr_btns = ctk.CTkFrame(top)
        fr_btns.pack(fill="x", padx=10, pady=5)
        ctk.CTkButton(fr_btns, text="✅ Todas", width=80, command=lambda: self.marcar_todas(True)).pack(side="left", padx=5)
        ctk.CTkButton(fr_btns, text="❌ Ninguna", width=80, command=lambda: self.marcar_todas(False)).pack(side="right", padx=5)

        scroll = ctk.CTkScrollableFrame(top)
        scroll.pack(fill="both", expand=True, padx=10, pady=5)

        col_nom = 'Clave'
        for c in ['Articulos', 'Artículo']:
            if c in self.df_crudo.columns: col_nom = c; break

        cols_fijas = ['Clave', col_nom]
        cols_opcionales = [c for c in self.df_crudo.columns if c not in cols_fijas]

        self.check_vars = {}
        for col in cols_opcionales:
            var = ctk.BooleanVar(value=col in self.columnas_visibles)
            chk = ctk.CTkCheckBox(scroll, text=col, variable=var)
            chk.pack(anchor="w", pady=5)
            self.check_vars[col] = var

        ctk.CTkButton(top, text="Aplicar Filtros", fg_color="#106A43", command=lambda: self.aplicar_filtro_multi(top, cols_fijas)).pack(pady=10)

    def marcar_todas(self, val):
        for v in self.check_vars.values(): v.set(val)

    def aplicar_filtro_multi(self, top, cols_fijas):
        nuevas = cols_fijas.copy()
        for col, var in self.check_vars.items():
            if var.get(): nuevas.append(col)
        if set(nuevas) != set(self.cols_configuradas_actualmente):
            self.cols_configuradas_actualmente = []
        self.columnas_visibles = nuevas
        self.refrescar_tabla()
        top.destroy()

    def post_alertas(self):
        destinos = sorted(list(set([d['destino'] for d in self.alertas_globales if d['destino'] not in ['VARIAS SUCURSALES', 'VARIAS']])))
        self.combo_sugerencias.configure(values=["Todas", "⚠️ SOLO COMPRAS"] + destinos)
        self.reiniciar_paginacion()

    def reiniciar_paginacion(self, event=None):
        self.pagina_actual = 1
        self.renderizar_alertas()

    def renderizar_alertas(self):
        filtro = self.combo_sugerencias.get()
        if filtro == "Todas": lista = self.alertas_globales
        elif filtro == "⚠️ SOLO COMPRAS": lista = [x for x in self.alertas_globales if x['tipo'] == 'COMPRA']
        else: lista = [x for x in self.alertas_globales if x['destino'] == filtro]

        total = len(lista)
        if total == 0:
            self.limpiar_alertas()
            ctk.CTkLabel(self.scroll_cards, text="✅ Inventario Sano. Nada pendiente.", text_color="gray", font=("Arial", 12)).pack(pady=30)
            self.actualizar_btns_pag(0); return

        self.total_paginas = math.ceil(total / self.items_por_pagina)
        if self.pagina_actual > self.total_paginas: self.pagina_actual = self.total_paginas

        ini = (self.pagina_actual - 1) * self.items_por_pagina
        fin = ini + self.items_por_pagina
        items_show = lista[ini:fin]

        self.limpiar_alertas()
        for item in items_show: self.crear_tarjeta(item)
        self.actualizar_btns_pag(total)

    def limpiar_alertas(self):
        for w in self.scroll_cards.winfo_children(): w.destroy()

    def crear_tarjeta(self, item):
        card = ctk.CTkFrame(self.scroll_cards, border_width=1, border_color="#333", corner_radius=8)
        card.pack(fill="x", pady=4, padx=2)
        ctk.CTkLabel(card, text=item['producto'][:40], font=("Arial", 12, "bold"), anchor="w").pack(fill="x", padx=8, pady=(8,0))
        ctk.CTkLabel(card, text=f"ID: {item['clave']}", font=("Arial", 10), text_color="gray", anchor="w").pack(fill="x", padx=8)
        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(fill="x", padx=5, pady=5)
        if item['tipo'] == 'TRASPASO':
            ctk.CTkLabel(row, text=item['origen'], fg_color="#444", text_color="white", corner_radius=4, width=70).pack(side="left")
            ctk.CTkLabel(row, text=f"➡ PASAR {item['cantidad']} ➡", text_color="#3B8ED0", font=("Arial", 11, "bold")).pack(side="left", expand=True)
            ctk.CTkLabel(row, text=item['destino'], fg_color="#106A43", text_color="white", corner_radius=4, width=70).pack(side="right")
        else:
            ctk.CTkLabel(row, text="🛒 PROVEEDOR", fg_color="#6A1054", text_color="white", corner_radius=4, width=80).pack(side="left")
            ctk.CTkLabel(row, text="➡ COMPRAR ➡", text_color="#D03B56", font=("Arial", 11, "bold")).pack(side="left", expand=True)
            ctk.CTkLabel(row, text="URGENTE", fg_color="#A32424", text_color="white", corner_radius=4, width=70).pack(side="right")

    def actualizar_btns_pag(self, total):
        self.lbl_pag.configure(text=f"{self.pagina_actual}/{self.total_paginas}")
        self.btn_prev.configure(state="normal" if self.pagina_actual > 1 else "disabled")
        self.btn_next.configure(state="normal" if self.pagina_actual < self.total_paginas else "disabled")

    def pag_siguiente(self):
        if self.pagina_actual < self.total_paginas: self.pagina_actual += 1; self.renderizar_alertas()

    def pag_anterior(self):
        if self.pagina_actual > 1: self.pagina_actual -= 1; self.renderizar_alertas()

    def exportar_traspasos(self):
        carpeta = filedialog.askdirectory(title="Selecciona dónde guardar el archivo para el Chofer")
        if not carpeta: return

        exito, msg = backend.exportar_ordenes_traspaso(self.alertas_globales, carpeta)
        if exito:
            messagebox.showinfo("Exportación Exitosa", msg)
        else:
            messagebox.showerror("Error", msg)

    def ejecutar_actualizacion_sucursal(self):
        if self.df_crudo is None:
            messagebox.showwarning("Atención", "Primero carga el Archivo Maestro en la Pestaña 1."); return
        suc = self.combo_update_suc.get()
        ruta = filedialog.askopenfilename(title=f"Selecciona el reporte físico de {suc}")
        if not ruta: return
        self.lbl_status_suc.configure(text="Sincronizando físicos...", text_color="orange"); self.update()

        df_new, msg = backend.actualizar_sucursal(self.df_crudo, ruta, suc)
        self.procesar_resultado_sync(df_new, msg, self.lbl_status_suc)

    def ejecutar_actualizacion_ventas(self):
        if self.df_crudo is None:
            messagebox.showwarning("Atención", "Primero carga el Archivo Maestro en la Pestaña 1."); return

        suc = self.combo_ventas_sucursal.get()
        mes = self.combo_ventas_mes.get()
        anio = self.combo_ventas_anio.get()

        if "Selecciona" in suc or "Selecciona" in mes or "Selecciona" in anio:
            messagebox.showerror("Faltan datos", "Por favor selecciona Sucursal, Mes y Año antes de subir el archivo."); return

        # MAGIA: Se crea un nombre de columna super claro, ej: Ventas_Moll_MAR_2026
        nombre_col_ventas = f"Ventas_{suc}_{mes}_{anio}"

        ruta = filedialog.askopenfilename(title=f"Selecciona el reporte de ventas de {suc} para {mes}")
        if not ruta: return
        self.lbl_status_ven.configure(text="Inyectando ventas...", text_color="orange"); self.update()

        df_new, msg = backend.actualizar_ventas_mes(self.df_crudo, ruta, nombre_col_ventas)
        self.procesar_resultado_sync(df_new, msg, self.lbl_status_ven)

        if df_new is not None:
            if nombre_col_ventas not in self.columnas_visibles:
                self.columnas_visibles.append(nombre_col_ventas)
                self.cols_configuradas_actualmente = []
                self.refrescar_tabla()

    def procesar_resultado_sync(self, df_new, msg, label_ui):
        if df_new is not None:
            self.df_crudo = df_new
            self.df_visual, self.alertas_globales = backend.calcular_analisis_completo(self.df_crudo)

            label_ui.configure(text="¡Completado!", text_color="green")
            messagebox.showinfo("Éxito", msg)

            self.btn_exportar.configure(state="normal" if any(a['tipo'] == 'TRASPASO' for a in self.alertas_globales) else "disabled")

            self.refrescar_tabla()
            self.post_alertas()
        else:
            label_ui.configure(text="Error.", text_color="red")
            messagebox.showerror("Error de Sincronización", msg)

    def guardar_cambios(self):
        backend.crear_respaldo_automatico(self.df_crudo)
        ruta = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Master_Farmacia_Actualizado.xlsx")
        if ruta:
            backend.guardar_excel(self.df_crudo, ruta)
            messagebox.showinfo("Operación Exitosa", "Excel guardado exitosamente.\n\n🛡️ Nota: Se creó un respaldo automático en la carpeta 'Respaldos_Farmacia'.")

if __name__ == "__main__":
    app = App()
    app.mainloop()