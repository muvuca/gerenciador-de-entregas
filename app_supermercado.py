import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import customtkinter as ctk
import sqlite3
from datetime import datetime
import shutil
import os
from tkcalendar import Calendar
# Importações necessárias para impressão direta no Windows
try:
    import win32print
    import win32ui
    import win32con
except ImportError:
    pass

ctk.set_appearance_mode("System")


class AppEntregas(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Sistema de Gestão de Entregas Profissional")
        self.state('zoomed')
        self.after(100, lambda: self.state('zoomed'))

        self.protocol("WM_DELETE_WINDOW", self.fechar_programa)
        self.dia_iniciado = False
        self.campo_alvo = None
        
        # Variáveis para controle do total oculto
        self.total_visivel = False
        self.valor_total_atual = 0.0

        self.conn = sqlite3.connect(
            'dados_supermercado.db', isolation_level=None)
        self.cursor = self.conn.cursor()
        self.setup_db()

        self.style = ttk.Style()
        self.style.configure("Treeview", font=("Arial", 12), rowheight=30)
        self.style.configure("Treeview.Heading", font=("Arial", 13, "bold"))

        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # --- BARRA LATERAL ---
        self.sidebar = ctk.CTkFrame(self, width=220, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")

        ctk.CTkLabel(self.sidebar, text="CONTROLE",
                     font=("Arial", 18, "bold")).pack(pady=20)
        self.btn_iniciar = ctk.CTkButton(
            self.sidebar, text="Iniciar Dia", fg_color="green", command=self.iniciar_dia)
        self.btn_iniciar.pack(pady=5, padx=20)
        self.btn_finalizar = ctk.CTkButton(
            self.sidebar, text="Finalizar Dia", fg_color="#8B0000", command=self.finalizar_dia, state="disabled")
        self.btn_finalizar.pack(pady=5, padx=20)

        ctk.CTkLabel(self.sidebar, text="RESUMO FILTRADO",
                     font=("Arial", 14, "bold")).pack(pady=(25, 5))
        self.frame_resumo = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        self.frame_resumo.pack(pady=5, padx=10, fill="x")

        # Container para o Total e o Olhinho
        self.subframe_total = ctk.CTkFrame(self.frame_resumo, fg_color="transparent")
        self.subframe_total.pack(pady=2)

        self.lbl_total_valor = ctk.CTkLabel(self.subframe_total, text="Total: R$ ****", font=(
            "Arial", 13, "bold"), text_color="#1f538d")
        self.lbl_total_valor.pack(side="left", padx=2)

        self.btn_olhinho = ctk.CTkButton(
            self.subframe_total, text="👁", width=30, height=20, 
            fg_color="transparent", text_color="gray", hover_color="#dbdbdb",
            command=self.alternar_visibilidade_total
        )
        self.btn_olhinho.pack(side="left")

        self.lbl_qtd_entregas = ctk.CTkLabel(
            self.frame_resumo, text="Entregas: 0", font=("Arial", 12))
        self.lbl_qtd_entregas.pack(pady=2)

        # --- FILTRO POR PERÍODO ---
        ctk.CTkLabel(self.sidebar, text="FILTRAR PERÍODO",
                     font=("Arial", 14, "bold")).pack(pady=(20, 5))

        self.data_inicio = datetime.now().strftime("%d/%m/%Y")
        self.data_fim = datetime.now().strftime("%d/%m/%Y")

        self.btn_data_inicio = ctk.CTkButton(
            self.sidebar, text="Início: --/--/----", command=lambda: self.abrir_calendario("inicio"), state="disabled")
        self.btn_data_inicio.pack(pady=5, padx=20)

        self.btn_data_fim = ctk.CTkButton(
            self.sidebar, text="Fim: --/--/----", command=lambda: self.abrir_calendario("fim"), state="disabled")
        self.btn_data_fim.pack(pady=5, padx=20)

        # --- NOVOS FILTROS ---
        ctk.CTkLabel(self.sidebar, text="FILTRAR PAGAMENTO",
                     font=("Arial", 14, "bold")).pack(pady=(15, 5))
        self.combo_filtro_pag = ctk.CTkComboBox(self.sidebar, values=["Todos"], command=lambda _: self.pesquisar(), state="disabled")
        self.combo_filtro_pag.set("Todos")
        self.combo_filtro_pag.pack(pady=5, padx=20)

        ctk.CTkLabel(self.sidebar, text="FILTRAR ENTREGADOR",
                     font=("Arial", 14, "bold")).pack(pady=(15, 5))
        self.combo_filtro_ent = ctk.CTkComboBox(self.sidebar, values=["Todos"], command=lambda _: self.pesquisar(), state="disabled")
        self.combo_filtro_ent.set("Todos")
        self.combo_filtro_ent.pack(pady=5, padx=20)

        self.btn_limpar = ctk.CTkButton(
            self.sidebar, text="Limpar Filtros", fg_color="gray", command=self.limpar_filtros, state="disabled")
        self.btn_limpar.pack(pady=15, padx=20)

        ctk.CTkLabel(self.sidebar, text="FILTRAR STATUS",
                     font=("Arial", 14, "bold")).pack(pady=(5, 5))
        self.filtro_var = ctk.StringVar(value="Todas")
        self.radio_btns = []
        for op in ["Todas", "ENTREGA PENDENTE", "SAIU PARA A ENTREGA", "ENTREGA CONCLUÍDA"]:
            txt = op.replace("ENTREGA ", "").capitalize(
            ) if op != "Todas" else "Todas"
            rb = ctk.CTkRadioButton(self.sidebar, text=txt, variable=self.filtro_var,
                                    value=op, command=self.pesquisar, state="disabled")
            rb.pack(pady=3, padx=20, anchor="w")
            self.radio_btns.append(rb)

        # --- ÁREA CENTRAL ---
        self.main_frame = ctk.CTkFrame(self)
        self.main_frame.grid(row=0, column=1, padx=20, pady=20, sticky="nsew")

        self.search_frame = ctk.CTkFrame(
            self.main_frame, fg_color="transparent")
        self.search_frame.pack(fill="x", padx=10, pady=5)

        self.lbl_pesquisa_info = ctk.CTkLabel(
            self.search_frame, text="Busca Global:", font=("Arial", 13, "bold"))
        self.lbl_pesquisa_info.pack(side="left", padx=10)

        self.ent_busca = ctk.CTkEntry(
            self.search_frame, placeholder_text="Busca por cliente ou entregador...", width=400, state="disabled")
        self.ent_busca.pack(side="left", padx=5, expand=True, fill="x")

        # BOTÃO TEMA POSICIONADO DEPOIS DA BUSCA GLOBAL
        self.btn_tema = ctk.CTkButton(
            self.search_frame, 
            text="Luz / Escuro", 
            width=100,
            fg_color="#2b2b2b", 
            hover_color="#404040", 
            command=self.alternar_tema
        )
        self.btn_tema.pack(side="right", padx=10)

        # FORMULÁRIO
        ctk.CTkLabel(self.main_frame, text="Inserir Entrega", font=(
            "Arial", 16, "bold")).pack(anchor="w", padx=20, pady=(10, 0))
        self.form = ctk.CTkFrame(self.main_frame)
        self.form.pack(fill="x", padx=10, pady=10)

        self.campos = {}
        labels = [("Cliente:", "ent_cliente"), ("Valor R$:", "ent_valor"),
                  ("Pagamento:", "ent_pagamento"), ("Entregador:", "ent_entregador")]

        vcmd = (self.register(self.validar_valor), '%P')

        for i, (lbl_txt, var_name) in enumerate(labels):
            row, col = (0, i*2) if i < 2 else (1, (i-2)*2)
            ctk.CTkLabel(self.form, text=lbl_txt).grid(
                row=row, column=col, padx=5, pady=5)

            self.campos[var_name] = ctk.CTkEntry(
                self.form, width=200, state="disabled")
            self.campos[var_name].grid(row=row, column=col+1, padx=5, pady=5)
            self.campos[var_name].bind("<Button-1>", self.checar_bloqueio)

            if var_name == "ent_valor":
                self.campos[var_name].configure(
                    validate="key", validatecommand=vcmd)

        self.btn_adicionar = ctk.CTkButton(
            self.form, text="ADICIONAR", command=self.salvar_entrega, state="disabled")
        self.btn_adicionar.grid(row=1, column=4, padx=10, pady=10)

        self.setup_tabela()

        self.menu_contexto = tk.Menu(self, tearoff=0, font=("Arial", 11))
        self.menu_contexto.add_command(
            label="📝 Editar Entrega", command=self.menu_editar_entrega)
        self.menu_contexto.add_command(
            label="🛵 Trocar Entregador", command=self.trocar_entregador)
        self.menu_contexto.add_command(
            label="🖨️ Reimprimir Comprovante", command=self.reimprimir_entrega)
        self.menu_contexto.add_separator()
        self.menu_contexto.add_command(
            label="🗑️ Excluir Entrega", command=self.menu_excluir_entrega, foreground="red")

        self.lb_sugestoes = tk.Listbox(self, height=5, font=(
            "Arial", 14), border=1, highlightthickness=0)
        self.lb_sugestoes.bind("<ButtonRelease-1>", self.selecionar_com_clique)

        self.setup_binds()

    def setup_db(self):
        self.cursor.execute(
            "CREATE TABLE IF NOT EXISTS entregas (id INTEGER PRIMARY KEY, cliente TEXT, valor REAL, pagamento TEXT, entregador TEXT, data TEXT, status TEXT)")
        self.cursor.execute(
            "CREATE TABLE IF NOT EXISTS sugestoes (tipo TEXT, nome TEXT UNIQUE)")
        for f in ["DINHEIRO", "CARTÃO", "PIX"]:
            self.cursor.execute(
                "INSERT OR IGNORE INTO sugestoes VALUES (?,?)", ("pagamento", f))
    
    def setup_tabela(self):
        self.tree = ttk.Treeview(self.main_frame, columns=(
            "ID", "Cliente", "Valor", "Pagamento", "Entregador", "Data/Hora", "Status"), show="headings")
        self.tree.tag_configure(
            'pendente', background='#ffcccc', foreground='red')
        self.tree.tag_configure(
            'saiu', background='#ffe5cc', foreground='orange')
        self.tree.tag_configure(
            'concluido', background='#ccffcc', foreground='green')
        
        for col in self.tree["columns"]:
            self.tree.heading(col, text=col)
            align = "w" if col == "Cliente" else "center"
            width_col = 250 if col == "Cliente" else "120"
            self.tree.column(col, anchor=align, width=width_col)
        
        self.tree.column("ID", width=0, stretch=tk.NO)
        self.tree.heading("ID", text="")
            
        self.tree.pack(expand=True, fill="both", padx=10, pady=10)
        self.tree.bind("<Double-1>", self.mudar_status_com_confirmacao)
        self.tree.bind("<Button-3>", self.mostrar_menu_contexto)
        self.tree.bind("<Button-2>", self.mostrar_menu_contexto)

    def mostrar_menu_contexto(self, event):
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.menu_contexto.post(event.x_root, event.y_root)

    def trocar_entregador(self):
        item_selecionado = self.tree.selection()
        if not item_selecionado: return
        v = self.tree.item(item_selecionado)['values']
        id_registro = v[0]
        self.cursor.execute("SELECT nome FROM sugestoes WHERE tipo='entregador' ORDER BY nome ASC")
        entregadores = [r[0] for r in self.cursor.fetchall()]
        jan = ctk.CTkToplevel(self)
        jan.title("Trocar Entregador")
        jan.geometry("300x200")
        jan.grab_set()
        jan.attributes("-topmost", True)
        ctk.CTkLabel(jan, text="Selecionar Entregador:", font=("Arial", 12, "bold")).pack(pady=10)
        combo_ent = ctk.CTkComboBox(jan, width=200, values=entregadores)
        combo_ent.set(v[4]); combo_ent.pack(pady=5)
        def salvar(event=None):
            nome = combo_ent.get().strip().upper()
            if nome:
                self.cursor.execute("UPDATE entregas SET entregador = ? WHERE id = ?", (nome, id_registro))
                self.cursor.execute("INSERT OR IGNORE INTO sugestoes VALUES (?,?)", ("entregador", nome))
                self.conn.commit(); self.pesquisar(); jan.destroy()
                messagebox.showinfo("Sucesso", "Entregador alterado!")
        combo_ent.bind("<Return>", salvar)
        ctk.CTkButton(jan, text="Confirmar Troca", command=salvar).pack(pady=20)

    def reimprimir_entrega(self):
        item_selecionado = self.tree.selection()
        if not item_selecionado: return
        v = self.tree.item(item_selecionado)['values']
        valor_float = float(v[2].replace("R$ ", "").replace(",", "."))
        self.imprimir_comprovante(v[1], valor_float, v[3], v[4], v[5])

    def pesquisar(self):
        termo_original = self.ent_busca.get().upper().strip()
        termo_sql = f"%{termo_original}%"
        status = self.filtro_var.get()
        pag_filtro = self.combo_filtro_pag.get()
        ent_filtro = self.combo_filtro_ent.get()

        query = "SELECT * FROM entregas WHERE 1=1"
        params = []

        if termo_original:
            query += " AND (cliente LIKE ? OR entregador LIKE ?)"
            params.extend([termo_sql, termo_sql])
        else:
            query += " AND substr(data, 7, 4) || substr(data, 4, 2) || substr(data, 1, 2) BETWEEN ? AND ?"
            d_ini = "".join(reversed(self.data_inicio.split("/")))
            d_fim = "".join(reversed(self.data_fim.split("/")))
            params.extend([d_ini, d_fim])

        if pag_filtro != "Todos":
            query += " AND pagamento = ?"
            params.append(pag_filtro)
        
        if ent_filtro != "Todos":
            query += " AND entregador = ?"
            params.append(ent_filtro)

        if status != "Todas":
            query += " AND status = ?"
            params.append(status)

        query += " ORDER BY id ASC"
        self.atualizar_tabela(query, tuple(params))

    def abrir_calendario(self, tipo):
        jan_cal = ctk.CTkToplevel(self)
        jan_cal.title("Selecionar Data"); jan_cal.grab_set(); jan_cal.attributes("-topmost", True)
        cal = Calendar(jan_cal, selectmode='day', locale='pt_BR', date_pattern='dd/mm/yyyy')
        cal.pack(pady=10, padx=10)
        def confirmar():
            data_selecionada = cal.get_date()
            if tipo == "inicio":
                self.data_inicio = data_selecionada
                self.btn_data_inicio.configure(text=f"Início: {data_selecionada}")
            else:
                self.data_fim = data_selecionada
                self.btn_data_fim.configure(text=f"Fim: {data_selecionada}")
            self.pesquisar(); jan_cal.destroy()
        ctk.CTkButton(jan_cal, text="Confirmar", command=confirmar).pack(pady=10)

    def validar_valor(self, P):
        if P == "" or P.replace(".", "", 1).replace(",", "", 1).isdigit(): return True
        return False

    def limpar_filtros(self):
        self.ent_busca.delete(0, tk.END)
        self.filtro_var.set("Todas")
        self.combo_filtro_pag.set("Todos")
        self.combo_filtro_ent.set("Todos")
        hoje = datetime.now().strftime("%d/%m/%Y")
        self.data_inicio = hoje; self.data_fim = hoje
        self.btn_data_inicio.configure(text=f"Início: {hoje}")
        self.btn_data_fim.configure(text=f"Fim: {hoje}")
        self.pesquisar()

    def iniciar_dia(self):
        self.dia_iniciado = True
        hoje = datetime.now().strftime("%d/%m/%Y")
        self.data_inicio = hoje
        self.data_fim = hoje
        
        self.btn_data_inicio.configure(text=f"Início: {hoje}", state="normal")
        self.btn_data_fim.configure(text=f"Fim: {hoje}", state="normal")
        
        for b in [self.btn_finalizar, self.btn_limpar, self.btn_adicionar]: 
            b.configure(state="normal")
            
        self.ent_busca.configure(state="normal")
        self.ent_busca.delete(0, tk.END) 
        
        for w in self.campos.values(): 
            w.configure(state="normal")
            
        for rb in self.radio_btns: 
            rb.configure(state="normal")
            
        self.btn_iniciar.configure(state="disabled")
        
        self.combo_filtro_pag.configure(state="normal")
        self.combo_filtro_ent.configure(state="normal")
        
        self.combo_filtro_pag.set("Todos")
        self.combo_filtro_ent.set("Todos")
        self.filtro_var.set("Todas")
        
        self.cursor.execute("SELECT DISTINCT nome FROM sugestoes WHERE tipo='pagamento'")
        pags = ["Todos"] + [r[0] for r in self.cursor.fetchall()]
        self.combo_filtro_pag.configure(values=pags)
        
        self.cursor.execute("SELECT DISTINCT nome FROM sugestoes WHERE tipo='entregador'")
        ents = ["Todos"] + [r[0] for r in self.cursor.fetchall()]
        self.combo_filtro_ent.configure(values=ents)
        
        self.pesquisar()
        self.campos["ent_cliente"].focus_set()

    def menu_excluir_entrega(self):
        item_selecionado = self.tree.selection()
        if not item_selecionado: return
        valores = self.tree.item(item_selecionado)['values']
        id_db, cliente = valores[0], valores[1]
        if messagebox.askyesno("Confirmar Exclusão", f"Deseja realmente EXCLUIR a entrega de {cliente}?"):
            self.cursor.execute("DELETE FROM entregas WHERE id = ?", (id_db,))
            self.pesquisar(); messagebox.showinfo("Sucesso", "Entrega excluída.")

    def menu_editar_entrega(self):
        sel = self.tree.selection()
        if not sel: return
        v = self.tree.item(sel[0])['values']
        id_reg = v[0]; nome_antigo = str(v[1]).upper().strip(); pag_antigo = str(v[3]).upper().strip()
        self.cursor.execute("SELECT nome FROM sugestoes WHERE tipo='pagamento' ORDER BY nome ASC")
        opcoes_pagamento = [r[0] for r in self.cursor.fetchall()]
        jan = ctk.CTkToplevel(self)
        jan.title("Editar Entrega"); jan.geometry("400x520"); jan.grab_set(); jan.attributes("-topmost", True)
        ctk.CTkLabel(jan, text="Nome do Cliente:", font=("Arial", 12, "bold")).pack(pady=(20, 0))
        e_cli = ctk.CTkEntry(jan, width=300); e_cli.insert(0, v[1]); e_cli.pack(pady=5)
        vcmd = (self.register(self.validar_valor), '%P')
        ctk.CTkLabel(jan, text="Valor desta Entrega R$:", font=("Arial", 12, "bold")).pack(pady=5)
        val_orig = str(v[2]).replace("R$ ", "").replace(",", ".")
        e_val = ctk.CTkEntry(jan, width=300); e_val.insert(0, val_orig); e_val.configure(validate="key", validatecommand=vcmd); e_val.pack(pady=5)
        ctk.CTkLabel(jan, text="Forma de Pagamento:", font=("Arial", 12, "bold")).pack(pady=5)
        e_pag = ctk.CTkComboBox(jan, width=300, values=opcoes_pagamento); e_pag.set(v[3]); e_pag.pack(pady=5)
        def salvar_global(event=None):
            try:
                novo_nome = e_cli.get().upper().strip(); novo_val = float(e_val.get().replace(',', '.')); novo_pag = e_pag.get().upper().strip()
                self.cursor.execute("UPDATE entregas SET cliente=? WHERE cliente=?", (novo_nome, nome_antigo))
                self.cursor.execute("UPDATE entregas SET valor=?, pagamento=? WHERE id=?", (novo_val, novo_pag, id_reg))
                self.cursor.execute("DELETE FROM sugestoes WHERE nome=?", (nome_antigo,))
                self.cursor.execute("DELETE FROM sugestoes WHERE nome=?", (pag_antigo,))
                self.cursor.execute("INSERT OR IGNORE INTO sugestoes (tipo, nome) VALUES (?, ?)", ("cliente", novo_nome))
                self.cursor.execute("INSERT OR IGNORE INTO sugestoes (tipo, nome) VALUES (?, ?)", ("pagamento", novo_pag))
                self.conn.commit(); self.pesquisar(); jan.destroy(); messagebox.showinfo("Sucesso", "Atualizado com sucesso!")
            except ValueError: messagebox.showerror("Erro", "Valor inválido!")
        e_cli.bind("<Return>", lambda e: e_val.focus_set()); e_val.bind("<Return>", lambda e: e_pag.focus_set()); e_pag.bind("<Return>", salvar_global)
        btn_frame = ctk.CTkFrame(jan, fg_color="transparent"); btn_frame.pack(pady=30)
        ctk.CTkButton(btn_frame, text="SALVAR", fg_color="green", command=salvar_global).pack(side="left", padx=10)
        ctk.CTkButton(btn_frame, text="CANCELAR", fg_color="#777777", command=jan.destroy).pack(side="left", padx=10)

    def fechar_sugestoes(self, event=None): self.lb_sugestoes.place_forget()

    def setup_binds(self):
        self.bind("<Button-1>", lambda e: self.lb_sugestoes.place_forget())
        self.lb_sugestoes.bind("<Return>", self.selecionar_com_clique)
        self.lb_sugestoes.bind("<Escape>", self.limpar_e_fechar_esc)
        for w in [self.ent_busca] + list(self.campos.values()):
            target = w._entry if hasattr(w, "_entry") else w
            target.bind("<KeyRelease>", self.logica_autocomplete)
            target.bind("<Return>", self.ao_dar_enter); target.bind("<Escape>", self.limpar_e_fechar_esc)

    def limpar_e_fechar_esc(self, event):
        self.lb_sugestoes.place_forget()
        if hasattr(event.widget, 'delete'): event.widget.delete(0, tk.END)

    def selecionar_com_clique(self, event=None):
        if self.lb_sugestoes.curselection():
            valor = self.lb_sugestoes.get(self.lb_sugestoes.curselection())
            self.campo_alvo.delete(0, tk.END); self.campo_alvo.insert(0, valor); self.lb_sugestoes.place_forget()
            if self.campo_alvo == self.ent_busca._entry: self.pesquisar()
            elif self.campo_alvo == self.campos["ent_cliente"]._entry: self.campos["ent_valor"].focus_set()
            elif self.campo_alvo == self.campos["ent_pagamento"]._entry: self.campos["ent_entregador"].focus_set()
            elif self.campo_alvo == self.campos["ent_entregador"]._entry: self.salvar_entrega()
            return "break"

    def ao_dar_enter(self, event):
        if self.lb_sugestoes.winfo_ismapped(): return self.selecionar_com_clique()
        if event.widget == self.campos["ent_cliente"]._entry: self.campos["ent_valor"].focus_set()
        elif event.widget == self.campos["ent_valor"]._entry: self.campos["ent_pagamento"].focus_set()
        elif event.widget == self.campos["ent_pagamento"]._entry: self.campos["ent_entregador"].focus_set()
        elif event.widget == self.campos["ent_entregador"]._entry: self.salvar_entrega()
        elif event.widget == self.ent_busca._entry: self.pesquisar()
        return "break"

    def logica_autocomplete(self, event):
        t = event.widget.get().upper()
        
        # LOGICA ALTERADA: Se o campo de busca global for limpo, reseta os filtros e ESCONDE as sugestões
        if event.widget == self.ent_busca._entry and not t:
            self.lb_sugestoes.place_forget()
            self.limpar_filtros()
            return

        if event.keysym == "Down" and self.lb_sugestoes.winfo_ismapped():
            self.lb_sugestoes.focus_set(); self.lb_sugestoes.selection_set(0); return
        if event.keysym in ("Up", "Return", "Escape", "Left", "Right"): return
        
        if not t: self.lb_sugestoes.place_forget(); return
        self.campo_alvo = event.widget; tipo_filtro = None
        if hasattr(self, 'campos'):
            if event.widget == self.campos["ent_cliente"]._entry: tipo_filtro = "cliente"
            elif event.widget == self.campos["ent_pagamento"]._entry: tipo_filtro = "pagamento"
            elif event.widget == self.campos["ent_entregador"]._entry: tipo_filtro = "entregador"
        
        if tipo_filtro: self.cursor.execute("SELECT DISTINCT nome FROM sugestoes WHERE tipo=? AND nome LIKE ? LIMIT 5", (tipo_filtro, f"%{t}%"))
        else: self.cursor.execute("SELECT DISTINCT nome FROM sugestoes WHERE nome LIKE ? LIMIT 5", (f"%{t}%",))
        
        dados = self.cursor.fetchall()
        if dados:
            self.lb_sugestoes.delete(0, tk.END)
            for d in dados: self.lb_sugestoes.insert(tk.END, d[0])
            x = event.widget.winfo_rootx() - self.winfo_rootx()
            y = event.widget.winfo_rooty() - self.winfo_rooty() + 35
            self.lb_sugestoes.place(x=x, y=y, width=event.widget.winfo_width()); self.lb_sugestoes.lift()
        else: self.lb_sugestoes.place_forget()

    def alternar_visibilidade_total(self):
        """Alterna entre mostrar o valor real e mostrar os asteriscos"""
        self.total_visivel = not self.total_visivel
        self.atualizar_label_total()

    def atualizar_label_total(self):
        """Atualiza apenas o texto da label do total baseada na visibilidade"""
        if self.total_visivel:
            texto = f"Total: R$ {self.valor_total_atual:.2f}".replace('.', ',')
            self.btn_olhinho.configure(text="🔒") # Troca ícone para sugerir 'fechar'
        else:
            texto = "Total: R$ ****"
            self.btn_olhinho.configure(text="👁") # Troca ícone para sugerir 'abrir'
        self.lbl_total_valor.configure(text=texto)

    def atualizar_tabela(self, query, params):
        for i in self.tree.get_children(): self.tree.delete(i)
        self.cursor.execute(query, params); dados = self.cursor.fetchall()
        t_v, t_q = 0.0, 0
        for r in dados:
            tag = 'pendente' if "PENDENTE" in r[6] else ('saiu' if "SAIU" in r[6] else 'concluido')
            v_f = f"R$ {r[2]:.2f}".replace('.', ',')
            self.tree.insert("", "end", values=(r[0], r[1], v_f, r[3], r[4], r[5], r[6]), tags=(tag,))
            t_v += r[2]; t_q += 1
        
        # Armazena o valor real e atualiza a label respeitando a visibilidade
        self.valor_total_atual = t_v
        self.atualizar_label_total()
        
        self.lbl_qtd_entregas.configure(text=f"Entregas: {t_q}")

    def imprimir_comprovante(self, cliente, valor, pagamento, entregador, data):
        """Imprime o comprovante diretamente na impressora padrão do Windows com comando de corte"""
        try:
            # Conteúdo do texto
            texto = (f"========================================\n"
                     f"        COMPROVANTE DE ENTREGA\n"
                     f"========================================\n"
                     f"DATA/HORA: {data}\n"
                     f"----------------------------------------\n"
                     f"CLIENTE:    {cliente}\n"
                     f"VALOR:      R$ {valor:.2f}\n"
                     f"PAGAMENTO:  {pagamento}\n"
                     f"ENTREGADOR: {entregador}\n"
                     f"----------------------------------------\n"
                     f"       Obrigado pela preferência!\n"
                     f"========================================\n\n\n\n")
            
            # Comandos ESC/POS para Corte de Papel (Padrão para POS-80)
            # \x1d\x56\x00 é o comando universal para acionar a guilhotina
            comando_corte = "\x1d\x56\x00"
            
            printer_name = win32print.GetDefaultPrinter()
            hPrinter = win32print.OpenPrinter(printer_name)
            try:
                hJob = win32print.StartDocPrinter(hPrinter, 1, ("Comprovante", None, "RAW"))
                win32print.StartPagePrinter(hPrinter)
                
                # Imprime o texto
                win32print.WritePrinter(hPrinter, texto.encode('utf-8'))
                
                # Envia o sinal de corte
                win32print.WritePrinter(hPrinter, comando_corte.encode('ascii'))
                
                win32print.EndPagePrinter(hPrinter)
                win32print.EndDocPrinter(hPrinter)
            finally:
                win32print.ClosePrinter(hPrinter)
                
        except Exception as e:
            messagebox.showerror("Erro Impressão", f"Erro: {str(e)}")

    def salvar_entrega(self):
        try:
            cli, val_str = self.campos["ent_cliente"].get().upper(), self.campos["ent_valor"].get().replace(',', '.')
            if not val_str: return
            val, pag, ent = float(val_str), self.campos["ent_pagamento"].get().upper(), self.campos["ent_entregador"].get().upper()
            if not cli or not ent: messagebox.showwarning("Aviso", "Preencha cliente e entregador!"); return
            dt = datetime.now().strftime("%d/%m/%Y %H:%M")
            self.cursor.execute("INSERT INTO entregas (cliente, valor, pagamento, entregador, data, status) VALUES (?,?,?,?,?,?)", (cli, val, pag, ent, dt, "ENTREGA PENDENTE"))
            for t, n in [("cliente", cli), ("entregador", ent), ("pagamento", pag)]: self.cursor.execute("INSERT OR IGNORE INTO sugestoes VALUES (?,?)", (t, n))
            self.imprimir_comprovante(cli, val, pag, ent, dt); self.limpar_campos(); self.pesquisar()
        except ValueError: messagebox.showerror("Erro", "Valor numérico inválido!")

    def finalizar_dia(self):
        try: shutil.copy2('dados_supermercado.db', f'backup_{datetime.now().strftime("%Y%m%d_%H%M")}.db')
        except: pass
        self.destroy()

    def fechar_programa(self): self.destroy()
    def checar_bloqueio(self, event): (messagebox.showwarning("Atenção", "Inicie o dia!") if not self.dia_iniciado else None)

    def limpar_campos(self):
        for w in self.campos.values(): w.delete(0, tk.END)
        self.fechar_sugestoes(); self.campos["ent_cliente"].focus_set()

    def mudar_status_com_confirmacao(self, event):
        if not self.tree.selection(): return
        item = self.tree.selection()[0]; id_db, s_at = self.tree.item(item)['values'][0], self.tree.item(item)['values'][6]
        nv = "SAIU PARA A ENTREGA" if "PENDENTE" in s_at else ("ENTREGA CONCLUÍDA" if "SAIU" in s_at else "ENTREGA PENDENTE")
        if messagebox.askyesno("Confirmar", f"Mudar status para: {nv}?"):
            self.cursor.execute("UPDATE entregas SET status = ? WHERE id = ?", (nv, id_db)); self.pesquisar()

    def alternar_tema(self):
        if ctk.get_appearance_mode() == "Dark":
            ctk.set_appearance_mode("Light")
            self.btn_tema.configure(fg_color="#d1d1d1", text_color="black", hover_color="#bcbcbc")
        else:
            ctk.set_appearance_mode("Dark")
            self.btn_tema.configure(fg_color="#2b2b2b", text_color="white", hover_color="#404040")

if __name__ == "__main__":
    app = AppEntregas()
    app.mainloop()