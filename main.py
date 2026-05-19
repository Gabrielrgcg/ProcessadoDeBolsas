"""
Sistema de Processamento de Inscrições - Versão 4
Importa dados do Google Forms e gera planilhas por projeto
Com detecção de duplicidades e gestão de entrevistas
"""

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import os
import re
from datetime import datetime, date
from pathlib import Path

try:
    from tkcalendar import DateEntry
except ImportError:
    class DateEntry(ttk.Entry):
        """Fallback simples quando tkcalendar não está instalado."""

        def __init__(self, master=None, **kwargs):
            kwargs.pop("background", None)
            kwargs.pop("foreground", None)
            kwargs.pop("borderwidth", None)
            super().__init__(master, **kwargs)
            self.insert(0, date.today().strftime("%d/%m/%Y"))

        def get_date(self):
            valor = self.get().strip()
            for formato in ("%d/%m/%Y", "%Y-%m-%d"):
                try:
                    return datetime.strptime(valor, formato).date()
                except ValueError:
                    pass
            raise ValueError("Data inválida. Use dd/mm/aaaa.")

from bolsista_processing import (
    COL_CELULAR,
    COL_CLASSIFICACAO,
    COL_CPF,
    COL_EMAIL,
    COL_MATRICULA,
    COL_MOTIVO,
    COL_NOME,
    COL_PROJETO,
    COL_TIMESTAMP,
    COL_TIPO_BOLSA,
    SHEET_DISCENTE,
    SHEET_UNIVERSIDADE,
    carregar_planilha,
    criar_backup_e_copia,
    detectar_duplicidades,
    excluir_inscricao_por_indice,
    exportar_pre_classificacao,
    normalizar_colunas_importantes,
    processar_pos_classificacao,
)

class SistemaProcessamentoInscrições:
    def __init__(self, root):
        self.root = root
        self.root.title("Sistema de Processamento - Bolsas de Extensão UENF")
        self.root.geometry("1400x900")
        
        self.arquivo_atual = None
        self.arquivo_original = None
        self.arquivo_backup = None
        self.arquivo_pos_classificacao = None
        self.dados_atual = None
        self.dados_entrevistas = None
        self.usuario_atual = "admin"
        
        # Criar interface com abas
        self._criar_interface_principal()
    
    def limpar_nome_arquivo(self, nome):
        """Remove caracteres inválidos para nome de arquivo e limita tamanho"""
        # Remover TODOS os caracteres problemáticos
        nome_limpo = re.sub(r'[^a-zA-Z0-9áéíóúàâêôãõçÁÉÍÓÚÀÂÊÔÃÕÇ\s\-_]', '', str(nome))
        # Remover espaços múltiplos
        nome_limpo = re.sub(r'\s+', ' ', nome_limpo)
        # Limitar a 150 caracteres
        nome_limpo = nome_limpo[:150]
        # Remover espaços e hífens no final
        nome_limpo = nome_limpo.rstrip(' -_')
        # Garantir que não fica vazio
        if not nome_limpo or nome_limpo.strip() == '':
            nome_limpo = "Coordenador"
        return nome_limpo
    
    def limpar_nome_aba(self, nome):
        """Remove caracteres inválidos para nome de aba Excel e limita tamanho"""
        # Excel sheet names: não podem conter [ ] : " / \ ? * e máx 31 caracteres
        caracteres_invalidos = r'[\[\]:"\'/\\?*]'
        nome_limpo = re.sub(caracteres_invalidos, ' ', str(nome))
        # Remover espaços múltiplos
        nome_limpo = re.sub(r'\s+', ' ', nome_limpo)
        # Limitar a 31 caracteres (limite do Excel)
        nome_limpo = nome_limpo[:31]
        # Remover espaços no final
        nome_limpo = nome_limpo.rstrip()
        # Garantir que não fica vazio
        if not nome_limpo:
            nome_limpo = "Dados"
        return nome_limpo
    
    def _criar_interface_principal(self):
        """Cria interface com abas"""
        # Frame superior com informações gerais
        frame_info = ttk.LabelFrame(self.root, text="Informações Gerais", padding=10)
        frame_info.pack(fill=tk.X, padx=10, pady=5)
        
        ttk.Label(frame_info, text="Arquivo carregado:").pack(side=tk.LEFT, padx=5)
        self.label_arquivo = ttk.Label(frame_info, text="Nenhum arquivo", foreground="red", font=("Arial", 10, "bold"))
        self.label_arquivo.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(frame_info, text="│ Total de registros:").pack(side=tk.LEFT, padx=5)
        self.label_total = ttk.Label(frame_info, text="0", foreground="blue", font=("Arial", 10, "bold"))
        self.label_total.pack(side=tk.LEFT, padx=5)
        
        ttk.Label(frame_info, text="│ Projetos:").pack(side=tk.LEFT, padx=5)
        self.label_projetos = ttk.Label(frame_info, text="0", foreground="blue", font=("Arial", 10, "bold"))
        self.label_projetos.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(frame_info, text="📂 Abrir Planilha", command=self._abrir_arquivo).pack(side=tk.RIGHT, padx=5)
        
        # Notebook (Abas)
        style = ttk.Style()
        style.configure("TNotebook.Tab", font=("Arial", 14, "bold"), padding=(18, 8))
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        # Criar abas
        self._criar_aba_processamento()
        self._criar_aba_entrevistas()
        
        # Status bar
        self.status_var = tk.StringVar(value="Pronto")
        status_bar = ttk.Label(self.root, textvariable=self.status_var, relief=tk.SUNKEN)
        status_bar.pack(side=tk.BOTTOM, fill=tk.X)
    
    def _criar_aba_processamento(self):
        """Cria aba de processamento de inscrições"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="Pré classificação",underline=1)
        
        # Filtros
        frame_filtros = ttk.LabelFrame(frame, text="Filtros", padding=10)
        frame_filtros.pack(fill=tk.X, padx=10, pady=5)
        
        ttk.Label(frame_filtros, text="Projeto:").pack(side=tk.LEFT, padx=5)
        self.combo_projeto = ttk.Combobox(frame_filtros, state="readonly", width=50)
        self.combo_projeto.pack(side=tk.LEFT, padx=5)
        self.combo_projeto.bind("<<ComboboxSelected>>", lambda e: self._atualizar_tabela_processamento())
        
        ttk.Label(frame_filtros, text="Pesquisar (CPF/Email/Nome):").pack(side=tk.LEFT, padx=5)
        self.entry_pesquisa = ttk.Entry(frame_filtros, width=30)
        self.entry_pesquisa.pack(side=tk.LEFT, padx=5)
        self.entry_pesquisa.bind("<KeyRelease>", lambda e: self._atualizar_tabela_processamento())
        
        ttk.Button(frame_filtros, text="🔄 Atualizar", command=self._atualizar_tabela_processamento).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_filtros, text="🗑️ Excluir selecionada", command=self._excluir_inscricao_selecionada).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_filtros, text="🔍 Ver duplicidades", command=self._detectar_duplicidades).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_filtros, text="📤 Gerar planilhas dos professores", command=self._exportar_por_projeto).pack(side=tk.LEFT, padx=5)
        
        # Tabela
        frame_tabela = ttk.LabelFrame(frame, text="Dados Carregados", padding=5)
        frame_tabela.pack(fill=tk.X, expand=False, padx=10, pady=5)
        
        scrollbar_h = ttk.Scrollbar(frame_tabela, orient=tk.HORIZONTAL)
        scrollbar_v = ttk.Scrollbar(frame_tabela, orient=tk.VERTICAL)
        
        self.tree_processamento = ttk.Treeview(
            frame_tabela,
            columns=('timestamp', 'email', 'cpf', 'nome', 'celular', 'projeto', 'matricula'),
            height=10,
            xscrollcommand=scrollbar_h.set,
            yscrollcommand=scrollbar_v.set
        )
        
        scrollbar_h.config(command=self.tree_processamento.xview)
        scrollbar_v.config(command=self.tree_processamento.yview)
        
        self.tree_processamento.column("#0", width=0, stretch=tk.NO)
        self.tree_processamento.column("timestamp", anchor=tk.W, width=140)
        self.tree_processamento.column("email", anchor=tk.W, width=220)
        self.tree_processamento.column("cpf", anchor='center', width=130)
        self.tree_processamento.column("nome", anchor=tk.W, width=220)
        self.tree_processamento.column("celular", anchor=tk.W, width=110)
        self.tree_processamento.column("projeto", anchor=tk.W, width=220)
        self.tree_processamento.column("matricula", anchor=tk.W, width=100)
        
        self.tree_processamento.heading("#0", text="")
        self.tree_processamento.heading("timestamp", text="Data/Hora")
        self.tree_processamento.heading("email", text="E-mail")
        self.tree_processamento.heading("cpf", text="CPF")
        self.tree_processamento.heading("nome", text="Nome Completo")
        self.tree_processamento.heading("celular", text="Celular")
        self.tree_processamento.heading("projeto", text="Projeto")
        self.tree_processamento.heading("matricula", text="Matrícula")
        
        self.tree_processamento.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scrollbar_h.pack(side=tk.BOTTOM, fill=tk.X)
        scrollbar_v.pack(side=tk.RIGHT, fill=tk.Y)

        frame_dup = ttk.LabelFrame(frame, text="Duplicidades", padding=5)
        frame_dup.pack(fill=tk.X, padx=10, pady=5)

        ttk.Label(frame_dup, text="Critério:").pack(side=tk.LEFT, padx=5)
        self.criterio_dup = ttk.Combobox(
            frame_dup,
            values=["CPF", "Email", "CPF e Email", "Nome + CPF", "Todas as combinações"],
            state="readonly",
            width=22,
        )
        self.criterio_dup.set("CPF")
        self.criterio_dup.pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_dup, text="Detectar", command=self._detectar_duplicidades).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_dup, text="Exportar relatório", command=self._exportar_duplicidades).pack(side=tk.LEFT, padx=5)

        self.tree_duplicidades = ttk.Treeview(
            frame_dup,
            columns=('cpf', 'email', 'nome', 'ocorrencias', 'datas'),
            height=4,
        )
        self.tree_duplicidades.column("#0", width=0, stretch=tk.NO)
        self.tree_duplicidades.column("cpf", anchor='w', width=110)
        self.tree_duplicidades.column("email", anchor='w', width=190)
        self.tree_duplicidades.column("nome", anchor='w', width=220)
        self.tree_duplicidades.column("ocorrencias", anchor='center', width=90)
        self.tree_duplicidades.column("datas", anchor='w', width=260)
        self.tree_duplicidades.heading("#0", text="")
        self.tree_duplicidades.heading("cpf", text="CPF")
        self.tree_duplicidades.heading("email", text="E-mail")
        self.tree_duplicidades.heading("nome", text="Nome")
        self.tree_duplicidades.heading("ocorrencias", text="Ocorrências")
        self.tree_duplicidades.heading("datas", text="Datas")
        self.tree_duplicidades.pack(fill=tk.X, expand=True, padx=5)
    
    def _criar_aba_duplicidades(self):
        """Cria aba para detecção de duplicidades"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="🔍 Duplicidades")
        
        # Frame de opções
        frame_opcoes = ttk.LabelFrame(frame, text="Opções de Detecção", padding=10)
        frame_opcoes.pack(fill=tk.X, padx=10, pady=5)
        
        ttk.Label(frame_opcoes, text="Critério de Detecção:").pack(side=tk.LEFT, padx=5)
        
        self.criterio_dup = ttk.Combobox(
            frame_opcoes,
            values=["CPF", "Email", "CPF e Email", "Nome + CPF", "Todas as combinações"],
            state="readonly",
            width=25
        )
        self.criterio_dup.set("CPF")
        self.criterio_dup.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(frame_opcoes, text="🔍 Detectar Duplicidades", command=self._detectar_duplicidades).pack(side=tk.LEFT, padx=5)
        ttk.Button(frame_opcoes, text="📤 Exportar Relatório", command=self._exportar_duplicidades).pack(side=tk.LEFT, padx=5)
        
        # Tabela de duplicidades
        frame_tabela = ttk.LabelFrame(frame, text="Duplicidades Encontradas", padding=5)
        frame_tabela.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        scrollbar_v = ttk.Scrollbar(frame_tabela, orient=tk.VERTICAL)
        
        self.tree_duplicidades = ttk.Treeview(
            frame_tabela,
            columns=('cpf', 'email', 'nome', 'ocorrencias', 'datas'),
            height=20,
            yscrollcommand=scrollbar_v.set
        )
        
        scrollbar_v.config(command=self.tree_duplicidades.yview)
        
        self.tree_duplicidades.column("#0", width=0, stretch=tk.NO)
        self.tree_duplicidades.column("cpf", anchor='w', width=120)
        self.tree_duplicidades.column("email", anchor='w', width=220)
        self.tree_duplicidades.column("nome", anchor='w', width=250)
        self.tree_duplicidades.column("ocorrencias", anchor='center', width=100)
        self.tree_duplicidades.column("datas", anchor='w', width=300)
        
        self.tree_duplicidades.heading("#0", text="")
        self.tree_duplicidades.heading("cpf", text="CPF")
        self.tree_duplicidades.heading("email", text="E-mail")
        self.tree_duplicidades.heading("nome", text="Nome")
        self.tree_duplicidades.heading("ocorrencias", text="Ocorrências")
        self.tree_duplicidades.heading("datas", text="Datas de Inscrição")
        
        self.tree_duplicidades.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scrollbar_v.pack(side=tk.RIGHT, fill=tk.Y)
    
    def _criar_aba_entrevistas(self):
        """Cria aba para gestão de entrevistas"""
        frame = ttk.Frame(self.notebook)
        self.notebook.add(frame, text="Pós classificação")
        
        # Frame de carregamento
        frame_carregamento = ttk.LabelFrame(frame, text="Carregar resposta do professor", padding=10)
        frame_carregamento.pack(fill=tk.X, padx=10, pady=5)
        
        ttk.Label(frame_carregamento, text="Arquivo:").pack(side=tk.LEFT, padx=5)
        self.label_ent_arquivo = ttk.Label(frame_carregamento, text="Nenhum arquivo", foreground="red")
        self.label_ent_arquivo.pack(side=tk.LEFT, padx=5)
        
        ttk.Button(frame_carregamento, text="📂 Abrir resposta do professor", command=self._abrir_aprovados).pack(side=tk.LEFT, padx=5)
        
        # Frame de agendamento
        frame_agendamento = ttk.LabelFrame(frame, text="Configurar Período e Horários", padding=10)
        frame_agendamento.pack(fill=tk.X, padx=10, pady=5)
        
        # Data inicial
        ttk.Label(frame_agendamento, text="Data Inicial:").grid(row=0, column=0, padx=5, pady=5, sticky=tk.W)
        self.data_inicial_ent = DateEntry(frame_agendamento, width=12, background='darkblue', foreground='white', borderwidth=2)
        self.data_inicial_ent.grid(row=0, column=1, padx=5, pady=5)
        
        # Data final
        ttk.Label(frame_agendamento, text="Data Final:").grid(row=0, column=2, padx=5, pady=5, sticky=tk.W)
        self.data_final_ent = DateEntry(frame_agendamento, width=12, background='darkblue', foreground='white', borderwidth=2)
        self.data_final_ent.grid(row=0, column=3, padx=5, pady=5)
        
        # Hora inicial
        ttk.Label(frame_agendamento, text="Hora Inicial:").grid(row=1, column=0, padx=5, pady=5, sticky=tk.W)
        self.hora_inicial_ent = ttk.Combobox(frame_agendamento, values=[f"{h:02d}:{m:02d}" for h in range(24) for m in range(0, 60, 30)], width=10, state="readonly")
        self.hora_inicial_ent.set("09:00")
        self.hora_inicial_ent.grid(row=1, column=1, padx=5, pady=5)
        
        # Hora final
        ttk.Label(frame_agendamento, text="Hora Final:").grid(row=1, column=2, padx=5, pady=5, sticky=tk.W)
        self.hora_final_ent = ttk.Combobox(frame_agendamento, values=[f"{h:02d}:{m:02d}" for h in range(24) for m in range(0, 60, 30)], width=10, state="readonly")
        self.hora_final_ent.set("17:00")
        self.hora_final_ent.grid(row=1, column=3, padx=5, pady=5)
        
        # Duração da entrevista
        ttk.Label(frame_agendamento, text="Duração (minutos):").grid(row=2, column=0, padx=5, pady=5, sticky=tk.W)
        self.duracao_ent = ttk.Combobox(frame_agendamento, values=["15", "20", "25", "30", "45", "60"], width=10, state="readonly")
        self.duracao_ent.set("30")
        self.duracao_ent.grid(row=2, column=1, padx=5, pady=5)
        
        # Fim de semana
        ttk.Label(frame_agendamento, text="Incluir Fim de Semana:").grid(row=2, column=2, padx=5, pady=5, sticky=tk.W)
        self.incluir_fds = ttk.Checkbutton(frame_agendamento, text="Sim")
        self.incluir_fds.grid(row=2, column=3, padx=5, pady=5, sticky=tk.W)
        
        # Botão gerar
        ttk.Button(frame_agendamento, text="✨ Processar pós classificação", command=self._gerar_planilha_entrevistas).grid(row=3, column=0, columnspan=4, padx=5, pady=10)
        
        # Tabela de preview
        frame_preview = ttk.LabelFrame(frame, text="Preview das Entrevistas Agendadas", padding=5)
        frame_preview.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        scrollbar_h = ttk.Scrollbar(frame_preview, orient=tk.HORIZONTAL)
        scrollbar_v = ttk.Scrollbar(frame_preview, orient=tk.VERTICAL)
        
        self.tree_entrevistas = ttk.Treeview(
            frame_preview,
            columns=('nome', 'email', 'cpf', 'data', 'hora'),
            height=20,
            xscrollcommand=scrollbar_h.set,
            yscrollcommand=scrollbar_v.set
        )
         
        scrollbar_h.config(command=self.tree_entrevistas.xview)
        scrollbar_v.config(command=self.tree_entrevistas.yview)
        
        self.tree_entrevistas.column("#0", width=0, stretch=tk.NO)
        self.tree_entrevistas.column("nome", anchor=tk.W, width=250)
        self.tree_entrevistas.column("email", anchor=tk.W, width=250)
        self.tree_entrevistas.column("cpf", anchor='center', width=130)
        self.tree_entrevistas.column("data", anchor='center', width=120)
        self.tree_entrevistas.column("hora", anchor='center', width=100)
        
        self.tree_entrevistas.heading("#0", text="")
        self.tree_entrevistas.heading("nome", text="Nome")
        self.tree_entrevistas.heading("email", text="E-mail")
        self.tree_entrevistas.heading("cpf", text="CPF")
        self.tree_entrevistas.heading("data", text="Data")
        self.tree_entrevistas.heading("hora", text="Hora")
        
        self.tree_entrevistas.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scrollbar_h.pack(side=tk.BOTTOM, fill=tk.X)
        scrollbar_v.pack(side=tk.RIGHT, fill=tk.Y)
    
    def _abrir_arquivo(self):
        """Abre e carrega planilha Excel ou CSV"""
        try:
            arquivo = filedialog.askopenfilename(
                filetypes=[
                    ("Excel", "*.xlsx"),
                    ("CSV", "*.csv"),
                    ("Todos", "*.*")
                ]
            )
            
            if not arquivo:
                return
            
            self.status_var.set("Carregando arquivo...")
            self.root.update()
            
            # Preservar o arquivo original e trabalhar apenas em uma cópia.
            self.arquivo_original = arquivo
            pasta_backup_app = Path(__file__).resolve().parent / "backups"
            self.arquivo_backup, copia_trabalho = criar_backup_e_copia(arquivo, pasta_backup_app)
            self.arquivo_atual = str(copia_trabalho)
            self.dados_atual = carregar_planilha(copia_trabalho)
            
            # Atualizar combobox de projetos
            if COL_PROJETO in self.dados_atual.columns:
                projetos = sorted(self.dados_atual[COL_PROJETO].dropna().unique().tolist())
            else:
                projetos = []
            
            self.combo_projeto['values'] = ["Todos"] + projetos
            self.combo_projeto.set("Todos")
            
            # Atualizar interface
            self.label_arquivo.config(text=f"{os.path.basename(arquivo)} (cópia de trabalho)", foreground="green")
            self.label_total.config(text=str(len(self.dados_atual)))
            self.label_projetos.config(text=str(len(projetos)))
            
            self._atualizar_tabela_processamento()
            
            messagebox.showinfo(
                "Sucesso",
                "Arquivo carregado com sucesso!\n"
                f"{len(self.dados_atual)} registros\n\n"
                f"Backup preservado em:\n{self.arquivo_backup}\n\n"
                f"Cópia de trabalho:\n{self.arquivo_atual}",
            )
            self.status_var.set(f"Arquivo carregado: {os.path.basename(arquivo)}")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao carregar arquivo: {str(e)}")
            self.status_var.set("Erro ao carregar arquivo")
    
    def _atualizar_tabela_processamento(self):
        """Atualiza tabela de processamento com dados filtrados"""
        if self.dados_atual is None:
            return
        
        # Limpar tabela
        for item in self.tree_processamento.get_children():
            self.tree_processamento.delete(item)
        
        # Aplicar filtros
        dados = self.dados_atual.copy()
        
        # Filtro de projeto
        if COL_PROJETO in self.dados_atual.columns:
            projeto_selecionado = self.combo_projeto.get()
            if projeto_selecionado and projeto_selecionado != "Todos":
                dados = dados[dados[COL_PROJETO] == projeto_selecionado]
        
        # Filtro de pesquisa
        pesquisa = self.entry_pesquisa.get().strip().lower()
        if pesquisa:
            dados = dados[
                dados.astype(str).apply(lambda x: x.str.contains(pesquisa, case=False)).any(axis=1)
            ]
        
        # Preencher tabela
        for idx, row in dados.iterrows():
            item_id = self.tree_processamento.insert('', tk.END, values=(
                str(row.get(COL_TIMESTAMP, ''))[:16],
                row.get(COL_EMAIL, ''),
                row.get(COL_CPF, ''),
                str(row.get(COL_NOME, ''))[:40],
                row.get(COL_CELULAR, ''),
                str(row.get(COL_PROJETO, ''))[:40],
                row.get(COL_MATRICULA, ''),
            ))
            self.tree_processamento.item(item_id, tags=(str(idx),))
        
        self.status_var.set(f"Mostrando {len(dados)} de {len(self.dados_atual)} registros")

    def _excluir_inscricao_selecionada(self):
        """Remove da cópia de trabalho a inscrição selecionada na tabela."""
        if self.dados_atual is None or len(self.dados_atual) == 0:
            messagebox.showwarning("Aviso", "Nenhum dado carregado")
            return

        selecao = self.tree_processamento.selection()
        if not selecao:
            messagebox.showwarning("Aviso", "Selecione uma inscrição na tabela")
            return

        tags = self.tree_processamento.item(selecao[0]).get("tags", [])
        if not tags:
            messagebox.showerror("Erro", "Não foi possível identificar a inscrição selecionada")
            return

        indice = int(tags[0])
        nome = self.dados_atual.loc[indice, COL_NOME] if COL_NOME in self.dados_atual.columns else "inscrição selecionada"
        if not messagebox.askyesno("Confirmar exclusão", f"Remover da cópia de trabalho?\n\n{nome}"):
            return

        self.dados_atual = excluir_inscricao_por_indice(self.dados_atual, indice)
        self._salvar_copia_trabalho()
        self.label_total.config(text=str(len(self.dados_atual)))
        self._atualizar_tabela_processamento()
        self.status_var.set("Inscrição removida da cópia de trabalho")

    def _salvar_copia_trabalho(self):
        """Persiste a cópia de trabalho sem alterar o arquivo original."""
        if self.dados_atual is None or not self.arquivo_atual:
            return
        if str(self.arquivo_atual).lower().endswith(".csv"):
            self.dados_atual.to_csv(self.arquivo_atual, index=False, encoding="utf-8-sig")
        else:
            self.dados_atual.to_excel(self.arquivo_atual, index=False)
    
    def _detectar_duplicidades(self):
        """Detecta duplicidades no cadastro"""
        if self.dados_atual is None or len(self.dados_atual) == 0:
            messagebox.showwarning("Aviso", "Nenhum dado carregado")
            return
        
        # Limpar tabela
        for item in self.tree_duplicidades.get_children():
            self.tree_duplicidades.delete(item)
        
        try:
            duplicatas = detectar_duplicidades(self.dados_atual, self.criterio_dup.get())
            total_duplicatas = 0
            for _, row in duplicatas.iterrows():
                ocorrencias = int(row.get("Ocorrências", 0))
                self.tree_duplicidades.insert('', tk.END, values=(
                    str(row.get("CPF", ""))[:20],
                    str(row.get("Email", ""))[:50],
                    str(row.get("Nome", ""))[:40],
                    ocorrencias,
                    str(row.get("Datas", "")),
                ))
                total_duplicatas += max(0, ocorrencias - 1)
            
            messagebox.showinfo("Detecção Concluída", f"Duplicidades encontradas: {total_duplicatas}")
            self.status_var.set(f"Duplicidades encontradas: {total_duplicatas}")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao detectar duplicidades: {str(e)}")
    
    def _exportar_duplicidades(self):
        """Exporta relatório de duplicidades"""
        if len(self.tree_duplicidades.get_children()) == 0:
            messagebox.showwarning("Aviso", "Nenhuma duplicidade para exportar")
            return
        
        try:
            pasta_saida = filedialog.askdirectory(title="Selecione pasta para exportar")
            if not pasta_saida:
                return
            
            # Criar DataFrame com dados da tabela
            dados_dup = []
            for item in self.tree_duplicidades.get_children():
                valores = self.tree_duplicidades.item(item)['values']
                dados_dup.append({
                    'CPF': valores[0],
                    'Email': valores[1],
                    'Nome': valores[2],
                    'Ocorrências': valores[3],
                    'Datas': valores[4]
                })
            
            df_dup = pd.DataFrame(dados_dup)
            
            arquivo_saida = os.path.join(pasta_saida, f"Duplicidades_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
            df_dup.to_excel(arquivo_saida, index=False)
            
            messagebox.showinfo("Sucesso", f"Relatório exportado:\n{arquivo_saida}")
            self.status_var.set("Relatório de duplicidades exportado")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar: {str(e)}")
    
    def _exportar_por_projeto(self):
        """Exporta dados em planilhas separadas por projeto com abas por tipo de bolsa"""
        if self.dados_atual is None or len(self.dados_atual) == 0:
            messagebox.showwarning("Aviso", "Carregue um arquivo primeiro!")
            return
        
        try:
            self._salvar_copia_trabalho()
            pasta_saida = os.path.join(os.path.dirname(self.arquivo_atual), "Processadas")
            self.status_var.set("Exportando arquivos...")
            self.root.update()
            arquivos = exportar_pre_classificacao(self.dados_atual, pasta_saida)
            self.status_var.set(f"Status: {len(arquivos)} arquivos criados em {pasta_saida}")
            mensagem = (
                "Etapa 1 concluída!\n"
                f"{len(arquivos)} arquivo(s) criado(s) para envio aos professores na pasta:\n{pasta_saida}\n\n"
                f"Original preservado no backup:\n{self.arquivo_backup}"
            )
            
            messagebox.showinfo("Sucesso", mensagem)
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar: {str(e)}")
    
    def _abrir_aprovados(self):
        """Abre arquivo de aprovados para as entrevistas"""
        try:
            arquivo = filedialog.askopenfilename(
                filetypes=[
                    ("Excel", "*.xlsx"),
                    ("CSV", "*.csv"),
                    ("Todos", "*.*")
                ],
                title="Selecione arquivo de aprovados"
            )
            
            if not arquivo:
                return
            
            self.arquivo_pos_classificacao = arquivo
            abas = carregar_planilha(arquivo) if arquivo.lower().endswith(".csv") else pd.read_excel(arquivo, sheet_name=None)
            if not isinstance(abas, dict):
                abas = {SHEET_UNIVERSIDADE: abas}
            else:
                abas = {nome: normalizar_colunas_importantes(df) for nome, df in abas.items()}
            self.dados_entrevistas = abas.get(SHEET_UNIVERSIDADE, pd.DataFrame())
            habilitados = self.dados_entrevistas
            if COL_MOTIVO in habilitados.columns:
                habilitados = habilitados[habilitados[COL_MOTIVO].fillna("").astype(str).str.strip() == ""]

            self.label_ent_arquivo.config(text=os.path.basename(arquivo), foreground="green")
            messagebox.showinfo(
                "Sucesso",
                f"Resposta do professor carregada!\n"
                f"{len(self.dados_entrevistas)} inscrição(ões) em Universidade Aberta\n"
                f"{len(habilitados)} não desclassificada(s) para entrevista",
            )
            self.status_var.set(f"Resposta carregada: {os.path.basename(arquivo)}")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao carregar arquivo: {str(e)}")
    
    def _gerar_planilha_entrevistas(self):
        """Processa resposta do professor e gera planilha final de pós-classificação."""
        if not self.arquivo_pos_classificacao:
            messagebox.showwarning("Aviso", "Carregue a resposta do professor primeiro")
            return
        
        try:
            data_ini = self.data_inicial_ent.get_date()
            data_fim = self.data_final_ent.get_date()
            hora_ini_str = self.hora_inicial_ent.get()
            hora_fim_str = self.hora_final_ent.get()
            duracao = int(self.duracao_ent.get())
            incluir_fds = self.incluir_fds.instate(['selected'])
            
            hora_ini = datetime.strptime(hora_ini_str, "%H:%M").time()
            hora_fim = datetime.strptime(hora_fim_str, "%H:%M").time()

            pasta_saida = filedialog.askdirectory(title="Selecione pasta para salvar a planilha")
            if pasta_saida:
                arquivo_saida, total_habilitados, total_entrevistas = processar_pos_classificacao(
                    self.arquivo_pos_classificacao,
                    pasta_saida,
                    data_ini,
                    data_fim,
                    hora_ini,
                    hora_fim,
                    duracao,
                    incluir_fds,
                )

                entrevistas = pd.read_excel(arquivo_saida, sheet_name="Entrevistas")
                for item in self.tree_entrevistas.get_children():
                    self.tree_entrevistas.delete(item)

                for _, ent in entrevistas.iterrows():
                    self.tree_entrevistas.insert('', tk.END, values=(
                        str(ent.get('Nome', ''))[:50],
                        str(ent.get('Email', ''))[:50],
                        ent.get('CPF', ''),
                        ent.get('Data', ''),
                        ent.get('Hora', ''),
                    ))
                
                messagebox.showinfo(
                    "Sucesso",
                    "Pós classificação concluída!\n\n"
                    f"{total_habilitados} inscrição(ões) não desclassificada(s)\n"
                    f"{total_entrevistas} entrevista(s) agendada(s)\n\n"
                    f"{arquivo_saida}",
                )
                self.status_var.set(f"Pós classificação concluída: {total_entrevistas} entrevistas agendadas")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar planilha: {str(e)}")


def main():
    root = tk.Tk()
    app = SistemaProcessamentoInscrições(root)
    root.mainloop()


if __name__ == "__main__":
    main()
