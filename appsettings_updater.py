import json
import os
import re
import subprocess
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


def obter_caminho_base():
  """Garante que os JSONs sejam salvos na pasta do .exe (PyInstaller) ou do .py."""
  if getattr(sys, "frozen", False):
    return os.path.dirname(sys.executable)
  return os.path.dirname(os.path.abspath(__file__))


BASE_DIR = obter_caminho_base()
HISTORICO_FILE = os.path.join(BASE_DIR, "historico_udls.json")
SERVICOS_FILE = os.path.join(BASE_DIR, "servicos_salvos.json")

# ==============================================================================
# MAPEAMENTOS POR APLICAÇÃO
# ==============================================================================
CHAVES_WEB_EMPREGADOR = [
    ("URLSIC", "URLSIC"),
    ("WSDownloadGED", "WsDownload.WSDownloadGED"),
    ("WsSIC", "WsSIC.WsSIC"),
    ("WSUploadGED", "WSUPLOAD.WSUploadGED"),
    ("WSGED", "WsGed.WSGED"),
]

CHAVES_WEB_GEDOC = [
    ("WSGED", "WsGed.WSGED"),
]

# Mapeamento do Chassi: ("Label na tela", "name no XML", "tipoProduto padrão")
SUBSITES_CHASSI = [
    ("subsite_cp", "subsite_cp", "subsiteCP"),
    ("subsite_consignado", "subsite_consignado", "subsiteConsignado"),
    ("subsite_veiculo", "subsite_veiculo", "subsiteVeiculo"),
    ("subsite_cartao", "subsite_cartao", "subsiteCartao"),
    ("subsite_fgts", "subsite_fgts", "SubsiteFGTS"),
]

# Nomes de arquivo aceitos na varredura do Chassi (sempre em minúsculo)
NOMES_ARQUIVO_CHASSI = (
    "chassi",
    "chassi.config",
    "chassi.settings",
    "chassi.settings.config",
    "chassisettings",
    "chassisettings.config",
)


class AjustarXMLApp:

  def __init__(self, root):
    self.root = root
    self.root.title("Ajustador de XML / AppSettings & Chassi")
    self.root.geometry("780x690")
    self.root.resizable(False, False)

    style = ttk.Style()
    style.theme_use("clam")
    self.configurar_tema_claro(style)

    # Dicionário em memória: {"Apelido": "http://url..."}
    self.servicos = self.carregar_servicos()
    self.combos_empregador = {}  # {xml_key: ttk.Combobox}
    self.combos_gedoc = {}  # {xml_key: ttk.Combobox}
    self.combos_chassi = {}  # {subsite_name: ttk.Combobox}

    # Variável da checkbox para iniciar o FI.SqlResUtil.exe na rotina Geral
    self.var_executar_fiasql = tk.BooleanVar(value=False)

    main_frame = ttk.Frame(root, padding="15")
    main_frame.pack(fill=tk.BOTH, expand=True)

    # ==========================================================================
    # TOPO FIXO: Pasta da Aplicação (compartilhada entre todas as abas)
    # ==========================================================================
    top_frame = ttk.Frame(main_frame)
    top_frame.pack(fill=tk.X, pady=(0, 10))

    ttk.Label(
        top_frame,
        text="Pasta da aplicação baixada (Alvo):",
        font=("Segoe UI", 10, "bold"),
    ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 4))

    self.entry_pasta = ttk.Entry(top_frame, width=82)
    caminho_padrao = os.path.join(
        os.path.expanduser("~"), "Documents", "clientes"
    )
    self.entry_pasta.insert(0, caminho_padrao)
    self.entry_pasta.grid(row=1, column=0, padx=(0, 8))

    btn_procurar_pasta = ttk.Button(
        top_frame, text="Procurar...", command=self.selecionar_pasta
    )
    btn_procurar_pasta.grid(row=1, column=1)

    # ==========================================================================
    # MIOLO: Abas (Notebook)
    # ==========================================================================
    self.notebook = ttk.Notebook(main_frame)
    self.notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

    self.aba_geral = ttk.Frame(self.notebook, padding="12")
    self.aba_empregador = ttk.Frame(self.notebook, padding="12")
    self.aba_gedoc = ttk.Frame(self.notebook, padding="12")
    self.aba_chassi = ttk.Frame(self.notebook, padding="12")
    self.aba_servicos = ttk.Frame(self.notebook, padding="12")

    self.notebook.add(self.aba_geral, text="  1. Geral (UDL)  ")
    self.notebook.add(self.aba_empregador, text="  2. Web Empregador  ")
    self.notebook.add(self.aba_gedoc, text="  3. WebGEDoc  ")
    self.notebook.add(self.aba_chassi, text="  4. Chassi  ")
    self.notebook.add(self.aba_servicos, text="  5. Catálogo de Serviços  ")

    self.montar_aba_geral()
    self.montar_aba_aplicacao(
        aba=self.aba_empregador,
        mapeamento=[(lbl, key) for lbl, key in CHAVES_WEB_EMPREGADOR],
        dicionario_combos=self.combos_empregador,
        titulo="Selecione os serviços cadastrados para o Web Empregador:",
        texto_botao="Aplicar URLs no Web Empregador",
        comando_botao=self.processar_web_empregador,
    )
    self.montar_aba_aplicacao(
        aba=self.aba_gedoc,
        mapeamento=[(lbl, key) for lbl, key in CHAVES_WEB_GEDOC],
        dicionario_combos=self.combos_gedoc,
        titulo="Selecione os serviços cadastrados para o WebGEDoc:",
        texto_botao="Aplicar URLs no WebGEDoc",
        comando_botao=self.processar_web_gedoc,
    )
    self.montar_aba_aplicacao(
        aba=self.aba_chassi,
        mapeamento=[(lbl, name) for lbl, name, _ in SUBSITES_CHASSI],
        dicionario_combos=self.combos_chassi,
        titulo="Selecione os subsites do Chassi (os selecionados serão descomentados):",
        texto_botao="Aplicar e Descomentar no Chassi",
        comando_botao=self.processar_chassi,
    )
    self.montar_aba_servicos()

    self.notebook.bind("<<NotebookTabChanged>>", self.ao_trocar_aba)

    # ==========================================================================
    # RODAPÉ FIXO: Log de Resultados
    # ==========================================================================
    ttk.Label(
        main_frame, text="Log de Atualização:", font=("Segoe UI", 9, "bold")
    ).pack(anchor=tk.W, pady=(0, 2))
    self.txt_log = tk.Text(
        main_frame,
        height=9,
        width=92,
        state=tk.DISABLED,
        font=("Consolas", 8),
        background="#FFFFFF",
        foreground="#000000",
        insertbackground="#000000",
        selectbackground="#BAB5AB",
        selectforeground="#000000",
        highlightbackground="#9E9A91",
        highlightcolor="#9E9A91",
        highlightthickness=1,
        relief=tk.FLAT,
        padx=10,
        pady=8,
    )
    self.txt_log.pack(fill=tk.X)

  def configurar_tema_claro(self, style):
    """Aplica uma paleta simples em branco e bege aos widgets."""
    fundo = "#DCDAD5"
    bege = "#BAB5AB"
    campo = "#FFFFFF"
    hover = "#EEEBE7"
    selecao = "#BAB5AB"
    foco = "#9E9A91"
    texto = "#000000"
    texto_secundario = "#000000"
    borda = "#9E9A91"

    self.root.configure(bg=fundo)

    style.configure(".",
        background=fundo,
        foreground=texto,
        fieldbackground=campo,
        bordercolor=borda,
        lightcolor=hover,
        darkcolor=bege,
        troughcolor=bege,
        selectbackground=selecao,
        selectforeground=texto,
        insertcolor=texto,
        font=("Segoe UI", 9),
    )
    style.configure("TFrame", background=fundo)
    style.configure("TLabel", background=fundo, foreground=texto)
    style.configure("TEntry",
        fieldbackground=campo,
        foreground=texto,
        bordercolor=borda,
        padding=6,
    )
    style.map("TEntry",
        fieldbackground=[("active", hover), ("disabled", bege)],
        bordercolor=[("focus", foco)],
    )
    style.configure("TCombobox",
        fieldbackground=campo,
        background=bege,
        foreground=texto,
        arrowcolor=texto_secundario,
        bordercolor=borda,
        padding=6,
    )
    style.map("TCombobox",
        fieldbackground=[("readonly", campo), ("active", hover)],
        bordercolor=[("focus", foco)],
    )
    style.configure("TButton",
        background=fundo,
        foreground=texto,
        bordercolor=borda,
        focusthickness=1,
        focuscolor=foco,
        padding=(10, 6),
        relief="raised",
    )
    style.map("TButton",
        background=[
            ("pressed", bege),
            ("active", hover),
            ("disabled", bege),
        ],
        foreground=[("disabled", texto_secundario)],
    )
    style.configure("TCheckbutton",
        background=fundo,
        foreground=texto,
    )
    style.map("TCheckbutton",
        background=[("active", hover)],
        foreground=[("disabled", texto_secundario)],
    )
    style.configure("TNotebook",
        background=fundo,
        bordercolor=borda,
    )
    style.configure("TNotebook.Tab",
        background=bege,
        foreground=texto_secundario,
        padding=(12, 7),
        bordercolor=borda,
    )
    style.map("TNotebook.Tab",
        background=[
            ("selected", fundo),
            ("active", hover),
        ],
        foreground=[
            ("selected", texto),
            ("active", texto),
        ],
    )
    style.configure("Treeview",
        background=campo,
        foreground=texto,
        fieldbackground=campo,
        bordercolor=borda,
        rowheight=27,
    )
    style.map("Treeview",
        background=[("selected", selecao)],
        foreground=[("selected", texto)],
    )
    style.configure("Treeview.Heading",
        background=bege,
        foreground=texto,
        bordercolor=borda,
        padding=6,
    )
    style.map("Treeview.Heading",
        background=[("active", hover)],
        foreground=[("active", texto)],
    )

  # --------------------------------------------------------------------------
  # ABA 1: GERAL (UDL / CODAMBIENTE + CHECKBOX FI.SqlResUtil.exe)
  # --------------------------------------------------------------------------
  def montar_aba_geral(self):
    ttk.Label(
        self.aba_geral,
        text="DiretorioUdls (Selecione a PASTA onde a UDL está):",
        font=("Segoe UI", 9, "bold"),
    ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 4))

    self.combo_udl = ttk.Combobox(self.aba_geral, width=74)
    self.combo_udl.grid(row=1, column=0, padx=(0, 8), pady=(0, 12))

    btn_procurar_udl = ttk.Button(
        self.aba_geral,
        text="Procurar Pasta UDL...",
        command=self.selecionar_pasta_udl,
    )
    btn_procurar_udl.grid(row=1, column=1, pady=(0, 12))

    ttk.Label(
        self.aba_geral, text="CODAMBIENTE:", font=("Segoe UI", 9, "bold")
    ).grid(row=2, column=0, sticky=tk.W, pady=(0, 4))

    self.entry_cod_ambiente = ttk.Entry(self.aba_geral, width=20)
    self.entry_cod_ambiente.insert(0, "1")
    self.entry_cod_ambiente.grid(row=3, column=0, sticky=tk.W, pady=(0, 12))

    # Checkbox exclusiva da rotina Geral
    self.chk_fiasql = ttk.Checkbutton(
        self.aba_geral,
        text="Iniciar FI.SqlResUtil.exe após alterar XML",
        variable=self.var_executar_fiasql,
    )
    self.chk_fiasql.grid(
        row=4, column=0, columnspan=2, sticky=tk.W, pady=(0, 16)
    )

    self.carregar_historico_udls()

    btn_executar = ttk.Button(
        self.aba_geral,
        text="Aplicar Configuração Geral (UDL / Ambiente)",
        command=self.processar_geral,
    )
    btn_executar.grid(row=5, column=0, columnspan=2, ipady=4)

  # --------------------------------------------------------------------------
  # MONTADOR GENÉRICO DE ABAS DE APLICAÇÕES ESPECÍFICAS
  # --------------------------------------------------------------------------
  def montar_aba_aplicacao(
      self,
      aba,
      mapeamento,
      dicionario_combos,
      titulo,
      texto_botao,
      comando_botao,
  ):
    ttk.Label(
        aba,
        text=titulo,
        font=("Segoe UI", 9, "bold"),
    ).grid(row=0, column=0, columnspan=2, sticky=tk.W, pady=(0, 10))

    for idx, (label_amigavel, identificador) in enumerate(mapeamento, start=1):
      ttk.Label(
          aba,
          text=f"{label_amigavel}:",
          font=("Segoe UI", 9, "bold"),
      ).grid(row=idx, column=0, sticky=tk.W, pady=4, padx=(0, 12))

      combo = ttk.Combobox(aba, state="readonly", width=70)
      combo.grid(row=idx, column=1, sticky=tk.W, pady=4)
      dicionario_combos[identificador] = combo

    self.atualizar_todos_combos()

    btn_aplicar = ttk.Button(
        aba,
        text=texto_botao,
        command=comando_botao,
    )
    btn_aplicar.grid(
        row=len(mapeamento) + 1,
        column=0,
        columnspan=2,
        pady=(16, 0),
        ipady=4,
    )

  # --------------------------------------------------------------------------
  # ABA 5: CATÁLOGO DE SERVIÇOS (CRUD + JSON)
  # --------------------------------------------------------------------------
  def montar_aba_servicos(self):
    form_frame = ttk.Frame(self.aba_servicos)
    form_frame.pack(fill=tk.X, pady=(0, 8))

    ttk.Label(form_frame, text="Apelido (ex: Subsite CP Local):").grid(
        row=0, column=0, sticky=tk.W
    )
    self.entry_srv_nome = ttk.Entry(form_frame, width=28)
    self.entry_srv_nome.grid(row=1, column=0, padx=(0, 8))

    ttk.Label(form_frame, text="URL (Endpoint funcional):").grid(
        row=0, column=1, sticky=tk.W
    )
    self.entry_srv_url = ttk.Entry(form_frame, width=54)
    self.entry_srv_url.grid(row=1, column=1, padx=(0, 8))

    ttk.Button(
        form_frame, text="Salvar / Atualizar", command=self.salvar_servico_ui
    ).grid(row=1, column=2)

    colunas = ("nome", "url")
    self.tree_servicos = ttk.Treeview(
        self.aba_servicos, columns=colunas, show="headings", height=7
    )
    self.tree_servicos.heading("nome", text="Apelido")
    self.tree_servicos.heading("url", text="URL Configurada")
    self.tree_servicos.column("nome", width=200)
    self.tree_servicos.column("url", width=510)
    self.tree_servicos.tag_configure(
        "par", background="#FFFFFF", foreground="#000000"
    )
    self.tree_servicos.tag_configure(
        "impar", background="#EEEBE7", foreground="#000000"
    )
    self.tree_servicos.pack(fill=tk.BOTH, expand=True, pady=(4, 6))

    self.tree_servicos.bind("<<TreeviewSelect>>", self.ao_selecionar_servico)

    btn_remover = ttk.Button(
        self.aba_servicos,
        text="Remover Selecionado",
        command=self.remover_servico_ui,
    )
    btn_remover.pack(anchor=tk.E)

    self.atualizar_tabela_servicos()

  # --------------------------------------------------------------------------
  # PERSISTÊNCIA DE SERVIÇOS E SINCRONIZAÇÃO DE ABAS
  # --------------------------------------------------------------------------
  def carregar_servicos(self):
    if os.path.exists(SERVICOS_FILE):
      try:
        with open(SERVICOS_FILE, "r", encoding="utf-8") as f:
          return json.load(f)
      except Exception:
        return {}
    return {}

  def persistir_servicos_json(self):
    try:
      with open(SERVICOS_FILE, "w", encoding="utf-8") as f:
        json.dump(self.servicos, f, indent=4, ensure_ascii=False)
    except Exception as e:
      messagebox.showerror("Erro", f"Não foi possível salvar os serviços: {e}")

  def salvar_servico_ui(self):
    nome = self.entry_srv_nome.get().strip()
    url = self.entry_srv_url.get().strip()

    if not nome or not url:
      messagebox.showwarning(
          "Atenção", "Preencha o apelido e a URL do serviço."
      )
      return

    self.servicos[nome] = url
    self.persistir_servicos_json()
    self.atualizar_tabela_servicos()
    self.atualizar_todos_combos()

    self.entry_srv_nome.delete(0, tk.END)
    self.entry_srv_url.delete(0, tk.END)

  def remover_servico_ui(self):
    selecionado = self.tree_servicos.selection()
    if not selecionado:
      return
    item = self.tree_servicos.item(selecionado[0])
    nome = item["values"][0]
    if nome in self.servicos:
      del self.servicos[nome]
      self.persistir_servicos_json()
      self.atualizar_tabela_servicos()
      self.atualizar_todos_combos()

  def ao_selecionar_servico(self, event):
    selecionado = self.tree_servicos.selection()
    if not selecionado:
      return
    nome, url = self.tree_servicos.item(selecionado[0])["values"]
    self.entry_srv_nome.delete(0, tk.END)
    self.entry_srv_nome.insert(0, nome)
    self.entry_srv_url.delete(0, tk.END)
    self.entry_srv_url.insert(0, url)

  def atualizar_tabela_servicos(self):
    for item in self.tree_servicos.get_children():
      self.tree_servicos.delete(item)
    for indice, (nome, url) in enumerate(self.servicos.items()):
      tag = "par" if indice % 2 == 0 else "impar"
      self.tree_servicos.insert(
          "", tk.END, values=(nome, url), tags=(tag,)
      )

  def atualizar_todos_combos(self):
    opcoes = [""] + [f"{nome} -> {url}" for nome, url in self.servicos.items()]
    todos_combos = (
        list(self.combos_empregador.values())
        + list(self.combos_gedoc.values())
        + list(self.combos_chassi.values())
    )
    for combo in todos_combos:
      atual = combo.get()
      combo["values"] = opcoes
      if atual in opcoes:
        combo.set(atual)

  def ao_trocar_aba(self, event):
    self.atualizar_todos_combos()

  # --------------------------------------------------------------------------
  # LÓGICA DE HISTÓRICO UDL E DIRETÓRIOS
  # --------------------------------------------------------------------------
  def carregar_historico_udls(self):
    historico = []
    if os.path.exists(HISTORICO_FILE):
      try:
        with open(HISTORICO_FILE, "r", encoding="utf-8") as f:
          dados = json.load(f)
          historico = dados.get("udls", [])
      except Exception:
        historico = []

    self.combo_udl["values"] = historico
    if historico:
      self.combo_udl.set(historico[0])

  def salvar_no_historico(self, novo_caminho_udl):
    if not novo_caminho_udl:
      return
    historico_atual = list(self.combo_udl["values"])
    if novo_caminho_udl in historico_atual:
      historico_atual.remove(novo_caminho_udl)
    historico_atual.insert(0, novo_caminho_udl)
    historico_atual = historico_atual[:15]

    self.combo_udl["values"] = historico_atual
    self.combo_udl.set(novo_caminho_udl)

    try:
      with open(HISTORICO_FILE, "w", encoding="utf-8") as f:
        json.dump({"udls": historico_atual}, f, indent=4)
    except Exception:
      pass

  def selecionar_pasta(self):
    pasta = filedialog.askdirectory(
        title="Selecione a pasta da nova aplicação"
    )
    if pasta:
      self.entry_pasta.delete(0, tk.END)
      self.entry_pasta.insert(0, pasta)

  def selecionar_pasta_udl(self):
    pasta_udl = filedialog.askdirectory(
        title="Selecione a PASTA onde os arquivos UDL estão armazenados"
    )
    if pasta_udl:
      self.combo_udl.set(os.path.normpath(pasta_udl))

  def log(self, mensagem, limpar=False):
    self.txt_log.config(state=tk.NORMAL)
    if limpar:
      self.txt_log.delete("1.0", tk.END)
    self.txt_log.insert(tk.END, mensagem + "\n")
    self.txt_log.see(tk.END)
    self.txt_log.config(state=tk.DISABLED)

  # --------------------------------------------------------------------------
  # LOCALIZAÇÃO E EXECUÇÃO DO FI.SqlResUtil.exe NA PASTA BIN
  # --------------------------------------------------------------------------
  def iniciar_fi_sql_res_util(self, pasta_raiz):
    """Localiza e inicia o executável FI.SqlResUtil.exe dentro de pastas 'bin'."""
    executaveis_encontrados = []
    for raiz, _, arquivos in os.walk(pasta_raiz):
      if os.path.basename(raiz).lower() == "bin":
        for nome in arquivos:
          if nome.lower() in ("fi.sqlresutil.exe", "fi.sqlresutil"):
            executaveis_encontrados.append(os.path.join(raiz, nome))

    if not executaveis_encontrados:
      self.log(
          "[AVISO] FI.SqlResUtil.exe não encontrado em nenhuma pasta 'bin' dentro do diretório alvo."
      )
      return

    for caminho_exe in executaveis_encontrados:
      try:
        pasta_bin = os.path.dirname(caminho_exe)
        subprocess.Popen([caminho_exe], cwd=pasta_bin)
        self.log(f"[EXECUTADO] FI.SqlResUtil.exe iniciado: {caminho_exe}")
      except Exception as e:
        self.log(f"[ERRO] Falha ao iniciar {caminho_exe}: {e}")

  # --------------------------------------------------------------------------
  # VARREDURA COMPLETA E PROCESSAMENTO AppSettings.config (Com Upsert)
  # --------------------------------------------------------------------------
  def aplicar_chaves_nos_xmls(self, pasta_raiz, dicionario_chaves):
    arquivos_encontrados = []
    for raiz, _, arquivos in os.walk(pasta_raiz):
      for nome in arquivos:
        if nome.lower() == "appsettings.config":
          arquivos_encontrados.append(os.path.join(raiz, nome))

    self.log(
        f"Varredura concluída: {len(arquivos_encontrados)} arquivo(s) AppSettings.config encontrado(s)."
    )

    modificados = 0
    for caminho_config in arquivos_encontrados:
      try:
        with open(caminho_config, "r", encoding="utf-8-sig") as f:
          conteudo = f.read()

        novo_conteudo = conteudo
        alterado = False
        criadas = []
        atualizadas = []

        for xml_key, novo_valor in dicionario_chaves.items():
          padrao_existe = re.compile(
              rf'<add\s+[^>]*?key="{re.escape(xml_key)}"[^>]*?>',
              re.IGNORECASE,
          )

          if padrao_existe.search(novo_conteudo):
            padrao_value = re.compile(
                rf'(<add\s+[^>]*?key="{re.escape(xml_key)}"[^>]*?value=")([^"]*)(")',
                re.IGNORECASE,
            )

            def substituir(match, val=novo_valor):
              return f"{match.group(1)}{val}{match.group(3)}"

            resultado, qtd = padrao_value.subn(substituir, novo_conteudo)
            if qtd > 0 and resultado != novo_conteudo:
              novo_conteudo = resultado
              alterado = True
              atualizadas.append(xml_key)
          else:
            nova_tag = f'  <add key="{xml_key}" value="{novo_valor}" />\n'
            padrao_fechamento = re.compile(
                r"(\s*</appSettings>)", re.IGNORECASE
            )

            if padrao_fechamento.search(novo_conteudo):

              def inserir_tag(match, tag=nova_tag):
                return f"\n{tag}{match.group(1).lstrip(chr(10))}"

              novo_conteudo = padrao_fechamento.sub(
                  inserir_tag, novo_conteudo, count=1
              )
              alterado = True
              criadas.append(xml_key)
            else:
              self.log(
                  f"[AVISO] Tag </appSettings> não encontrada em: {caminho_config}"
              )

        if alterado:
          with open(caminho_config, "w", encoding="utf-8") as f:
            f.write(novo_conteudo)

          detalhes = []
          if atualizadas:
            detalhes.append(f"atualizadas: {', '.join(atualizadas)}")
          if criadas:
            detalhes.append(f"criadas: {', '.join(criadas)}")

          self.log(f"[OK] {caminho_config} ({' | '.join(detalhes)})")
          modificados += 1
        else:
          self.log(f"[SEM ALTERAÇÃO] {caminho_config}")

      except Exception as e:
        self.log(f"[ERRO] Falha ao processar {caminho_config}: {e}")

    return modificados

  # --------------------------------------------------------------------------
  # VARREDURA COMPLETA E PROCESSAMENTO chassi / chassiSettings
  # --------------------------------------------------------------------------
  def aplicar_subsites_no_chassi(self, pasta_raiz, subsites_selecionados):
    mapa_tipo_produto = {name: tipo for _, name, tipo in SUBSITES_CHASSI}
    arquivos_encontrados = []
    for raiz, _, arquivos in os.walk(pasta_raiz):
      for nome in arquivos:
        nome_lower = nome.lower()
        if nome_lower in NOMES_ARQUIVO_CHASSI or nome_lower.startswith(
            "chassisettings"
        ):
          arquivos_encontrados.append(os.path.join(raiz, nome))

    self.log(
        f"Varredura concluída: {len(arquivos_encontrados)} arquivo(s) do Chassi encontrado(s)."
    )

    modificados = 0
    for caminho_chassi in arquivos_encontrados:
      try:
        with open(caminho_chassi, "r", encoding="utf-8-sig") as f:
          conteudo = f.read()

        novo_conteudo = conteudo
        alterado = False
        descomentados = []
        atualizados = []
        criados = []

        for subsite_name, nova_url in subsites_selecionados.items():
          # 1. Verifica se está comentado: <!--<subsite name="subsite_cp" ... />-->
          padrao_comentado = re.compile(
              rf'<!--\s*(<subsite\s+[^>]*?name="{re.escape(subsite_name)}"[^>]*?url=")([^"]*)("[^>]*?/?>)\s*-->',
              re.IGNORECASE,
          )

          if padrao_comentado.search(novo_conteudo):

            def descomentar_e_atualizar(match, val=nova_url):
              return f"{match.group(1)}{val}{match.group(3)}"

            resultado, qtd = padrao_comentado.subn(
                descomentar_e_atualizar, novo_conteudo
            )
            if qtd > 0:
              novo_conteudo = resultado
              alterado = True
              descomentados.append(subsite_name)
            continue

          # 2. Verifica se já está descomentado: <subsite name="subsite_cp" url="..." ... />
          padrao_ativo = re.compile(
              rf'(<subsite\s+[^>]*?name="{re.escape(subsite_name)}"[^>]*?url=")([^"]*)(")',
              re.IGNORECASE,
          )

          if padrao_ativo.search(novo_conteudo):

            def atualizar_ativo(match, val=nova_url):
              return f"{match.group(1)}{val}{match.group(3)}"

            resultado, qtd = padrao_ativo.subn(atualizar_ativo, novo_conteudo)
            if qtd > 0 and resultado != novo_conteudo:
              novo_conteudo = resultado
              alterado = True
              atualizados.append(subsite_name)
            continue

          # 3. Não existe no arquivo -> cria antes de </subsites>
          tipo_prod = mapa_tipo_produto.get(subsite_name, subsite_name)
          nova_tag = (
              f'    <subsite name="{subsite_name}" url="{nova_url}"'
              f' tipoProduto="{tipo_prod}" />\n'
          )
          padrao_fechamento = re.compile(r"(\s*</subsites>)", re.IGNORECASE)

          if padrao_fechamento.search(novo_conteudo):

            def inserir_subsite(match, tag=nova_tag):
              return f"\n{tag}{match.group(1).lstrip(chr(10))}"

            novo_conteudo = padrao_fechamento.sub(
                inserir_subsite, novo_conteudo, count=1
            )
            alterado = True
            criados.append(subsite_name)
          else:
            self.log(
                f"[AVISO] Tag </subsites> não encontrada em: {caminho_chassi}"
            )

        if alterado:
          with open(caminho_chassi, "w", encoding="utf-8") as f:
            f.write(novo_conteudo)

          detalhes = []
          if descomentados:
            detalhes.append(
                f"descomentados/atualizados: {', '.join(descomentados)}"
            )
          if atualizados:
            detalhes.append(f"atualizados: {', '.join(atualizados)}")
          if criados:
            detalhes.append(f"criados: {', '.join(criados)}")

          self.log(f"[OK] {caminho_chassi} ({' | '.join(detalhes)})")
          modificados += 1
        else:
          self.log(f"[SEM ALTERAÇÃO] {caminho_chassi}")

      except Exception as e:
        self.log(f"[ERRO] Falha ao processar {caminho_chassi}: {e}")

    return modificados

  # --------------------------------------------------------------------------
  # AÇÕES DOS BOTÕES DE CADA ABA
  # --------------------------------------------------------------------------
  def processar_geral(self):
    pasta_raiz = self.entry_pasta.get().strip()
    caminho_udl_bruto = self.combo_udl.get().strip()
    cod_ambiente = self.entry_cod_ambiente.get().strip()

    if not pasta_raiz or not os.path.exists(pasta_raiz):
      messagebox.showerror(
          "Erro", "Selecione uma pasta válida antes de continuar."
      )
      return

    if not caminho_udl_bruto:
      messagebox.showerror(
          "Atenção", "Selecione ou informe um caminho de diretório da UDL."
      )
      return

    caminho_udl = os.path.normpath(caminho_udl_bruto)
    if os.path.isfile(caminho_udl) or caminho_udl.lower().endswith(".udl"):
      caminho_udl = os.path.dirname(caminho_udl)

    self.salvar_no_historico(caminho_udl)

    self.log(f"[GERAL] Varrendo arquivos em: {pasta_raiz}", limpar=True)
    self.log(
        f"DiretorioUdls = {caminho_udl} | CODAMBIENTE = {cod_ambiente}\n"
    )

    chaves = {"DiretorioUdls": caminho_udl, "CODAMBIENTE": cod_ambiente}
    modificados = self.aplicar_chaves_nos_xmls(pasta_raiz, chaves)

    # Inicia o FI.SqlResUtil.exe somente na rotina Geral se a checkbox estiver marcada
    if self.var_executar_fiasql.get():
      self.log("")
      self.iniciar_fi_sql_res_util(pasta_raiz)

    self.log(f"\nOperação concluída! {modificados} arquivo(s) modificado(s).")
    messagebox.showinfo(
        "Sucesso", f"Geral concluído!\n{modificados} arquivo(s) atualizado(s)."
    )

  def _extrair_chaves_selecionadas(self, dicionario_combos):
    chaves_para_aplicar = {}
    for xml_key, combo in dicionario_combos.items():
      selecao = combo.get().strip()
      if " -> " in selecao:
        _, url = selecao.split(" -> ", 1)
        chaves_para_aplicar[xml_key] = url.strip()
    return chaves_para_aplicar

  def processar_web_empregador(self):
    pasta_raiz = self.entry_pasta.get().strip()
    if not pasta_raiz or not os.path.exists(pasta_raiz):
      messagebox.showerror(
          "Erro", "Selecione uma pasta válida no topo antes de continuar."
      )
      return

    chaves_para_aplicar = self._extrair_chaves_selecionadas(
        self.combos_empregador
    )
    if not chaves_para_aplicar:
      messagebox.showwarning(
          "Atenção",
          "Selecione pelo menos um serviço nos campos acima antes de aplicar.",
      )
      return

    self.log(
        f"[WEB EMPREGADOR] Varrendo e aplicando URLs em: {pasta_raiz}",
        limpar=True,
    )
    for k, v in chaves_para_aplicar.items():
      self.log(f"  • {k} -> {v}")
    self.log("")

    modificados = self.aplicar_chaves_nos_xmls(pasta_raiz, chaves_para_aplicar)

    self.log(f"\nOperação concluída! {modificados} arquivo(s) modificado(s).")
    messagebox.showinfo(
        "Sucesso",
        f"Web Empregador atualizado!\n{modificados} arquivo(s) modificado(s).",
    )

  def processar_web_gedoc(self):
    pasta_raiz = self.entry_pasta.get().strip()
    if not pasta_raiz or not os.path.exists(pasta_raiz):
      messagebox.showerror(
          "Erro", "Selecione uma pasta válida no topo antes de continuar."
      )
      return

    chaves_para_aplicar = self._extrair_chaves_selecionadas(self.combos_gedoc)
    if not chaves_para_aplicar:
      messagebox.showwarning(
          "Atenção",
          "Selecione pelo menos um serviço nos campos acima antes de aplicar.",
      )
      return

    self.log(
        f"[WEBGEDOC] Varrendo e aplicando URLs em: {pasta_raiz}", limpar=True
    )
    for k, v in chaves_para_aplicar.items():
      self.log(f"  • {k} -> {v}")
    self.log("")

    modificados = self.aplicar_chaves_nos_xmls(pasta_raiz, chaves_para_aplicar)

    self.log(f"\nOperação concluída! {modificados} arquivo(s) modificado(s).")
    messagebox.showinfo(
        "Sucesso",
        f"WebGEDoc atualizado!\n{modificados} arquivo(s) modificado(s).",
    )

  def processar_chassi(self):
    pasta_raiz = self.entry_pasta.get().strip()
    if not pasta_raiz or not os.path.exists(pasta_raiz):
      messagebox.showerror(
          "Erro", "Selecione uma pasta válida no topo antes de continuar."
      )
      return

    subsites_para_aplicar = self._extrair_chaves_selecionadas(
        self.combos_chassi
    )
    if not subsites_para_aplicar:
      messagebox.showwarning(
          "Atenção",
          "Selecione pelo menos um subsite nos campos acima antes de aplicar.",
      )
      return

    self.log(
        f"[CHASSI] Varrendo e descomentando subsites em: {pasta_raiz}",
        limpar=True,
    )
    for k, v in subsites_para_aplicar.items():
      self.log(f"  • {k} -> {v}")
    self.log("")

    modificados = self.aplicar_subsites_no_chassi(
        pasta_raiz, subsites_para_aplicar
    )

    self.log(f"\nOperação concluída! {modificados} arquivo(s) modificado(s).")
    messagebox.showinfo(
        "Sucesso",
        f"Chassi atualizado!\n{modificados} arquivo(s) modificado(s).",
    )


if __name__ == "__main__":
  root = tk.Tk()
  app = AjustarXMLApp(root)
  root.mainloop()