import json
import os
import re
import subprocess
import sys
import tempfile
import threading
import traceback
from datetime import datetime
from pathlib import Path
from tkinter import BOTH, DISABLED, END, NORMAL, StringVar, Text, Tk, filedialog, messagebox
from tkinter import ttk
from typing import Dict, List, Optional, Tuple

APP_TITLE = "Busca de Gabarito em Processos"
SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".txt", ".xlsx", ".xls"}
PROCESS_NUMBER_LABELS = [
    "PROCESSO",
    "N DO PROCESSO",
    "Nº DO PROCESSO",
    "NUMERO DO PROCESSO",
    "NÚMERO DO PROCESSO",
    "COD PROCESSO",
    "CÓDIGO DO PROCESSO",
    "CODIGO DO PROCESSO",
]
DRAWING_NUMBER_LABELS = [
    "N DESENHO",
    "Nº DESENHO",
    "NUMERO DO DESENHO",
    "NÚMERO DO DESENHO",
    "CODIGO DO DESENHO",
    "CÓDIGO DO DESENHO",
    "COD DESENHO",
    "DESENHO",
]
FIELD_LINE_LIMIT = 12
LOG_SEPARATOR = "-" * 70
BASE_DIR = Path(__file__).resolve().parent
REQUIRED_FOLDER_NAME = "EM LINHA"


def normalizar_gabarito(texto: str) -> str:
    """Normaliza texto para comparação flexível de gabaritos."""
    if texto is None:
        return ""
    texto = str(texto).upper()
    texto = texto.replace("\u00ba", "").replace("\u00aa", "")
    texto = re.sub(r"[\s\-_./\\]+", "", texto)
    texto = re.sub(r"[^A-Z0-9]", "", texto)
    return texto


def criar_padrao_gabarito(gabarito: str):
    gabarito_normalizado = normalizar_gabarito(gabarito)
    match = re.fullmatch(r"([A-Z]+)(\d+[A-Z0-9]*)", gabarito_normalizado)
    if not match:
        return None

    prefixo, numero = match.groups()
    padrao = rf"(?i)(?<![A-Z0-9]){re.escape(prefixo)}[\s\-_/]*{re.escape(numero)}(?![A-Z0-9])"
    return re.compile(padrao)


def extrair_gabaritos_do_texto(texto: str) -> set[str]:
    """Extrai os códigos de gabarito exatamente como aparecem no documento."""
    encontrados = set()
    if not texto:
        return encontrados

    padrao_direto = re.compile(r"(?i)(?<![A-Z0-9])(GAB[\s\-_/]*\d+[A-Z0-9]*)(?![A-Z0-9])")
    for match in padrao_direto.finditer(texto):
        encontrados.add(normalizar_gabarito(match.group(1)))

    padrao_lista = re.compile(
        r"(?i)(?<![A-Z0-9])GAB[\s\-_/]*(\d+[A-Z0-9]*(?:\s*(?:,|;|/|\be\b|\bou\b)\s*\d+[A-Z0-9]*)+)(?![A-Z0-9])"
    )
    for match in padrao_lista.finditer(texto):
        itens = re.split(r"(?i)\s*(?:,|;|/|\be\b|\bou\b)\s*", match.group(1))
        for item in itens:
            item_limpo = normalizar_gabarito(item)
            if item_limpo:
                encontrados.add(f"GAB{item_limpo}")

    return encontrados


def normalizar_nome_arquivo(texto: str) -> str:
    """Limpa separadores comuns do nome do arquivo para montar um título legível."""
    texto = re.sub(r"[_\-]+", " ", texto)
    texto = re.sub(r"\s+", " ", texto)
    return texto.strip(" .-_")


def limpar_texto_bruto(texto: str) -> str:
    if not texto:
        return ""
    texto = texto.replace("\x00", " ")
    texto = texto.replace("\r\n", "\n").replace("\r", "\n")
    texto = re.sub(r"[ \t]+", " ", texto)
    texto = re.sub(r"\n{3,}", "\n\n", texto)
    return texto.strip()


def selecionar_pasta(var_pasta: StringVar):
    pasta = filedialog.askdirectory(title="Selecione a pasta com os processos")
    if pasta:
        var_pasta.set(pasta)


def selecionar_arquivos():
    tipos = [
        ("Arquivos suportados", "*.pdf *.docx *.txt *.xlsx *.xls"),
        ("PDF", "*.pdf"),
        ("Word", "*.docx"),
        ("Texto", "*.txt"),
        ("Excel", "*.xlsx *.xls"),
        ("Todos os arquivos", "*.*"),
    ]
    return list(filedialog.askopenfilenames(title="Selecione os arquivos de processo", filetypes=tipos))


def arquivo_esta_em_pasta_em_linha(caminho: Path) -> bool:
    return REQUIRED_FOLDER_NAME.upper() in [parte.upper() for parte in caminho.parts]


def ler_pdf(caminho: Path) -> str:
    import pdfplumber

    textos = []
    with pdfplumber.open(str(caminho)) as pdf:
        for pagina in pdf.pages:
            pagina_texto = pagina.extract_text() or ""
            if pagina_texto:
                textos.append(pagina_texto)
    return limpar_texto_bruto("\n".join(textos))


def ler_docx(caminho: Path) -> str:
    from docx import Document

    documento = Document(str(caminho))
    paragrafos = [paragrafo.text for paragrafo in documento.paragraphs if paragrafo.text.strip()]
    tabelas = []
    for tabela in documento.tables:
        for linha in tabela.rows:
            celulas = [celula.text.strip() for celula in linha.cells if celula.text.strip()]
            if celulas:
                tabelas.append(" | ".join(celulas))
    return limpar_texto_bruto("\n".join(paragrafos + tabelas))


def ler_txt(caminho: Path) -> str:
    conteudo = ""
    for encoding in ("utf-8", "utf-8-sig", "cp1252", "latin-1"):
        try:
            conteudo = caminho.read_text(encoding=encoding)
            break
        except UnicodeDecodeError:
            continue
    if not conteudo:
        conteudo = caminho.read_text(errors="ignore")
    return limpar_texto_bruto(conteudo)


def ler_excel(caminho: Path) -> str:
    import pandas as pd

    engine = "openpyxl" if caminho.suffix.lower() == ".xlsx" else "xlrd"
    planilhas = pd.read_excel(caminho, sheet_name=None, dtype=str, engine=engine)
    partes = []
    for nome_planilha, df in planilhas.items():
        partes.append(f"Planilha: {nome_planilha}")
        df = df.fillna("")
        for _, linha in df.iterrows():
            valores = [str(valor).strip() for valor in linha.tolist() if str(valor).strip()]
            if valores:
                partes.append(" | ".join(valores))
    return limpar_texto_bruto("\n".join(partes))


def arquivo_contem_gabarito(texto: str, gabarito: str) -> bool:
    if not texto or not gabarito:
        return False

    gabarito_normalizado = normalizar_gabarito(gabarito)
    gabaritos_encontrados = extrair_gabaritos_do_texto(texto)
    return gabarito_normalizado in gabaritos_encontrados


def _extrair_valor_por_rotulos(texto: str, rotulos: List[str]) -> str:
    linhas = [linha.strip() for linha in texto.splitlines() if linha.strip()]
    padroes = [re.escape(rotulo) for rotulo in rotulos]
    regex_inline = re.compile(
        rf"(?i)\b(?:{'|'.join(padroes)})\b\s*(?:[:\-–]\s*|\s+)([A-Z0-9][^\n]{{1,120}})"
    )

    for match in regex_inline.finditer(texto):
        valor = match.group(1).strip(" :-\t")
        if valor:
            return valor

    for idx, linha in enumerate(linhas):
        linha_limpa = normalizar_gabarito(linha)
        for rotulo in rotulos:
            rotulo_limpo = normalizar_gabarito(rotulo)
            if rotulo_limpo and rotulo_limpo in linha_limpa:
                apos = re.split(r"[:\-–]", linha, maxsplit=1)
                if len(apos) > 1 and apos[1].strip():
                    return apos[1].strip()
                for proxima in linhas[idx + 1: idx + 1 + FIELD_LINE_LIMIT]:
                    if len(proxima.strip()) >= 3:
                        return proxima.strip()
    return ""


def _sanitizar_numero_processo(valor: str) -> str:
    valor = valor.strip()
    valor = re.sub(r"\s+", " ", valor)
    valor = re.sub(r"[^\w./\- ]", "", valor, flags=re.UNICODE)
    return valor.strip(" .-")


def _sanitizar_numero_desenho(valor: str) -> str:
    valor = valor.strip(" .-_")
    valor = re.sub(r"\s+", " ", valor)
    valor = re.sub(r"[^A-Z0-9./\- ]", "", valor.upper())
    return valor.strip(" .-_")


def extrair_numero_processo(texto: str, nome_arquivo: str) -> str:
    valor = _extrair_valor_por_rotulos(texto, PROCESS_NUMBER_LABELS)
    if valor:
        match = re.search(r"([A-Z]{2,}(?:[-/ ]?\d+)+(?:[-/][A-Z0-9]+)*|\d{2,}(?:[./-]\d+)*)", valor, re.IGNORECASE)
        if match:
            return _sanitizar_numero_processo(match.group(1).upper())
        return _sanitizar_numero_processo(valor.upper())

    padroes_documento = [
        r"(?i)\bPROC(?:ESSO)?[-/ ]?\d{2,}\b",
        r"(?i)\b\d{2,}(?:[./-]\d+){0,4}\b",
    ]
    for padrao in padroes_documento:
        match = re.search(padrao, texto)
        if match:
            return _sanitizar_numero_processo(match.group(0).upper())

    base = Path(nome_arquivo).stem
    match = re.match(r"(?i)^([A-Z]{2,}(?:[-_ ]?\d+)+(?:[-_ ]?[A-Z0-9]+)*)", base)
    if match:
        return _sanitizar_numero_processo(match.group(1).replace("_", "-").upper())
    match = re.match(r"^(\d{2,}(?:[._-]\d+)*)", base)
    if match:
        return _sanitizar_numero_processo(match.group(1).replace("_", "-").upper())
    return "NÃO IDENTIFICADO"


def extrair_numero_desenho(texto: str, nome_arquivo: str) -> str:
    valor = _extrair_valor_por_rotulos(texto, DRAWING_NUMBER_LABELS)
    if valor:
        match = re.search(r"([A-Z]{1,5}[- ]?\d+[A-Z0-9\-]*)", valor, re.IGNORECASE)
        if match:
            return _sanitizar_numero_desenho(match.group(1).replace(" ", "-"))
        valor = re.split(r"(?i)\b(?:revis[aã]o|emiss[aã]o|data|aprovado|alterado)\b", valor)[0]
        return _sanitizar_numero_desenho(valor)

    match = re.search(r"(?i)\b([A-Z]{1,5}-\d+[A-Z0-9\-]*)\b", texto)
    if match:
        return _sanitizar_numero_desenho(match.group(1))

    base = Path(nome_arquivo).stem.upper().replace("_", " ")
    match = re.match(r"^\s*([A-Z]{1,5}-\d+[A-Z0-9\-]*)\b", base)
    if match:
        return _sanitizar_numero_desenho(match.group(1))
    return "NÃO IDENTIFICADO"


def exportar_excel(resultados: List[Dict[str, str]], caminho_saida: Path):
    import pandas as pd
    from openpyxl import load_workbook

    df = pd.DataFrame(resultados, columns=["Número do Desenho"])
    df = df.drop_duplicates(subset=["Número do Desenho"]).sort_values(by=["Número do Desenho"])
    df.to_excel(caminho_saida, index=False)

    workbook = load_workbook(caminho_saida)
    worksheet = workbook.active
    for coluna in worksheet.columns:
        valores = [str(celula.value) if celula.value is not None else "" for celula in coluna]
        largura = max(len(valor) for valor in valores) + 2
        worksheet.column_dimensions[coluna[0].column_letter].width = min(max(largura, 18), 60)
    workbook.save(caminho_saida)


class CacheLeituraArquivos:
    """Cache temporário em disco para acelerar buscas repetidas."""

    def __init__(self):
        self.cache_path = Path(tempfile.gettempdir()) / "busca_gabarito_cache.json"
        self._dados = self._carregar()

    def _carregar(self) -> Dict[str, dict]:
        if self.cache_path.exists():
            try:
                return json.loads(self.cache_path.read_text(encoding="utf-8"))
            except Exception:
                return {}
        return {}

    def salvar(self):
        try:
            self.cache_path.write_text(json.dumps(self._dados, ensure_ascii=False), encoding="utf-8")
        except Exception:
            pass

    def obter(self, caminho: Path):
        chave = str(caminho.resolve())
        stat = caminho.stat()
        item = self._dados.get(chave)
        if not item:
            return None
        if item.get("mtime") == stat.st_mtime and item.get("size") == stat.st_size:
            return item.get("texto", "")
        return None

    def armazenar(self, caminho: Path, texto: str):
        stat = caminho.stat()
        self._dados[str(caminho.resolve())] = {
            "mtime": stat.st_mtime,
            "size": stat.st_size,
            "texto": texto,
        }


class AplicacaoBuscaGabarito:
    def __init__(self, root: Tk):
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("860x620")
        self.root.minsize(760, 520)

        self.var_pasta = StringVar()
        self.var_arquivos = StringVar(value="Nenhum arquivo selecionado.")
        self.var_gabarito = StringVar()
        self.var_status_final = StringVar(value="Selecione a pasta, informe o gabarito e inicie a pesquisa.")
        self.var_progresso = StringVar(value="0/0")

        self.cache = CacheLeituraArquivos()
        self.arquivo_resultado = None
        self.arquivo_log = None
        self.arquivos_selecionados = []

        self._montar_interface()

    def _montar_interface(self):
        frame_principal = ttk.Frame(self.root, padding=12)
        frame_principal.pack(fill=BOTH, expand=True)

        frame_origem = ttk.LabelFrame(frame_principal, text="Origem dos arquivos", padding=10)
        frame_origem.pack(fill="x", pady=(0, 10))

        ttk.Label(frame_origem, text="Pasta:").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=(0, 8))
        ttk.Entry(frame_origem, textvariable=self.var_pasta).grid(row=0, column=1, sticky="ew", padx=(0, 8), pady=(0, 8))
        ttk.Button(frame_origem, text="Selecionar pasta", command=self.ao_selecionar_pasta).grid(row=0, column=2, sticky="ew", pady=(0, 8))

        ttk.Label(frame_origem, text="Arquivos:").grid(row=1, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(frame_origem, textvariable=self.var_arquivos, state="readonly").grid(row=1, column=1, sticky="ew", padx=(0, 8))
        ttk.Button(frame_origem, text="Selecionar arquivos", command=self.ao_selecionar_arquivos).grid(row=1, column=2, sticky="ew")
        frame_origem.columnconfigure(1, weight=1)

        frame_gabarito = ttk.LabelFrame(frame_principal, text="Gabarito", padding=10)
        frame_gabarito.pack(fill="x", pady=(0, 10))

        ttk.Label(frame_gabarito, text="Código do gabarito:").pack(side="left")
        ttk.Entry(frame_gabarito, textvariable=self.var_gabarito, width=30).pack(side="left", padx=(8, 8))
        self.btn_pesquisar = ttk.Button(frame_gabarito, text="Iniciar pesquisa", command=self.iniciar_pesquisa)
        self.btn_pesquisar.pack(side="left")
        self.btn_abrir_excel = ttk.Button(frame_gabarito, text="Abrir planilha", command=self.abrir_planilha, state=DISABLED)
        self.btn_abrir_excel.pack(side="left", padx=(8, 0))

        frame_progresso = ttk.LabelFrame(frame_principal, text="Progresso", padding=10)
        frame_progresso.pack(fill="x", pady=(0, 10))

        self.progressbar = ttk.Progressbar(frame_progresso, mode="determinate")
        self.progressbar.pack(fill="x", expand=True, side="left")
        ttk.Label(frame_progresso, textvariable=self.var_progresso, width=12).pack(side="left", padx=(8, 0))

        frame_log = ttk.LabelFrame(frame_principal, text="Status / Log", padding=10)
        frame_log.pack(fill=BOTH, expand=True, pady=(0, 10))

        self.txt_log = Text(frame_log, wrap="word", height=18, state="disabled")
        self.txt_log.pack(fill=BOTH, expand=True)

        frame_rodape = ttk.Frame(frame_principal)
        frame_rodape.pack(fill="x")
        ttk.Label(frame_rodape, textvariable=self.var_status_final).pack(side="left", fill="x", expand=True)

    def log(self, mensagem: str):
        horario = datetime.now().strftime("%H:%M:%S")
        texto = f"[{horario}] {mensagem}"
        self.txt_log.config(state="normal")
        self.txt_log.insert(END, texto + "\n")
        self.txt_log.see(END)
        self.txt_log.config(state="disabled")
        self.root.update_idletasks()

    def ao_selecionar_pasta(self):
        selecionar_pasta(self.var_pasta)
        if self.var_pasta.get().strip():
            self.arquivos_selecionados = []
            self.var_arquivos.set("Nenhum arquivo selecionado.")
            self.var_status_final.set("Pasta selecionada. A busca considerará apenas subpastas 'EM LINHA'.")

    def ao_selecionar_arquivos(self):
        arquivos = selecionar_arquivos()
        if arquivos:
            self.arquivos_selecionados = [Path(arquivo) for arquivo in arquivos]
            self.var_pasta.set("")
            self.var_arquivos.set(f"{len(self.arquivos_selecionados)} arquivo(s) selecionado(s).")
            self.var_status_final.set("Arquivos selecionados. Apenas arquivos dentro de 'EM LINHA' serão usados.")

    def atualizar_progresso(self, atual: int, total: int):
        self.progressbar["maximum"] = max(total, 1)
        self.progressbar["value"] = atual
        self.var_progresso.set(f"{atual}/{total}")
        self.root.update_idletasks()

    def iniciar_pesquisa(self):
        pasta = self.var_pasta.get().strip()
        gabarito_digitado = self.var_gabarito.get().strip()

        if not gabarito_digitado:
            messagebox.showwarning(APP_TITLE, "Informe o código do gabarito.")
            return

        arquivos = []
        origem = BASE_DIR

        if self.arquivos_selecionados:
            arquivos = self.filtrar_arquivos_compativeis(self.arquivos_selecionados)
            if arquivos:
                origem = arquivos[0].parent
        else:
            if not pasta:
                messagebox.showwarning(APP_TITLE, "Selecione uma pasta ou escolha arquivos antes de iniciar a pesquisa.")
                return

            caminho_pasta = Path(pasta)
            if not caminho_pasta.exists() or not caminho_pasta.is_dir():
                messagebox.showerror(APP_TITLE, "A pasta selecionada não é válida.")
                return

            origem = caminho_pasta
            arquivos = self.listar_arquivos_compativeis(caminho_pasta)

        if not arquivos:
            messagebox.showwarning(APP_TITLE, "Nenhum arquivo compatível foi encontrado na seleção informada.")
            self.var_status_final.set("Nenhum arquivo compatível encontrado.")
            return

        self.btn_pesquisar.config(state=DISABLED)
        self.btn_abrir_excel.config(state=DISABLED)
        self.arquivo_resultado = None
        self.txt_log.config(state="normal")
        self.txt_log.delete("1.0", END)
        self.txt_log.config(state="disabled")
        self.var_status_final.set("Processando arquivos...")
        self.atualizar_progresso(0, 0)

        thread = threading.Thread(
            target=self._executar_pesquisa, args=(origem, gabarito_digitado, arquivos), daemon=True
        )
        thread.start()

    def listar_arquivos_compativeis(self, pasta: Path) -> List[Path]:
        return sorted(
            [
                arquivo
                for arquivo in pasta.rglob("*")
                if arquivo.is_file()
                and arquivo.suffix.lower() in SUPPORTED_EXTENSIONS
                and arquivo_esta_em_pasta_em_linha(arquivo)
            ]
        )

    def filtrar_arquivos_compativeis(self, arquivos: List[Path]) -> List[Path]:
        return sorted(
            [
                arquivo
                for arquivo in arquivos
                if arquivo.is_file()
                and arquivo.suffix.lower() in SUPPORTED_EXTENSIONS
                and arquivo_esta_em_pasta_em_linha(arquivo)
            ]
        )

    def _executar_pesquisa(self, pasta: Path, gabarito_digitado: str, arquivos: List[Path]):
        try:
            resultados, caminho_saida, arquivo_log = self.processar_pasta(pasta, gabarito_digitado, arquivos)
            self.arquivo_log = arquivo_log

            if resultados:
                self.arquivo_resultado = caminho_saida
                self.root.after(
                    0,
                    lambda: self._finalizar_interface_sucesso(
                        len(resultados), str(caminho_saida), str(arquivo_log)
                    ),
                )
            else:
                self.root.after(
                    0,
                    lambda: self._finalizar_interface_sem_resultados(str(arquivo_log)),
                )
        except Exception as exc:
            detalhes = "".join(traceback.format_exception(exc))
            self.root.after(0, lambda: self.log(f"Erro inesperado: {exc}"))
            self.root.after(0, lambda: self._finalizar_interface_erro(detalhes))

    def _finalizar_interface_sucesso(self, total_encontrados: int, caminho_saida: str, caminho_log: str):
        self.btn_pesquisar.config(state=NORMAL)
        self.btn_abrir_excel.config(state=NORMAL)
        self.var_status_final.set(
            f"{total_encontrados} processo(s) encontrado(s). Excel salvo em: {caminho_saida}"
        )
        self.log(f"Pesquisa concluída. {total_encontrados} processo(s) encontrado(s).")
        self.log(f"Planilha salva em: {caminho_saida}")
        self.log(f"Log de execução: {caminho_log}")
        messagebox.showinfo(
            APP_TITLE,
            f"Pesquisa concluída.\n\nProcessos encontrados: {total_encontrados}\nPlanilha: {caminho_saida}",
        )

    def _finalizar_interface_sem_resultados(self, caminho_log: str):
        self.btn_pesquisar.config(state=NORMAL)
        self.var_status_final.set("Nenhum processo foi encontrado para o gabarito informado.")
        self.log("Nenhum processo encontrado.")
        self.log(f"Log de execução: {caminho_log}")
        messagebox.showinfo(APP_TITLE, "Nenhum processo encontrado para o gabarito informado.")

    def _finalizar_interface_erro(self, detalhes: str):
        self.btn_pesquisar.config(state=NORMAL)
        self.var_status_final.set("A pesquisa terminou com erro inesperado.")
        messagebox.showerror(APP_TITLE, f"Ocorreu um erro inesperado.\n\n{detalhes}")

    def abrir_planilha(self):
        if not self.arquivo_resultado or not self.arquivo_resultado.exists():
            messagebox.showwarning(APP_TITLE, "Nenhuma planilha disponível para abrir.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.arquivo_resultado)  # type: ignore[attr-defined]
            elif sys.platform == "darwin":
                subprocess.run(["open", str(self.arquivo_resultado)], check=False)
            else:
                subprocess.run(["xdg-open", str(self.arquivo_resultado)], check=False)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Não foi possível abrir a planilha.\n\n{exc}")

    def ler_arquivo(self, caminho: Path) -> str:
        texto_cache = self.cache.obter(caminho)
        if texto_cache is not None:
            return texto_cache

        extensao = caminho.suffix.lower()
        if extensao == ".pdf":
            texto = ler_pdf(caminho)
        elif extensao == ".docx":
            texto = ler_docx(caminho)
        elif extensao == ".txt":
            texto = ler_txt(caminho)
        elif extensao in {".xlsx", ".xls"}:
            texto = ler_excel(caminho)
        else:
            raise ValueError(f"Formato não suportado: {extensao}")

        self.cache.armazenar(caminho, texto)
        return texto

    def processar_pasta(
        self,
        pasta: Path,
        gabarito_digitado: str,
        arquivos: List[Path],
    ) -> Tuple[List[Dict[str, str]], Optional[Path], Path]:
        gabarito_normalizado = normalizar_gabarito(gabarito_digitado)
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        arquivo_log = BASE_DIR / f"log_busca_gabarito_{timestamp}.txt"
        resultados = []
        extensoes_presentes = sorted({arquivo.suffix.lower() for arquivo in arquivos})
        linhas_log = [
            f"{APP_TITLE}",
            LOG_SEPARATOR,
            f"Data/hora: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}",
            f"Pasta: {pasta}",
            f"Filtro de pasta obrigatório: {REQUIRED_FOLDER_NAME}",
            f"Gabarito informado: {gabarito_digitado}",
            f"Gabarito normalizado: {gabarito_normalizado}",
            f"Extensões encontradas: {', '.join(extensoes_presentes)}",
            LOG_SEPARATOR,
        ]

        self.root.after(0, lambda: self.log(f"{len(arquivos)} arquivo(s) compatível(is) encontrado(s)."))
        self.root.after(0, lambda: self.atualizar_progresso(0, len(arquivos)))

        for indice, arquivo in enumerate(arquivos, start=1):
            self.root.after(0, lambda i=indice, t=len(arquivos): self.atualizar_progresso(i, t))
            self.root.after(0, lambda a=arquivo: self.log(f"Lendo: {a.name}"))
            try:
                texto = self.ler_arquivo(arquivo)
                if not texto:
                    linhas_log.append(f"[AVISO] Sem texto extraível: {arquivo}")
                    self.root.after(0, lambda a=arquivo: self.log(f"Sem texto extraível: {a.name}"))
                    continue

                if arquivo_contem_gabarito(texto, gabarito_normalizado):
                    numero_desenho = extrair_numero_desenho(texto, arquivo.name)
                    resultados.append(
                        {
                            "Número do Desenho": numero_desenho,
                        }
                    )
                    linhas_log.append(
                        f"[OK] Gabarito encontrado em {arquivo} -> Desenho: {numero_desenho}"
                    )
                    self.root.after(
                        0,
                        lambda d=numero_desenho: self.log(
                            f"Encontrado -> Desenho: {d}"
                        ),
                    )
                else:
                    linhas_log.append(f"[INFO] Gabarito não encontrado em: {arquivo}")
            except ModuleNotFoundError as exc:
                nome_modulo = getattr(exc, "name", "dependência desconhecida")
                linhas_log.append(f"[ERRO] Dependência ausente para processar {arquivo}: {nome_modulo}")
                self.root.after(
                    0,
                    lambda a=arquivo, m=nome_modulo: self.log(
                        f"Arquivo ignorado por dependência ausente ({m}): {a.name}"
                    ),
                )
            except Exception as exc:
                linhas_log.append(f"[ERRO] Falha ao processar {arquivo}: {exc}")
                self.root.after(0, lambda a=arquivo, e=exc: self.log(f"Falha em {a.name}: {e}"))

        self.cache.salvar()

        resultados_unicos = list(
            {
                item["Número do Desenho"].strip(): item
                for item in resultados
            }.values()
        )

        arquivo_log.write_text("\n".join(linhas_log), encoding="utf-8")

        if not resultados_unicos:
            return [], None, arquivo_log

        nome_saida = f"resultado_{gabarito_digitado.strip().replace(' ', '_')}.xlsx"
        caminho_saida = BASE_DIR / nome_saida
        exportar_excel(resultados_unicos, caminho_saida)
        return resultados_unicos, caminho_saida, arquivo_log


def main():
    root = Tk()
    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    AplicacaoBuscaGabarito(root)
    root.mainloop()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        detalhes = traceback.format_exc()
        log_erro = Path.cwd() / "erro_inicializacao_busca_gabarito.txt"
        try:
            log_erro.write_text(detalhes, encoding="utf-8")
        except Exception:
            pass

        try:
            raiz_erro = Tk()
            raiz_erro.withdraw()
            messagebox.showerror(
                APP_TITLE,
                "O programa encontrou um erro ao iniciar.\n\n"
                "Veja o arquivo 'erro_inicializacao_busca_gabarito.txt' na mesma pasta do programa.",
            )
            raiz_erro.destroy()
        except Exception:
            pass
