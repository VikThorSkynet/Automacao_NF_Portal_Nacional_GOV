import json
import msvcrt
import os
import re
from copy import copy
from contextlib import contextmanager
from hashlib import sha256
from pathlib import Path, PurePosixPath
from posixpath import normpath
from tempfile import NamedTemporaryFile
from time import sleep
from xml.dom import minidom
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple

from planilha import colunas_planilha


# 50 posições. Desde 12/2026 o portal gera chaves com letras maiúsculas.
# As 9 primeiras (município, ambiente e tipo de inscrição) continuam numéricas.
CHAVE_NFSE = re.compile(r"[0-9]{9}[0-9A-Z]{41}")
# Anotação de linha pulada na coluna de erro: não bloqueia a linha, que volta no próximo lote.
ANOTACAO_PULADA = "Pulada"


def marcada_com_erro(valor) -> bool:
    """A coluna de erro bloqueia a linha quando começa com "Erro" (ex.: "Erro: CPF rejeitado...")."""
    return isinstance(valor, str) and valor.strip().upper().startswith("ERRO")


class EmissaoIncerta(RuntimeError):
    """O clique em Emitir aconteceu, mas a chave não foi confirmada."""
NS_PLANILHA = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_RELACAO = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def caminhos_planilha(pacote, nome_aba):
    livro = ElementTree.fromstring(pacote.read("xl/workbook.xml"))
    aba = next(a for a in livro.findall(f".//{{{NS_PLANILHA}}}sheet") if a.get("name") == nome_aba)
    id_aba = aba.get(f"{{{NS_RELACAO}}}id")
    relacoes = ElementTree.fromstring(pacote.read("xl/_rels/workbook.xml.rels"))

    def caminho(relacao):
        destino = relacao.attrib["Target"]
        return destino.lstrip("/") if destino.startswith("/") else normpath(str(PurePosixPath("xl", destino)))

    return (
        caminho(next(r for r in relacoes if r.get("Id") == id_aba)),
        caminho(next(r for r in relacoes if r.attrib["Type"].endswith("/styles"))),
    )


def filhos(elemento, nome):
    return [no for no in elemento.childNodes if no.namespaceURI == NS_PLANILHA and no.localName == nome]


def novo_elemento(documento, pai, nome):
    qualificado = f"{pai.prefix}:{nome}" if pai.prefix else nome
    return documento.createElementNS(NS_PLANILHA, qualificado)


def estilo_texto(estilos, indice):
    estilos_celula = estilos.getElementsByTagNameNS(NS_PLANILHA, "cellXfs")[0]
    opcoes = filhos(estilos_celula, "xf")
    novo = opcoes[indice].cloneNode(deep=True)
    novo.setAttribute("numFmtId", "49")
    novo.setAttribute("applyNumberFormat", "1")
    novo.setAttribute("quotePrefix", "1")
    for i, opcao in enumerate(opcoes):
        if opcao.toxml() == novo.toxml():
            return i, False
    estilos_celula.appendChild(novo)
    estilos_celula.setAttribute("count", str(len(opcoes) + 1))
    return len(opcoes), True


def atualizar_celulas_excel(origem, destino, aba, alteracoes):
    """Grava [(coordenada, texto ou None para apagar, chave)] sem tocar nas demais partes do Excel.

    Preserva fórmulas em cache e objetos de desenho; a chave é gravada como texto.
    """
    with ZipFile(origem) as pacote:
        caminho_aba, caminho_estilos = caminhos_planilha(pacote, aba)
        documento = minidom.parseString(pacote.read(caminho_aba))
        dados = documento.getElementsByTagNameNS(NS_PLANILHA, "sheetData")[0]
        estilos = None
        alterados = {}
        for coordenada, valor, chave in alteracoes:
            numero_linha, numero_coluna = coordinate_to_tuple(coordenada)
            linha = next(r for r in filhos(dados, "row") if r.getAttribute("r") == str(numero_linha))
            celulas = filhos(linha, "c")
            celula = next((c for c in celulas if c.getAttribute("r") == coordenada), None)
            if celula is None:
                if valor is None:
                    continue
                celula = novo_elemento(documento, linha, "c")
                celula.setAttribute("r", coordenada)
                seguinte = next((c for c in celulas if coordinate_to_tuple(c.getAttribute("r"))[1] > numero_coluna),
                                next(iter(filhos(linha, "extLst")), None))
                linha.insertBefore(celula, seguinte)
            if filhos(celula, "f"):
                raise RuntimeError(f"{coordenada} contém uma fórmula. Confira a célula no Excel.")
            for nome in ("v", "is"):
                for antigo in filhos(celula, nome):
                    celula.removeChild(antigo)
            if valor is None:
                if celula.hasAttribute("t"):
                    celula.removeAttribute("t")
                continue
            celula.setAttribute("t", "inlineStr")
            conteudo = novo_elemento(documento, celula, "is")
            texto = novo_elemento(documento, conteudo, "t")
            texto.appendChild(documento.createTextNode(valor))
            conteudo.appendChild(texto)
            celula.insertBefore(conteudo, next(iter(filhos(celula, "extLst")), None))

            if chave:
                estilos = estilos or minidom.parseString(pacote.read(caminho_estilos))
                indice, mudou = estilo_texto(estilos, int(celula.getAttribute("s") or "0"))
                celula.setAttribute("s", str(indice))
                if mudou:
                    alterados[caminho_estilos] = estilos.toxml(encoding="utf-8")
        alterados[caminho_aba] = documento.toxml(encoding="utf-8")

        with ZipFile(destino, "w") as saida:
            saida.comment = pacote.comment
            for item in pacote.infolist():
                conteudo = alterados[item.filename] if item.filename in alterados else pacote.read(item)
                saida.writestr(copy(item), conteudo)


def atualizar_celula_excel(origem, destino, aba, coordenada, valor, *, chave):
    atualizar_celulas_excel(origem, destino, aba, [(coordenada, valor, chave)])


def assinatura_arquivo(caminho: Path) -> tuple[int, int]:
    # Só modificação e tamanho: a data de acesso muda ao apenas ler o arquivo e gerava pausas falsas.
    info = caminho.stat()
    return info.st_mtime_ns, info.st_size


def substituir_planilha(temporario: Path, destino: Path, tentativas: int = 5, espera_s: float = 2) -> None:
    """Troca a planilha pelo arquivo gravado. O OneDrive pode segurar o arquivo por alguns segundos."""
    for tentativa in range(tentativas):
        try:
            os.replace(temporario, destino)
            return
        except PermissionError as erro:
            if tentativa == tentativas - 1:
                raise RuntimeError(
                    f"Acesso negado ao salvar {destino.name}. Feche a planilha no Excel "
                    "(e aguarde o OneDrive sincronizar) e clique em Retomar. A chave fica guardada."
                ) from erro
            sleep(espera_s)


@contextmanager
def arquivo_temporario(destino: Path):
    with NamedTemporaryFile(dir=destino.parent, suffix=destino.suffix, delete=False) as arquivo:
        temporario = Path(arquivo.name)
    try:
        yield temporario
    finally:
        temporario.unlink(missing_ok=True)


class Registro:
    def __init__(self, excel: Path):
        self.excel = excel.resolve()
        self.pendente = self.excel.with_suffix(self.excel.suffix + ".nfse-pendente.json")
        self.trava = self.excel.with_suffix(self.excel.suffix + ".nfse.lock")

    @contextmanager
    def exclusivo(self):
        with self.trava.open("a+b") as arquivo:
            if arquivo.tell() == 0:
                arquivo.write(b"\0")
                arquivo.flush()
            arquivo.seek(0)
            try:
                msvcrt.locking(arquivo.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as erro:
                raise RuntimeError("Já existe outro lote usando esta planilha.") from erro
            try:
                yield
            finally:
                arquivo.seek(0)
                msvcrt.locking(arquivo.fileno(), msvcrt.LK_UNLCK, 1)

    def ler_pendente(self):
        return json.loads(self.pendente.read_text(encoding="utf-8")) if self.pendente.exists() else None

    def salvar_pendente(self, dados):
        with arquivo_temporario(self.pendente) as temporario:
            temporario.write_text(json.dumps(dados), encoding="utf-8")
            os.replace(temporario, self.pendente)

    def limpar_pendente(self):
        self.pendente.unlink(missing_ok=True)

    def ler_linha(self, linha, preparar):
        planilha = load_workbook(self.excel, read_only=True, data_only=True)
        try:
            aba = planilha.active
            return preparar(aba), self.identidade(aba, linha)
        finally:
            planilha.close()

    @staticmethod
    def identidade(aba, linha):
        colunas = colunas_planilha(aba)
        campos = [aba[f"{coluna}{linha}"].value for coluna in ("B", "C", colunas.valor)]
        assinatura = sha256(repr(campos).encode("utf-8")).hexdigest()
        dados = {"aba": aba.title, "linha": linha, "assinatura": assinatura}
        if colunas.cep:
            cep = aba[f"{colunas.cep}{linha}"].value
            dados["assinatura_cep"] = sha256(repr(cep).encode("utf-8")).hexdigest()
        return dados

    def conferir_linha(self, dados, *, aceitar_gravada=False):
        linha = dados["linha"]
        celulas, atual = self.ler_linha(
            linha, lambda aba: self.conferir_celulas(aba, dados, aceitar_gravada)
        )
        campos = ("aba", "linha", "assinatura")
        if "assinatura_cep" in dados:
            campos += ("assinatura_cep",)
        if any(atual.get(campo) != dados[campo] for campo in campos):
            raise RuntimeError(f"Os dados da linha {linha} mudaram no Excel.")
        return celulas

    def conferir_celulas(self, aba, dados, aceitar_gravada):
        linha = dados["linha"]
        colunas = colunas_planilha(aba)
        celula_chave = f"{colunas.chave}{linha}"
        celula_erro = f"{colunas.erro}{linha}"
        atual = aba[celula_chave].value
        if atual not in (None, ""):
            chave = dados.get("chave")
            texto = str(atual).lstrip("'")
            if aceitar_gravada and CHAVE_NFSE.fullmatch(texto) and chave in (None, texto):
                return celula_chave, celula_erro, texto
            raise RuntimeError(f"{celula_chave} já está preenchida. Confira a nota no Excel.")
        if marcada_com_erro(aba[celula_erro].value):
            raise RuntimeError(f"{celula_erro} já está marcada com Erro.")
        return celula_chave, celula_erro, None

    def conferir_pendente(self, dados):
        celula_chave, _, atual = self.conferir_linha(dados, aceitar_gravada=True)
        if atual is None and not dados.get("chave"):
            raise EmissaoIncerta(
                f"Linha {dados['linha']}: a emissão anterior ficou sem confirmação. "
                f"Consulte as notas emitidas no portal. Se encontrar a nota, informe a chave em {celula_chave}."
            )
        return atual

    def reconciliar(self, dados):
        atual = self.conferir_pendente(dados)
        if atual is None:
            self.gravar(dados, dados["chave"])
        self.limpar_pendente()

    def gravar(self, dados, chave=None, *, nota="Erro"):
        """Grava a chave na coluna de chave ou, sem chave, a nota na coluna de erro.

        Ao gravar a chave, apaga uma anotação antiga de linha pulada na coluna de erro.
        """
        if chave is not None and not CHAVE_NFSE.fullmatch(chave):
            raise ValueError("A chave de acesso deve ter 50 caracteres (números e letras maiúsculas).")
        original = assinatura_arquivo(self.excel)
        celula_chave, celula_erro, _ = self.conferir_linha(dados)
        if chave is not None:
            coordenada, esperado = celula_chave, chave
            alteracoes = [(celula_chave, chave, True)]
            anotacao = self.ler_linha(dados["linha"], lambda aba: aba[celula_erro].value)[0]
            if isinstance(anotacao, str) and anotacao.strip().startswith(ANOTACAO_PULADA):
                alteracoes.append((celula_erro, None, False))
        else:
            coordenada, esperado = celula_erro, nota
            alteracoes = [(celula_erro, nota, False)]
        with arquivo_temporario(self.excel) as temporario:
            atualizar_celulas_excel(self.excel, temporario, dados["aba"], alteracoes)
            salvo = load_workbook(temporario, read_only=True)
            try:
                confirmado = salvo[dados["aba"]][coordenada]
                if confirmado.value != esperado or confirmado.data_type != "s":
                    raise RuntimeError(f"Não foi possível verificar {coordenada}.")
                if len(alteracoes) > 1 and salvo[dados["aba"]][celula_erro].value not in (None, ""):
                    raise RuntimeError(f"Não foi possível limpar {celula_erro}.")
            finally:
                salvo.close()
            if assinatura_arquivo(self.excel) != original:
                raise RuntimeError("A planilha mudou durante a gravação. Feche o Excel e confira.")
            substituir_planilha(temporario, self.excel)
        return coordenada

    def anotar(self, dados, texto):
        """Escreve na coluna de erro por que a linha foi pulada. A linha continua elegível."""
        if not texto.startswith(ANOTACAO_PULADA):
            raise ValueError(f"A anotação de linha pulada deve começar com {ANOTACAO_PULADA}.")
        return self.gravar(dados, nota=texto)

    def marcar_incerta(self, dados, texto):
        """Bloqueia a linha com Erro (emissão sem confirmação) e libera a pendência para seguir o lote."""
        if not marcada_com_erro(texto):
            raise ValueError("A marcação de emissão incerta deve começar com Erro.")
        celula = self.gravar(dados, nota=texto)
        self.limpar_pendente()
        return celula
