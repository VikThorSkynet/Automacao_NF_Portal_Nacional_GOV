import logging
import re
from contextlib import nullcontext
from datetime import datetime
from threading import Event
from time import monotonic
from xml.etree import ElementTree

from playwright.sync_api import Error, TimeoutError, expect

import pessoas
import servico
import valores
from planilha import ler_intervalo
from registro import CHAVE_NFSE, EmissaoIncerta, Registro


PORTAL = "https://www.nfse.gov.br/EmissorNacional/"
CAMPO_PESSOAS = "#DataCompetencia"
NOVA_NFSE = "Nova NFS-e"
ESPERA_TELA_MS = 3000
INTERVALO_TENTATIVA_S = 3
# Pedido do usuário (30/11/2026): sem resposta numa pausa, anotar o motivo na planilha e seguir.
ESPERA_PAUSA_S = 60
# Muitas notas puladas seguidas indicam problema geral no portal: aí a Central espera o operador.
LIMITE_PULOS_SEGUIDOS = 5
MOTIVO_SESSAO = "Sessão expirada. Entre novamente e volte à etapa do lote."
MOTIVO_SEM_INTERNET = "Sem conexão. Restabeleça a internet e clique em Retomar."
MOTIVO_FALHA_REDE = "Falha de conexão. Restabeleça a internet e clique em Retomar."
FALHA_REDE = re.compile(r"ERR_(?:INTERNET_DISCONNECTED|NAME_NOT_RESOLVED|CONNECTION_\w+|NETWORK_\w+|TIMED_OUT)")
SESSAO_EXPIRADA = re.compile(r"sessão.{0,45}(?:expir|encerr)|tempo.{0,35}(?:esgot|sessão)", re.I)
TOMADOR_REJEITADO = re.compile(
    r"(?:CPF(?:/CNPJ)?|CNPJ|tomador)[^.!?\n]{0,40}(?:inválido|não encontrad[oa])", re.I
)


class PararLote(Exception):
    pass


class ErroDaLinha(Exception):
    pass


class PularLinha(Exception):
    """Abandona o rascunho da linha atual (sempre antes do clique em Emitir) e segue para a próxima."""

    def __init__(self, motivo, como):
        super().__init__(motivo)
        self.como = como


def agora():
    return datetime.now().strftime("%d/%m %H:%M")


def aba_pessoas(contexto, preferida):
    def tela_disponivel(pagina):
        if pagina.is_closed() or not pagina.url.lower().startswith((
            PORTAL.lower(), "https://nfse.gov.br/emissornacional/",
        )):
            return False
        try:
            return pagina.locator(CAMPO_PESSOAS).is_visible()
        except Error:
            if pagina.is_closed():
                return False
            raise

    if tela_disponivel(preferida):
        return preferida
    abertas = [pagina for pagina in contexto.pages if pagina != preferida and tela_disponivel(pagina)]
    return abertas[0] if len(abertas) == 1 else None


def mensagem_segura(texto, nome=""):
    texto = str(texto).splitlines()[0] if str(texto) else ""
    if nome:
        texto = re.sub(re.escape(nome), "[nome]", texto, flags=re.I)
    texto = re.sub(r"https?://\S+", "[endereço]", texto)
    return re.sub(r"(?<!\d)(?:\d[./\- ]?){11,}\d?(?!\d)", "[identificador]", texto)[:240]


def causas(erro):
    while erro is not None:
        yield erro
        erro = erro.__cause__


def ler_chave_xml(caminho):
    raiz = ElementTree.parse(caminho).getroot()
    chaves = {
        chave for no in raiz.iter()
        if no.tag.rsplit("}", 1)[-1] == "infNFSe"
        and (chave := no.get("Id", "").removeprefix("NFS"))
        and CHAVE_NFSE.fullmatch(chave)
    }
    if len(chaves) != 1:
        raise ValueError("O XML não contém uma chave de acesso inequívoca da NFS-e.")
    return chaves.pop()


def capturar_chave(pagina):
    # Limita a busca ao campo de chave, sem extrair números de outras áreas da página.
    valores_chave = pagina.evaluate(r"""() => {
      const rotulo = /^chave de acesso(?:\s+(?:da|do)\s+(?:nfs-?e|nota))?\s*:?$/i;
      const resultados = [];
      for (const el of document.querySelectorAll('label,dt,th,strong,b,span,div,input')) {
        if (!el.getClientRects().length) continue;
        const campo = el instanceof HTMLInputElement &&
          /chave\s*de\s*acesso|chaveacesso/i.test(
            [el.id, el.name, el.getAttribute('aria-label')].join(' ')
          );
        if (campo) resultados.push(el.value);
        if (el.children.length || !rotulo.test(el.textContent.trim())) continue;
        const vinculado = el.control || el.nextElementSibling || el.parentElement?.nextElementSibling;
        if (vinculado?.getClientRects().length) resultados.push(vinculado.value || vinculado.innerText);
        if (el.parentElement) resultados.push(el.parentElement.innerText.replace(el.innerText, ''));
      }
      return resultados;
    }""")
    chaves = {re.sub(r"\s+", "", texto) for texto in valores_chave if texto}
    chaves = {chave for chave in chaves if CHAVE_NFSE.fullmatch(chave)}
    if len(chaves) == 1:
        return chaves.pop()
    if len(chaves) > 1:
        raise RuntimeError("A tela mostrou mais de uma chave de acesso.")

    nome = re.compile(r"^\s*(?:baixar|download(?: do)?)\s+(?:o\s+)?xml\b", re.I)
    download = pagina.get_by_role("link", name=nome).or_(pagina.get_by_role("button", name=nome))
    with pagina.expect_download(timeout=15000) as evento:
        download.filter(visible=True).click()
    arquivo = evento.value
    try:
        return ler_chave_xml(arquivo.path())
    finally:
        arquivo.delete()


class Lote:
    def __init__(self, pagina, excel, publicar, esperar_retomada, cancelado, logger: logging.Logger,
                 pular=None):
        self.pagina = pagina
        self.registro = Registro(excel)
        self.publicar = publicar
        self.esperar_retomada = esperar_retomada
        self.cancelado = cancelado
        self.logger = logger
        self.linha = None
        self.nome = ""
        self.contagem = {"emitidas": 0, "ignoradas": 0, "erros": 0, "puladas": 0}
        self.pular = pular if pular is not None else Event()
        self.pode_pular = False
        self.linhas_puladas = []
        self.pulos_seguidos = 0
        self.destino = pagina.get_by_text(NOVA_NFSE, exact=True).filter(visible=True).first
        self.emitir = pagina.get_by_role("button", name=re.compile(r"^Emitir NFS-e$", re.I))

    def evento(self, etapa, mensagem, nivel=logging.INFO, **extra):
        self.logger.log(nivel, "linha=%s | %s | %s", self.linha or "-", etapa,
                        mensagem_segura(mensagem, self.nome))
        self.publicar({"etapa": etapa, "mensagem": mensagem_segura(mensagem, self.nome),
                       "linha": self.linha, "nome": self.nome, **self.contagem, **extra})

    def conferir_parada(self):
        if self.cancelado.is_set():
            raise PararLote("Sessão encerrada pelo operador.")
        if self.pagina.is_closed():
            raise PararLote("A aba usada pela Central foi fechada. Abra uma nova sessão na Central.")

    def pausa(self, motivo, *, sozinho=None):
        """Espera o operador.

        sozinho diz o que fazer se ninguém responder em ESPERA_PAUSA_S:
        "pular" (anota o motivo e segue para a próxima linha), "retomar" (tenta de novo),
        "anotar" (quem chamou anota a linha com Erro e segue) ou None (espera sem prazo).
        Devolve True quando o prazo acabou sem resposta.
        """
        # Pular só é oferecido antes do clique em Emitir (self.pode_pular).
        pode_pular = self.pode_pular
        if sozinho == "pular" and not pode_pular:
            sozinho = "retomar"
        if sozinho == "pular" and self.pulos_seguidos >= LIMITE_PULOS_SEGUIDOS:
            sozinho = None
            motivo = (f"{motivo} Já são {self.pulos_seguidos} notas puladas seguidas: "
                      "a Central espera você conferir o portal.")
        self.pular.clear()
        prazo = ESPERA_PAUSA_S if sozinho else None
        self.evento("Pausa", motivo, logging.WARNING, pode_pular=pode_pular, sozinho=sozinho, prazo=prazo)
        if prazo is None:
            self.esperar_retomada()
            respondeu = True
        else:
            respondeu = self.esperar_retomada(prazo)
        self.conferir_parada()
        if self.pular.is_set():
            self.pular.clear()
            if pode_pular:
                raise PularLinha(motivo, "pelo operador")
            return False
        if respondeu:
            return False
        if sozinho == "pular":
            raise PularLinha(motivo, f"sem resposta em {ESPERA_PAUSA_S} s")
        if sozinho == "retomar":
            self.evento("Sem resposta", f"Ninguém respondeu em {ESPERA_PAUSA_S} s. Tentando de novo.")
        return True

    def aviso(self):
        return " ".join(self.pagina.locator(
            ".jconfirm.jconfirm-open .jconfirm-content:visible, [data-valmsg-for]:visible"
        ).all_text_contents())

    def pausa_portal(self):
        self.conferir_parada()
        if "/login" in self.pagina.url.lower() or SESSAO_EXPIRADA.search(self.aviso()):
            return MOTIVO_SESSAO
        if not self.pagina.evaluate("navigator.onLine"):
            return MOTIVO_SEM_INTERNET
        return None

    def passo(self, etapa, acao, *, pronto=None, tela=None):
        # Apenas preenchimentos e navegação de rascunho passam por esta rotina.
        while True:
            for tentativa in range(1, 4):
                inicio = monotonic()
                try:
                    motivo = self.pausa_portal()
                    if motivo:
                        break
                    if pronto is not None and pronto.is_visible():
                        self.evento(etapa, "A tela de destino já está aberta.")
                        return
                    if tela is not None and not tela.is_visible():
                        self.evento(etapa, f"Aguardando a tela esperada na mesma aba ({tentativa}/3).")
                        alvo = tela.filter(visible=True)
                        if pronto is not None:
                            alvo = alvo.or_(pronto.filter(visible=True))
                        try:
                            alvo.first.wait_for(state="visible", timeout=ESPERA_TELA_MS)
                        except TimeoutError:
                            motivo = "A tela esperada não apareceu. Volte a ela na mesma aba antes de retomar."
                            continue
                        self.conferir_parada()
                        if pronto is not None and pronto.is_visible():
                            self.evento(etapa, "Avanço confirmado após a espera.")
                            return
                        if not tela.is_visible():
                            motivo = "A tela esperada ainda não está disponível na mesma aba."
                            continue
                    self.evento(etapa, f"Tentativa {tentativa}/3.")
                    acao()
                    if pronto is not None:
                        pronto.wait_for(state="visible", timeout=ESPERA_TELA_MS)
                    self.evento(etapa, f"Concluído em {monotonic() - inicio:.1f} s.")
                    return
                except (Error, RuntimeError, AssertionError) as erro:
                    self.conferir_parada()
                    if (isinstance(erro, pessoas.CepNaoEncontrado) and self.pode_pular
                            and self.pulos_seguidos < LIMITE_PULOS_SEGUIDOS):
                        raise PularLinha(mensagem_segura(erro, self.nome), "CEP travado") from erro
                    self.evento(etapa, f"Falha na tentativa {tentativa} após "
                                f"{monotonic() - inicio:.1f} s. {mensagem_segura(erro, self.nome)}",
                                logging.WARNING)
                    if any(FALHA_REDE.search(str(causa)) for causa in causas(erro)):
                        motivo = MOTIVO_FALHA_REDE
                        break
                    if pronto is not None and pronto.is_visible():
                        self.evento(etapa, "Avanço confirmado após a espera.")
                        return
                    aviso = self.aviso()
                    interrupcao = self.pausa_portal()
                    if not interrupcao and etapa == "Pessoas" and TOMADOR_REJEITADO.search(aviso):
                        raise ErroDaLinha("O portal rejeitou o documento do tomador.") from erro
                    motivo = interrupcao or mensagem_segura(erro, self.nome)
                    if interrupcao or aviso or not any(isinstance(causa, TimeoutError) for causa in causas(erro)):
                        break
                    if tentativa < 3:
                        self.evento(etapa, f"Nova tentativa automática em {INTERVALO_TENTATIVA_S:g} s.")
                        if self.cancelado.wait(INTERVALO_TENTATIVA_S):
                            self.conferir_parada()
            # Sessão expirada só o operador resolve; queda de rede vale tentar de novo;
            # o resto é problema desta nota: anotar e pular (ou tentar de novo, fora do rascunho).
            if motivo == MOTIVO_SESSAO:
                sozinho = None
            elif motivo in (MOTIVO_SEM_INTERNET, MOTIVO_FALHA_REDE):
                sozinho = "retomar"
            else:
                sozinho = "pular"
            if self.pausa(f"{etapa}: {motivo}", sozinho=sozinho) and etapa == "Nova NFS-e":
                self.recomecar()

    def reconciliar(self):
        """Grava a chave pendente. Devolve False se a emissão ficou incerta e a linha foi marcada com Erro."""
        dados = self.registro.ler_pendente()
        if dados is None:
            return True
        while True:
            try:
                self.registro.reconciliar(dados)
                self.evento("Excel", f"Pendência da linha {dados['linha']} reconciliada.")
                return True
            except EmissaoIncerta as erro:
                if self.pausa(str(erro), sozinho="anotar"):
                    self.marcar_incerta(dados)
                    return False
            except (OSError, RuntimeError) as erro:
                self.pausa(str(erro), sozinho="retomar")

    def marcar_incerta(self, dados):
        # A nota pode ter saído: "Erro..." bloqueia a linha até o operador conferir no portal.
        texto = (f"Erro {agora()}: a emissão ficou sem confirmação. Procure a nota no portal: "
                 "se saiu, ponha a chave na coluna de chave; se não saiu, apague esta célula.")
        while True:
            try:
                celula = self.registro.marcar_incerta(dados, texto)
                break
            except (OSError, RuntimeError, ValueError) as falha:
                self.pausa(f"Não foi possível marcar a emissão incerta no Excel: {falha}", sozinho="retomar")
        self.contagem["erros"] += 1
        self.evento("Excel", f"{celula} marcado: emissão sem confirmação. Confira no portal depois.",
                    logging.ERROR)

    def anotar_pulada(self, dados, pulo):
        texto = mensagem_segura(f"{pulo}", self.nome)
        nota = f"Pulada {agora()} ({pulo.como}): {texto}"
        try:
            celula = self.registro.anotar(dados, nota)
            self.evento("Excel", f"Motivo anotado em {celula}. A linha volta no próximo lote.")
        except (OSError, RuntimeError, ValueError) as erro:
            self.evento("Excel", f"Não foi possível anotar o motivo na planilha: {mensagem_segura(erro)}",
                        logging.WARNING)

    def enviar_nota(self, dados):
        self.conferir_parada()
        expect(self.emitir).to_be_enabled()
        self.registro.conferir_linha(dados)
        self.registro.salvar_pendente(dados)
        self.evento("Emissão", "Tentativa registrada. Enviando um único clique em Emitir NFS-e.")
        try:
            self.emitir.click(timeout=15000)
            expect(self.emitir).not_to_be_visible(timeout=20000)
            expect(self.destino).to_be_visible(timeout=20000)
            chave = capturar_chave(self.pagina)
            dados["chave"] = chave
            self.registro.salvar_pendente(dados)
            self.evento("Emissão", "Portal confirmou a nota e a chave foi capturada.")
        except (Error, AssertionError, RuntimeError, ValueError, OSError, ElementTree.ParseError) as erro:
            self.evento("Emissão", mensagem_segura(erro, self.nome), logging.ERROR)
        if self.reconciliar():
            self.contagem["emitidas"] += 1
            self.pulos_seguidos = 0
            self.evento("Excel", "Chave de acesso conferida na planilha.")
        else:
            self.pulos_seguidos += 1
            self.recomecar()

    def recomecar(self):
        """Descarta o rascunho travado e abre uma DPS nova (equivale a Voltar e Emissão Completa)."""
        try:
            self.pagina.goto(PORTAL + "DPS/Pessoas", wait_until="domcontentloaded", timeout=30000)
        except Error as erro:
            self.evento("Nova NFS-e", f"Não foi possível abrir uma DPS nova direto: {mensagem_segura(erro)}",
                        logging.WARNING)
            try:
                self.pagina.goto(PORTAL, wait_until="domcontentloaded", timeout=30000)
            except Error:
                pass

    def abrir_proxima(self):
        pessoas_aberta = self.pagina.locator(CAMPO_PESSOAS)
        if pessoas_aberta.is_visible():
            return

        def abrir():
            if self.destino.is_visible():
                self.destino.click()
            if not pessoas_aberta.is_visible():
                completa = self.pagina.get_by_text("Emissão Completa", exact=True).filter(visible=True)
                if completa.count() == 1:
                    completa.click()
            expect(pessoas_aberta).to_be_visible()

        self.passo("Nova NFS-e", abrir, pronto=pessoas_aberta)

    def executar(self, *, teste=False, ate_cep=False, aceitar_cnpj=False, linha_unica=None):
        excel = self.registro.excel
        somente_leitura = teste or ate_cep
        with (nullcontext() if somente_leitura else self.registro.exclusivo()):
            intervalo = ler_intervalo(excel, linha=linha_unica, exigir_cep=ate_cep)
            if not somente_leitura:
                pendente = self.registro.ler_pendente() if linha_unica is not None else None
                if pendente is not None and pendente["linha"] != linha_unica:
                    raise RuntimeError(f"Já existe uma emissão pendente na linha {pendente['linha']}.")
                self.reconciliar()
            if not ate_cep:
                descricao = servico.ler_descricao_servico(excel)
            escopo = (f"Execução restrita à linha {linha_unica}." if linha_unica is not None
                      else f"Intervalo da planilha: linhas {intervalo.start} a {intervalo.stop - 1}.")
            self.evento("Lote", escopo)
            for self.linha in intervalo:
                self.conferir_parada()
                self.nome = ""
                self.pode_pular = False

                def ler_pessoas(aba):
                    nome = str(aba[f"B{self.linha}"].value or "")
                    return nome, pessoas.dados_pessoas(aba, self.linha, aceitar_cnpj=aceitar_cnpj,
                                                       com_endereco=True if ate_cep else None)

                try:
                    (self.nome, (data, documento, cep)), dados = self.registro.ler_linha(self.linha, ler_pessoas)
                except ValueError as erro:
                    self.contagem["ignoradas"] += 1
                    self.evento("Excel", str(erro))
                    if ate_cep and linha_unica is not None:
                        raise
                    continue
                if not ate_cep:
                    valor, aliquota = valores.ler_dados_valores(excel, self.linha, aceitar_cnpj=aceitar_cnpj)
                self.evento("Excel", "Linha validada.")
                self.abrir_proxima()
                self.pode_pular = True
                try:
                    tela_pessoas = self.pagina.locator(CAMPO_PESSOAS)
                    tela_servico = self.pagina.locator(servico.CAMPO_DESCRICAO)
                    tela_valores = self.pagina.locator(valores.CAMPO_VALOR)
                    try:
                        self.passo("Pessoas", lambda: pessoas.preencher_pessoas(
                            self.pagina, data, documento, informar=lambda acao: self.evento("Pessoas", acao)
                        ), tela=tela_pessoas)
                    except ErroDaLinha as erro:
                        if somente_leitura:
                            raise RuntimeError(str(erro)) from erro
                        nota = (f"Erro {agora()}: {erro} Corrija o CPF/CNPJ na coluna C "
                                "e apague esta célula para emitir de novo.")
                        self.pode_pular = False
                        while True:
                            try:
                                celula_erro = self.registro.gravar(dados, nota=nota)
                                break
                            except (OSError, RuntimeError) as falha:
                                self.pausa(f"Não foi possível gravar o erro no Excel: {falha}", sozinho="retomar")
                        self.contagem["erros"] += 1
                        self.evento("Excel", f"{celula_erro} marcado com Erro. {erro}", logging.ERROR)
                        if self.pagina.locator(".jconfirm.jconfirm-open").first.is_visible():
                            self.pausa("Feche o aviso do tomador para seguir para a próxima linha.",
                                       sozinho="retomar")
                            if self.pagina.locator(".jconfirm.jconfirm-open").first.is_visible():
                                self.recomecar()
                        continue
                    if cep is not None:
                        self.passo("Endereço do tomador", lambda: pessoas.preencher_cep_tomador(self.pagina, cep),
                                   tela=tela_pessoas)
                    if ate_cep:
                        self.evento("CEP conferido", "CEP preenchido. Confira o endereço do tomador na tela Pessoas.")
                        return
                    self.passo("Avançar de Pessoas", lambda: pessoas.avancar_pessoas(self.pagina),
                               tela=tela_pessoas, pronto=tela_servico)
                    self.passo("Serviço", lambda: servico.preencher_servico(
                        self.pagina, descricao, informar=lambda acao: self.evento("Serviço", acao),
                        ibs_cbs=pessoas.exige_ibs_cbs(data),
                    ),
                               tela=tela_servico)
                    self.passo("Avançar de Serviço", lambda: servico.avancar_servico(self.pagina),
                               tela=tela_servico, pronto=tela_valores)
                    self.passo("Valores", lambda: valores.preencher_valores(
                        self.pagina, valor, aliquota, informar=lambda acao: self.evento("Valores", acao),
                        ibs_cbs=pessoas.exige_ibs_cbs(data),
                    ),
                               tela=tela_valores)
                    self.passo("Avançar de Valores", lambda: valores.avancar_valores(self.pagina),
                               tela=tela_valores, pronto=self.emitir)
                except PularLinha as pulo:
                    self.pode_pular = False
                    self.pulos_seguidos += 1
                    self.contagem["puladas"] += 1
                    self.linhas_puladas.append(self.linha)
                    self.evento("Pulada", f"Linha pulada ({pulo.como}): {pulo} "
                                "A linha fica sem chave e volta no próximo lote.", logging.WARNING)
                    if not somente_leitura:
                        self.anotar_pulada(dados, pulo)
                    self.recomecar()
                    continue
                self.pode_pular = False
                if teste:
                    self.evento("Revisão", "Teste concluído. A tela de revisão está aberta.")
                    return
                if linha_unica is not None:
                    self.evento("Conferir emissão", "Confira a nota no Chrome. Para enviar, clique em Confirmar e emitir na central.")
                    self.esperar_retomada()
                    self.conferir_parada()
                self.enviar_nota(dados)
            if ate_cep:
                raise RuntimeError("Nenhuma linha elegível com CEP. Confira a coluna D da planilha.")
            if self.linhas_puladas:
                self.evento("Lote", "Linhas puladas (sem chave, para tentar de novo): "
                            + ", ".join(map(str, self.linhas_puladas)) + ".", logging.WARNING)
            self.evento("Fim", "Lote concluído.")
