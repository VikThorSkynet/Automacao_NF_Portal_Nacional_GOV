import argparse
import logging
import os
from datetime import datetime, timedelta
from pathlib import Path
from queue import Empty, Queue
from threading import Event, Thread
from tkinter import filedialog, messagebox
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

import customtkinter as ctk
from openpyxl.utils.exceptions import InvalidFileException
from playwright.sync_api import sync_playwright

from lote import Lote, PORTAL, PararLote, aba_pessoas, mensagem_segura
from planilha import ler_intervalo
from registro import Registro


FUNDO = "#10131A"
LATERAL = "#161A23"
PAINEL = "#1B212B"
BORDA = "#30394A"
TEXTO = "#F3F5F7"
SUAVE = "#A7B2C5"
LIMA = "#D1FA69"
VERDE = "#91E6BD"
AZUL = "#9AC8FF"
AMBAR = "#FFCE86"
ROSA = "#FFA6B1"
PAPEL = "#101821"
ETAPAS = ("Pessoas", "Serviço", "Valores", "Revisão")
CORES_ETAPA = {
    "Login": AMBAR, "Pausa": AMBAR, "Interrompido": ROSA, "Encerrado": ROSA,
    "Emissão": LIMA, "Revisão": VERDE, "Fim": VERDE, "Conferir emissão": AMBAR, "Pulada": AMBAR,
    "Sem resposta": AMBAR,
}
# O que a Central faz sozinha quando ninguém responde à pausa (Lote.pausa, parâmetro sozinho).
ACAO_SEM_RESPOSTA = {
    "pular": "anota o motivo na coluna de erro e pula esta nota",
    "retomar": "tenta de novo",
    "anotar": "marca a linha com Erro na planilha e segue para a próxima",
}


def rotulo(pai, texto, tamanho=14, *, cor=TEXTO, peso="normal", mono=False, **opcoes):
    fonte = ("Consolas" if mono else "Segoe UI", tamanho, peso)
    return ctk.CTkLabel(pai, text=texto, font=fonte, text_color=cor, anchor="w", **opcoes)


def cartao(pai, **opcoes):
    return ctk.CTkFrame(pai, fg_color=PAINEL, border_width=1, border_color=BORDA,
                        corner_radius=16, **opcoes)


def botao(pai, texto, comando, *, principal=False, alerta=False, **opcoes):
    return ctk.CTkButton(
        pai, text=texto, command=comando, height=40, corner_radius=10,
        font=("Segoe UI", 14, "bold"), fg_color=LIMA if principal else "#252D3A",
        hover_color="#B6E64C" if principal else "#343F51",
        text_color=FUNDO if principal else ROSA if alerta else TEXTO,
        text_color_disabled="#526529" if principal else "#7D899D", **opcoes,
    )


class Janela:
    def __init__(self, raiz, *, somente_teste=False, somente_cep=False, arquivo=None, linha_unica=None):
        self.raiz = raiz
        self.arquivo = arquivo
        self.somente_cep = somente_cep
        self.somente_teste = somente_teste or somente_cep
        self.linha_unica = linha_unica
        self.intervalo = None
        self.log = None
        self.fila = Queue()
        self.retomar = Event()
        self.cancelar = Event()
        self.pular = Event()
        self.thread = None
        self.fechando = False
        self.em_teste = False
        self.ate_cep = False
        self.em_inspecao = False
        self.cnpj = ctk.BooleanVar(master=raiz, value=False)
        self.linha_atual = None
        self.fase = -1

        raiz.title("Central NFS-e  |  Teste do CEP" if somente_cep else "Central NFS-e  |  Portal Nacional")
        raiz.configure(fg_color=FUNDO)
        raiz.geometry("1130x680")
        raiz.minsize(900, 660)
        raiz.grid_rowconfigure(0, weight=1)
        raiz.grid_columnconfigure(1, weight=1)
        self.montar_lateral()
        self.montar_painel()
        carregou = self.carregar_planilha(exigir_cep=somente_cep)
        raiz.protocol("WM_DELETE_WINDOW", self.fechar)
        raiz.bind("<Control-o>", lambda _evento: self.escolher())
        self.atualizacao = raiz.after(100, self.atualizar)
        if somente_cep and carregou:
            raiz.after_idle(lambda: self.iniciar(True, ate_cep=True))

    def montar_lateral(self):
        lateral = ctk.CTkFrame(self.raiz, fg_color=LATERAL, corner_radius=0)
        lateral.grid(row=0, column=0, sticky="ns")
        lateral.grid_rowconfigure(1, weight=1)
        controles = ctk.CTkFrame(lateral, fg_color="transparent")
        controles.grid(row=0, column=0, sticky="new", padx=20, pady=(24, 0))

        rotulo(controles, "   NF / SE   ", 17, cor=FUNDO, peso="bold", mono=True,
               fg_color=LIMA, corner_radius=7, height=35).pack(anchor="w")
        rotulo(controles, "Central de emissão", 25, peso="bold").pack(anchor="w", pady=(8, 0))
        rotulo(controles, "PORTAL NACIONAL", 12, cor=SUAVE, mono=True).pack(anchor="w")

        rotulo(controles, "01   PLANILHA", 12, cor=LIMA, mono=True).pack(anchor="w", pady=(15, 4))
        arquivo = cartao(controles)
        arquivo.pack(fill="x")
        self.nome_arquivo = rotulo(arquivo, "", 14, peso="bold", width=230, wraplength=230,
                                   justify="left")
        self.nome_arquivo.pack(fill="x", padx=13, pady=(8, 0))
        self.faixa = rotulo(arquivo, "", 12, cor=SUAVE, wraplength=230, justify="left")
        self.faixa.pack(fill="x", padx=13, pady=(0, 8))
        self.botao_excel = botao(controles, "Escolher Excel", self.escolher)
        self.botao_excel.pack(fill="x", pady=(7, 8))
        self.botao_cnpj = ctk.CTkSwitch(
            controles, text="Aceitar CNPJ na coluna C", variable=self.cnpj,
            font=("Segoe UI", 13), text_color=TEXTO, progress_color="#6E9A35",
            fg_color=BORDA, button_color="#DCE5F2", button_hover_color=LIMA,
        )
        self.botao_cnpj.pack(anchor="w")

        rotulo(controles, "02   EXECUÇÃO", 12, cor=LIMA, mono=True).pack(anchor="w", pady=(15, 4))
        if not self.somente_cep:
            self.botao_teste = botao(controles, "Testar até revisão", lambda: self.iniciar(True))
            self.botao_teste.pack(fill="x")
        self.botao_cep = botao(controles, "Testar até o CEP", lambda: self.iniciar(True, ate_cep=True),
                               principal=True)
        self.botao_cep.pack(fill="x", pady=(6, 0))
        if self.somente_teste:
            rotulo(controles, "Somente teste · emissão bloqueada", 12, cor=AMBAR).pack(anchor="w", pady=3)
        else:
            acao = "Emitir lote" if self.linha_unica is None else f"Emitir nota da linha {self.linha_unica}"
            self.botao_emitir = botao(controles, acao, lambda: self.iniciar(False))
            self.botao_emitir.pack(fill="x", pady=(6, 0))

        rotulo(controles, "03   CONTROLE DO PORTAL", 12, cor=LIMA, mono=True).pack(anchor="w", pady=(15, 4))
        self.botao_retomar = botao(controles, "Portal pronto", self.liberar, state="disabled")
        self.botao_retomar.pack(fill="x")
        self.botao_pular = botao(controles, "Pular esta nota", self.pular_nota, state="disabled")
        self.botao_pular.pack(fill="x", pady=(6, 0))
        self.botao_parar = botao(controles, "Encerrar sessão", self.parar, alerta=True, state="disabled")
        self.botao_parar.pack(fill="x", pady=(6, 0))
        rotulo(lateral, "Ctrl + O  ·  Escolher planilha", 11, cor=SUAVE, mono=True).grid(
            row=2, column=0, sticky="sw", padx=21, pady=(4, 12),
        )

    def montar_painel(self):
        painel = ctk.CTkFrame(self.raiz, fg_color="transparent")
        painel.grid(row=0, column=1, sticky="nsew", padx=23, pady=(16, 20))
        painel.grid_columnconfigure(0, weight=1)
        painel.grid_rowconfigure(3, weight=1)

        cabecalho = ctk.CTkFrame(painel, fg_color="transparent")
        cabecalho.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        rotulo(cabecalho, "Visão do lote", 29, peso="bold").pack(side="left")
        rotulo(cabecalho, "ACOMPANHAMENTO", 12, cor=SUAVE, mono=True).pack(side="right")

        situacao = cartao(painel)
        situacao.configure(fg_color="#192820", border_color="#38513D")
        situacao.grid(row=1, column=0, sticky="ew")
        topo = ctk.CTkFrame(situacao, fg_color="transparent")
        topo.pack(fill="x", padx=17, pady=(11, 0))
        self.estado = rotulo(topo, "", 12, cor=LIMA, peso="bold", mono=True)
        self.estado.pack(side="left")
        self.modo = rotulo(topo, "MODO TESTE" if self.somente_teste else "SEM SESSÃO", 12,
                           cor=SUAVE, mono=True)
        self.modo.pack(side="right")
        self.atual = rotulo(situacao, "", 24, peso="bold", wraplength=470, justify="left")
        self.atual.pack(fill="x", padx=17)
        self.detalhe = rotulo(situacao, "", 14, cor="#C1D4C7", wraplength=470, justify="left")
        self.detalhe.pack(fill="x", padx=17, pady=(0, 6))

        trilha = ctk.CTkFrame(situacao, fg_color="transparent")
        trilha.pack(fill="x", padx=17)
        self.passos = []
        for i, etapa in enumerate(ETAPAS):
            trilha.grid_columnconfigure(i, weight=1, uniform="etapa")
            passo = rotulo(trilha, f"  0{i + 1}  {etapa}", 13, fg_color="#25362B", corner_radius=6,
                           cor=SUAVE, height=27)
            passo.grid(row=0, column=i, sticky="ew", padx=(0, 5) if i < len(ETAPAS) - 1 else 0)
            self.passos.append(passo)

        self.barra = ctk.CTkProgressBar(situacao, fg_color="#304236", progress_color=LIMA, height=5)
        self.barra.pack(fill="x", padx=17, pady=(10, 0))
        self.progresso = rotulo(situacao, "", 12, cor="#C1D4C7", mono=True)
        self.progresso.pack(fill="x", padx=17, pady=(0, 6))

        indicadores = ctk.CTkFrame(painel, fg_color="transparent")
        indicadores.grid(row=2, column=0, sticky="ew", pady=10)
        self.contadores = {}
        for i, (nome, cor) in enumerate((("Emitidas", VERDE), ("Ignoradas", AZUL), ("Erros", ROSA))):
            indicadores.grid_columnconfigure(i, weight=1, uniform="indicador")
            indicador = cartao(indicadores)
            indicador.grid(row=0, column=i, sticky="ew", padx=(0, 8) if i < 2 else 0)
            rotulo(indicador, f"●  {nome}", 13, cor=cor, peso="bold").pack(fill="x", padx=13, pady=(5, 0))
            numero = rotulo(indicador, "0", 26, peso="bold", mono=True)
            numero.pack(fill="x", padx=13, pady=(0, 5))
            self.contadores[nome.lower()] = numero

        atividade = cartao(painel)
        atividade.grid(row=3, column=0, sticky="nsew")
        topo_log = ctk.CTkFrame(atividade, fg_color="transparent")
        topo_log.pack(fill="x", padx=13, pady=(7, 6))
        rotulo(topo_log, "Atividade da sessão", 16, peso="bold").pack(side="left")
        self.botao_log = botao(topo_log, "Abrir log completo", self.abrir_log, state="disabled", width=145)
        self.botao_log.configure(height=32)
        self.botao_log.pack(side="right")
        self.eventos = ctk.CTkTextbox(
            atividade, height=76, state="disabled", wrap="word", fg_color=PAPEL, text_color=TEXTO,
            font=("Consolas", 13), corner_radius=9, scrollbar_button_color=BORDA,
            scrollbar_button_hover_color=SUAVE, padx=10, pady=8,
        )
        self.eventos.pack(fill="both", expand=True, padx=9, pady=(0, 9))
        self.eventos.tag_config("hora", foreground=SUAVE)
        for etapa, cor in CORES_ETAPA.items():
            self.eventos.tag_config(etapa, foreground=cor)
        self.registrar_evento("Central", "Os eventos da sessão aparecerão aqui.")
        self.atualizar_progresso()

    def exibir_estado(self, estado, titulo, detalhe, cor=LIMA):
        self.estado.configure(text=f"●  {estado}", text_color=cor)
        self.atual.configure(text=titulo)
        self.detalhe.configure(text=detalhe)

    def escolher(self):
        if self.thread is not None:
            return
        caminho = filedialog.askopenfilename(parent=self.raiz, title="Escolha a planilha da NFS-e",
                                            filetypes=[("Planilhas Excel", "*.xlsx *.xlsm")])
        if caminho:
            self.arquivo = Path(caminho)
            self.em_teste = False
            self.fase = -1
            self.log = None
            self.modo.configure(text="MODO TESTE" if self.somente_teste else "SEM SESSÃO")
            self.botao_log.configure(state="disabled")
            self.limpar_eventos("Central", "Os eventos da próxima sessão aparecerão aqui.")
            self.carregar_planilha()

    def carregar_planilha(self, *, atualizar_painel=True, exigir_cep=False):
        self.intervalo = None
        if self.arquivo is None:
            self.nome_arquivo.configure(text="Nenhum arquivo escolhido")
            self.faixa.configure(text="Planilha .xlsx ou .xlsm")
            self.exibir_estado("PRONTO PARA CONFIGURAR", "Escolha uma planilha",
                               "Confira o intervalo de linhas antes de abrir o portal.")
            self.atualizar_progresso()
            return False
        self.nome_arquivo.configure(text=self.arquivo.name)
        try:
            self.intervalo = ler_intervalo(self.arquivo, linha=self.linha_unica, exigir_cep=exigir_cep)
        except (OSError, ValueError, BadZipFile, InvalidFileException, ParseError) as erro:
            self.faixa.configure(text="Intervalo indisponível", text_color=ROSA)
            self.exibir_estado("VERIFIQUE O EXCEL", "Não foi possível ler a planilha",
                               mensagem_segura(erro), ROSA)
            if atualizar_painel:
                self.atualizar_progresso()
            return False
        intervalo = self.intervalo
        resumo = (f"Linha {self.linha_unica}" if self.linha_unica is not None
                  else f"Linhas {intervalo.start}–{intervalo.stop - 1}  ·  {len(intervalo)} no total")
        self.faixa.configure(text=resumo, text_color=SUAVE)
        if atualizar_painel:
            self.exibir_estado("PLANILHA CARREGADA", "Lote pronto para começar",
                               "Escolha até onde testar no Chrome.")
            self.atualizar_progresso()
        return True

    def iniciar(self, teste, *, ate_cep=False):
        if self.thread is not None or (self.somente_teste and not teste) or (self.somente_cep and not ate_cep):
            return
        if self.arquivo is None:
            self.escolher()
        if self.arquivo is None or not self.carregar_planilha(atualizar_painel=False, exigir_cep=ate_cep):
            return
        if not teste:
            registro = Registro(self.arquivo)
            try:
                pendente = registro.ler_pendente()
                if pendente is not None:
                    registro.conferir_pendente(pendente)
            except (OSError, ValueError, RuntimeError, BadZipFile, InvalidFileException, ParseError) as erro:
                self.exibir_estado("CONFIRA A EMISSÃO ANTERIOR", "A emissão precisa de conferência",
                                   f"{mensagem_segura(erro)} Você já pode usar Testar até o CEP.", AMBAR)
                return
        intervalo = self.intervalo
        escopo = (f"Emitir uma NFS-e para a linha {self.linha_unica}"
                  if self.linha_unica is not None else
                  f"Emitir NFS-e para as linhas elegíveis de {intervalo.start} a {intervalo.stop - 1}")
        if not teste and not messagebox.askyesno(
            "Confirmar emissão",
            f"{escopo} de {self.arquivo.name}?",
            icon="warning", default="no", parent=self.raiz,
        ):
            return
        try:
            pasta = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "AutomacaoNFSe" / "logs"
            pasta.mkdir(parents=True, exist_ok=True)
            log = pasta / f"nfse-{datetime.now():%Y%m%d-%H%M%S-%f}.log"
            handler = logging.FileHandler(log, encoding="utf-8")
        except OSError as erro:
            self.exibir_estado("SESSÃO NÃO INICIADA", "Não foi possível criar o log", mensagem_segura(erro), ROSA)
            return
        self.log = log
        handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s"))
        logger = logging.getLogger(f"nfse.{self.log.stem}")
        logger.setLevel(logging.INFO)
        logger.addHandler(handler)
        logger.propagate = False
        self.retomar.clear()
        self.pular.clear()
        self.puladas = 0
        self.cancelar.clear()
        self.em_teste = teste
        self.ate_cep = ate_cep
        self.em_inspecao = False
        self.linha_atual = None
        self.fase = -1
        self.modo.configure(text="MODO TESTE" if teste else "EMISSÃO REAL")
        self.atualizar_progresso(0, 0, 0)
        self.limpar_eventos("Sessão", "Abrindo o Chrome.")
        self.configurar_controles(ocupado=True)
        self.botao_log.configure(state="normal")
        self.exibir_estado("INICIANDO SESSÃO", "Abrindo o Chrome…", "Aguarde a abertura do Portal Nacional.")
        self.thread = Thread(
            target=self.trabalhar, args=(self.arquivo, teste, self.cnpj.get(), logger, handler),
            kwargs={"ate_cep": ate_cep},
        )
        self.thread.start()

    def configurar_controles(self, *, ocupado):
        estado = "disabled" if ocupado else "normal"
        for controle in (self.botao_excel, self.botao_cnpj, self.botao_cep):
            controle.configure(state=estado)
        if not self.somente_cep:
            self.botao_teste.configure(state=estado)
        if not self.somente_teste:
            self.botao_emitir.configure(state=estado)
        self.botao_retomar.configure(state="disabled", text="Portal pronto")
        self.botao_pular.configure(state="disabled")
        self.botao_parar.configure(state="normal" if ocupado else "disabled")

    def atualizar_progresso(self, emitidas=0, ignoradas=0, erros=0):
        for chave, total in zip(self.contadores, (emitidas, ignoradas, erros)):
            self.contadores[chave].configure(text=str(total))
        for i, passo in enumerate(self.passos):
            passo.configure(
                fg_color=LIMA if i == self.fase else "#314939" if i < self.fase else "#25362B",
                text_color=FUNDO if i == self.fase else VERDE if i < self.fase else SUAVE,
            )
        if self.em_teste:
            if self.ate_cep:
                self.barra.set(0)
                texto = "Teste do CEP na tela Pessoas"
            else:
                self.barra.set((self.fase + 1) / len(ETAPAS))
                texto = "Revisão alcançada · nenhuma nota enviada" if self.fase == 3 else "Teste de revisão · sem envio"
        elif self.intervalo is not None:
            total = len(self.intervalo)
            processadas = emitidas + ignoradas + erros + getattr(self, "puladas", 0)
            self.barra.set(min(processadas / total, 1))
            texto = f"{processadas} de {total} linhas processadas"
            if getattr(self, "puladas", 0):
                texto += f" · {self.puladas} pulada(s)"
        else:
            self.barra.set(0)
            texto = "Intervalo do lote configurado no Excel"
        self.progresso.configure(text=texto)

    def registrar_evento(self, etapa, mensagem, linha=None):
        self.eventos.configure(state="normal")
        prefixo = f"   Linha {linha}  /" if linha else ""
        self.eventos.insert("end", f"{datetime.now():%H:%M:%S}{prefixo}   ", "hora")
        self.eventos.insert("end", etapa, etapa if etapa in CORES_ETAPA else None)
        self.eventos.insert("end", f"  ·  {mensagem}\n")
        self.eventos.see("end")
        self.eventos.configure(state="disabled")

    def limpar_eventos(self, etapa, mensagem):
        self.eventos.configure(state="normal")
        self.eventos.delete("1.0", "end")
        self.eventos.configure(state="disabled")
        self.registrar_evento(etapa, mensagem)

    def mostrar_evento(self, evento):
        etapa, mensagem = evento["etapa"], evento["mensagem"]
        linha, nome = evento.get("linha"), evento.get("nome")
        self.registrar_evento(etapa, mensagem, linha)
        self.botao_pular.configure(
            state="normal" if etapa == "Pausa" and evento.get("pode_pular") and not self.cancelar.is_set()
            else "disabled"
        )
        if "emitidas" in evento:
            if linha != self.linha_atual:
                self.fase = -1
                self.linha_atual = linha
            fase = etapa.removeprefix("Avançar de ")
            if fase in ("Emissão", "Conferir emissão"):
                fase = "Revisão"
            if fase in ETAPAS:
                self.fase = ETAPAS.index(fase)
            self.puladas = evento.get("puladas", 0)
            self.atualizar_progresso(evento["emitidas"], evento["ignoradas"], evento["erros"])
        if self.cancelar.is_set() and etapa not in ("Encerrado", "Interrompido"):
            return
        referencia = f"Linha {linha}" if linha else ""
        if nome:
            referencia = f"{referencia} · {nome}" if referencia else nome
        if etapa == "Login":
            self.botao_retomar.configure(state="normal", text="Portal pronto")
            self.exibir_estado("AÇÃO NO CHROME", "Entre com o certificado", mensagem, AMBAR)
        elif etapa == "Pausa":
            self.botao_retomar.configure(state="normal", text="Retomar")
            dica = " Ou clique em Pular esta nota para seguir para a próxima." if evento.get("pode_pular") else ""
            if evento.get("sozinho") in ACAO_SEM_RESPOSTA and evento.get("prazo"):
                hora = (datetime.now() + timedelta(seconds=evento["prazo"])).strftime("%H:%M:%S")
                dica += f" Sem resposta até {hora}, a Central {ACAO_SEM_RESPOSTA[evento['sozinho']]}."
            self.exibir_estado("LOTE PAUSADO", referencia or "O lote precisa da sua atenção", mensagem + dica, AMBAR)
        elif etapa == "Conferir emissão":
            self.botao_retomar.configure(state="normal", text="Confirmar e emitir")
            self.exibir_estado("CONFIRA A NOTA NO CHROME", referencia, mensagem, AMBAR)
        elif etapa in ("CEP conferido", "Revisão", "Fim"):
            self.em_inspecao = True
            titulo = {"CEP conferido": "Confira o CEP no Chrome", "Revisão": "Revisão aberta no Chrome",
                      "Fim": "Lote concluído"}[etapa]
            if etapa == "CEP conferido":
                self.barra.set(1)
                self.progresso.configure(text="CEP preenchido · tela Pessoas")
            self.exibir_estado("PRONTO PARA CONFERIR", titulo,
                               f"{mensagem} Use Encerrar sessão quando terminar.", VERDE)
        elif etapa in ("Encerrado", "Interrompido"):
            self.em_inspecao = False
            self.exibir_estado("SESSÃO ENCERRADA", etapa, mensagem, CORES_ETAPA[etapa])
        else:
            if self.botao_retomar.cget("text") == "Retomar":
                # A pausa terminou sozinha (prazo sem resposta): Retomar não vale mais.
                self.botao_retomar.configure(state="disabled")
            self.exibir_estado(f"EM ANDAMENTO  /  {etapa.upper()}", referencia or "Preparando o lote", mensagem)

    def aguardar(self, prazo=None):
        """Espera Retomar/Pular. Com prazo (s), devolve False se ninguém respondeu a tempo."""
        respondeu = self.retomar.wait(prazo)
        self.retomar.clear()
        if self.cancelar.is_set():
            raise PararLote("Lote encerrado pelo operador.")
        return respondeu

    def trabalhar(self, arquivo, teste, cnpj, logger, handler, *, ate_cep=False):
        try:
            with sync_playwright() as playwright:
                navegador = playwright.chromium.launch(channel="chrome", headless=False)
                contexto = navegador.new_context()
                contexto.set_default_timeout(7000)
                pagina = contexto.new_page()
                pagina.goto(PORTAL, wait_until="domcontentloaded", timeout=30000)
                lote = Lote(pagina, arquivo, self.fila.put, self.aguardar, self.cancelar, logger, pular=self.pular)
                lote.evento("Login", "Abra Emissão Completa no Chrome aberto pela Central e clique em Portal pronto.")
                self.aguardar()
                if ate_cep:
                    while (pessoas_aberta := aba_pessoas(contexto, pagina)) is None:
                        if not contexto.pages or not navegador.is_connected():
                            raise PararLote("O Chrome do teste foi fechado. Clique em Testar até o CEP para reabrir.")
                        lote.evento("Login", "Abra uma única tela Pessoas da Emissão Completa no Chrome do teste "
                                     "e clique em Portal pronto.")
                        self.aguardar()
                    lote = Lote(pessoas_aberta, arquivo, self.fila.put, self.aguardar, self.cancelar, logger,
                                pular=self.pular)
                lote.executar(teste=teste, ate_cep=ate_cep, aceitar_cnpj=cnpj, linha_unica=self.linha_unica)
                # Mantém a última tela aberta para inspeção até o operador encerrar.
                self.cancelar.wait()
        except PararLote as erro:
            logger.info("%s", erro)
            self.fila.put({"etapa": "Encerrado", "mensagem": str(erro)})
        except Exception as erro:
            mensagem = mensagem_segura(erro)
            logger.error("Lote interrompido | %s | %s", type(erro).__name__, mensagem)
            self.fila.put({"etapa": "Interrompido", "mensagem": mensagem})
        finally:
            logger.removeHandler(handler)
            handler.close()
            self.fila.put(None)

    def atualizar(self):
        self.atualizacao = None
        while True:
            try:
                evento = self.fila.get_nowait()
            except Empty:
                break
            if evento is not None:
                self.mostrar_evento(evento)
                continue
            self.thread = None
            if self.fechando:
                self.raiz.destroy()
                return
            if self.em_inspecao:
                self.estado.configure(text="●  SESSÃO ENCERRADA", text_color=VERDE)
                self.detalhe.configure(text="O Chrome foi fechado. O log completo continua disponível.")
            self.configurar_controles(ocupado=False)
        self.atualizacao = self.raiz.after(100, self.atualizar)

    def abrir_log(self):
        if self.log is not None:
            try:
                os.startfile(self.log)
            except OSError as erro:
                messagebox.showerror("Não foi possível abrir o log", mensagem_segura(erro), parent=self.raiz)

    def liberar(self):
        self.botao_retomar.configure(state="disabled")
        self.botao_pular.configure(state="disabled")
        self.retomar.set()

    def pular_nota(self):
        # Só habilitado em pausa antes do clique em Emitir: descarta o rascunho e segue.
        self.pular.set()
        self.liberar()

    def parar(self):
        self.botao_parar.configure(state="disabled")
        self.cancelar.set()
        self.liberar()
        if not self.em_inspecao:
            self.exibir_estado("ENCERRANDO SESSÃO", "Aguarde o encerramento",
                               "O lote vai parar assim que a operação atual terminar.", AMBAR)

    def fechar(self):
        if self.thread is None:
            if self.atualizacao is not None:
                self.raiz.after_cancel(self.atualizacao)
            self.raiz.destroy()
        else:
            self.fechando = True
            self.parar()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--somente-teste", action="store_true")
    parser.add_argument("--teste-cep", action="store_true", help="Abre só o teste até o CEP, sem opção de emitir.")
    parser.add_argument("--planilha", type=Path)
    parser.add_argument("--linha", type=int, help="Restringe a execução a uma linha do intervalo da planilha.")
    args = parser.parse_args()
    ctk.set_appearance_mode("dark")
    raiz = ctk.CTk()
    Janela(raiz, somente_teste=args.somente_teste, somente_cep=args.teste_cep,
           arquivo=args.planilha, linha_unica=args.linha)
    raiz.mainloop()
