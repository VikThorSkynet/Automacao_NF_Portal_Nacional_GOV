import logging
import sys
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
from unittest.mock import patch

from openpyxl import Workbook, load_workbook
from playwright.sync_api import Error, TimeoutError, sync_playwright

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "Novo programa de NF"))
import lote


CHAVE = "0123456789" * 5
PESSOAS = '<input id="DataCompetencia">'
SERVICO = '<textarea id="ServicoPrestado_Descricao"></textarea>'
VALORES = '<input id="Valores_ValorServico">'
RESULTADO = (
    f'<dl class="dl-horizontal"><dt>Chave de Acesso:</dt><dd>{CHAVE}</dd></dl>'
    '<span hidden>Nova NFS-e</span>'
    '<a id="btnNovaNFSe" href="#" onclick="document.body.innerHTML=\'<input id=DataCompetencia>\'; return false;">'
    '<i class="fa fa-file-text"></i><span>Nova NFS-e</span></a>'
)


class TesteLote(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.playwright = sync_playwright().start()
        cls.chrome = cls.playwright.chromium.launch(channel="chrome", headless=True)

    @classmethod
    def tearDownClass(cls):
        cls.chrome.close()
        cls.playwright.stop()

    def setUp(self):
        self.pasta = TemporaryDirectory()
        self.addCleanup(self.pasta.cleanup)
        self.excel = Path(self.pasta.name) / "teste.xlsx"
        workbook = Workbook()
        aba = workbook.active
        aba["G2"] = "Descrição de teste"
        aba["G4"] = 4.16
        aba["G7"] = date(2026, 11, 10)
        aba["G10"] = 2
        aba["G13"] = 4
        for linha in range(2, 6):
            aba[f"B{linha}"] = f"Tomador {linha}"
            aba[f"C{linha}"] = f"0123456789{linha}"
            aba[f"D{linha}"] = 100 + linha
        aba["E3"] = "Nota existente"
        workbook.save(self.excel)
        workbook.close()
        self.pagina = self.chrome.new_page()
        self.addCleanup(self.pagina.close)
        self.pagina.set_content(PESSOAS)
        self.eventos = []
        self.logger = logging.getLogger("teste-lote")
        self.logger.addHandler(logging.NullHandler())

    def criar_lote(self, retomar):
        return lote.Lote(self.pagina, self.excel, self.eventos.append, retomar, Event(), self.logger)

    def criar_tela_emissao(self, pagina):
        pagina.set_content('<button id="enviar">Emitir NFS-e</button>')
        pagina.evaluate(
            """html => document.querySelector('#enviar').onclick = () => {
              window.envios = (window.envios || 0) + 1;
              document.body.innerHTML = html;
            }""", RESULTADO
        )

    def parar(self, prazo=None):
        raise lote.PararLote("Parada solicitada no teste.")

    def sem_resposta(self, prazo=None):
        # Operador ausente: pausas com prazo expiram; pausas sem prazo encerram o teste.
        if prazo is None:
            raise lote.PararLote("Pausa sem prazo no teste.")
        return False

    def emitir_com(self, operacao, preencher_pessoas, **extras):
        with (
            patch.object(lote.pessoas, "preencher_pessoas", side_effect=preencher_pessoas),
            patch.object(lote.pessoas, "avancar_pessoas", side_effect=lambda p: p.set_content(SERVICO)),
            patch.object(lote.servico, "preencher_servico"),
            patch.object(lote.servico, "avancar_servico", side_effect=lambda p: p.set_content(VALORES)),
            patch.object(lote.valores, "preencher_valores"),
            patch.object(lote.valores, "avancar_valores", side_effect=self.criar_tela_emissao),
            patch.object(operacao, "recomecar", side_effect=lambda: self.pagina.set_content(PESSOAS)),
        ):
            for alvo, nome, valor in extras.get("patches", ()):
                patch.object(alvo, nome, valor).start()
            try:
                operacao.executar()
            finally:
                patch.stopall()

    def celulas(self, *coordenadas):
        workbook = load_workbook(self.excel)
        try:
            return [workbook.active[c].value for c in coordenadas]
        finally:
            workbook.close()

    def test_teste_cep_encontra_pessoas_em_outra_aba_do_mesmo_chrome(self):
        contexto = self.chrome.new_context()
        self.addCleanup(contexto.close)
        contexto.route("**/*", lambda rota: rota.fulfill(
            content_type="text/html", body=PESSOAS if rota.request.url.endswith("/Pessoas") else "<h1>Login</h1>"
        ))
        login = contexto.new_page()
        login.goto(lote.PORTAL + "Login")
        outro_site = contexto.new_page()
        outro_site.goto("https://exemplo.invalid/Pessoas")
        self.assertIsNone(lote.aba_pessoas(contexto, login))

        nova_aba = contexto.new_page()
        nova_aba.goto(lote.PORTAL + "DPS/Pessoas")
        self.assertIs(lote.aba_pessoas(contexto, login), nova_aba)
        login.close()
        self.assertIs(lote.aba_pessoas(contexto, login), nova_aba)

    def test_cep_da_planilha_abre_endereco_do_tomador_e_para_em_pessoas(self):
        workbook = load_workbook(self.excel)
        aba = workbook.active
        aba.insert_cols(4)
        aba["D1"] = "CEP"
        aba["D2"] = 1234567
        workbook.save(self.excel)
        workbook.close()
        self.pagina.set_content("""
            <input id="DataCompetencia" value="10/11/2026" oninput="window.dataAlterada = true">
            <button id="btnMaisInfoEmitente">Exibir detalhes do emitente</button>
            <input id="Tomador_Inscricao">
            <button id="btn_Tomador_Inscricao_pesquisar"
                onclick="document.querySelector('#Tomador_Nome').value = 'Tomador teste'">
                Pesquisar
            </button>
            <input id="Tomador_Nome">
            <input id="Prestador_EnderecoNacional_CEP" value="33230190">
            <div id="pnlTomadorInformarEnderecoCheck"><label>
                <input id="informarEndereco" type="checkbox" hidden
                    onchange="document.querySelector('#endereco').hidden = !this.checked">
                <span>✔</span><span>Informar endereço</span>
            </label></div>
            <div id="endereco" hidden>
                <input id="Tomador_EnderecoNacional_CEP"
                    onblur="document.querySelector('#Tomador_EnderecoNacional_Logradouro').value = 'Rua Teste'">
                <input id="Tomador_EnderecoNacional_Logradouro">
                <input id="Tomador_EnderecoNacional_Numero">
            </div>
            <button id="btnAvancar" onclick="window.avancou = true">Avançar</button>
        """)
        operacao = self.criar_lote(self.parar)
        operacao.registro.salvar_pendente({"linha": 2})
        with (
            patch.object(lote.pessoas, "marcar_opcao"),
            patch.object(lote.pessoas, "selecionar_regime_simples"),
            patch.object(lote.pessoas, "preencher_cep_emitente"),
        ):
            operacao.executar(ate_cep=True)

        self.assertTrue(self.pagina.locator("#informarEndereco").is_checked())
        self.assertIsNone(self.pagina.evaluate("window.dataAlterada"))
        self.assertEqual(self.pagina.locator("#Tomador_EnderecoNacional_CEP").input_value(), "01234567")
        self.assertEqual(self.pagina.locator("#Tomador_EnderecoNacional_Numero").input_value(), "S/N")
        self.assertEqual(self.pagina.locator("#Prestador_EnderecoNacional_CEP").input_value(), "33230190")
        self.assertIsNone(self.pagina.evaluate("window.avancou"))
        self.assertEqual(self.eventos[-1]["etapa"], "CEP conferido")
        self.assertEqual(operacao.registro.ler_pendente(), {"linha": 2})
        self.assertFalse(operacao.registro.trava.exists())

    def test_lote_grava_e_f_e_passa_para_outra_nota_na_mesma_aba(self):
        def preencher_pessoas(pagina, data, documento, **kwargs):
            if documento.endswith("4"):
                pagina.set_content(PESSOAS + '<span data-valmsg-for="Tomador">CPF inválido</span>')
                raise TimeoutError("Pesquisa recusada.")

        operacao = self.criar_lote(self.parar)
        with (
            patch.object(lote.pessoas, "preencher_pessoas", side_effect=preencher_pessoas),
            patch.object(lote.pessoas, "avancar_pessoas", side_effect=lambda p: p.set_content(SERVICO)),
            patch.object(lote.servico, "preencher_servico"),
            patch.object(lote.servico, "avancar_servico", side_effect=lambda p: p.set_content(VALORES)),
            patch.object(lote.valores, "preencher_valores") as preencher_valores,
            patch.object(lote.valores, "avancar_valores", side_effect=self.criar_tela_emissao),
        ):
            operacao.executar()
        # G7 em 2026: IBS/CBS ainda não são obrigatórios no Simples Nacional.
        self.assertEqual([c.kwargs["ibs_cbs"] for c in preencher_valores.call_args_list], [False, False])

        workbook = load_workbook(self.excel)
        try:
            aba = workbook.active
            for celula in ("E2", "E5"):
                self.assertEqual(aba[celula].value, CHAVE)
                self.assertTrue(aba[celula].quotePrefix)
                self.assertEqual(aba[celula].data_type, "s")
            self.assertEqual(aba["E3"].value, "Nota existente")
            self.assertTrue(aba["F4"].value.startswith("Erro "))
            self.assertIn("rejeitou o documento do tomador", aba["F4"].value)
        finally:
            workbook.close()
        self.assertEqual(operacao.contagem, {"emitidas": 2, "ignoradas": 1, "erros": 1, "puladas": 0})
        self.assertEqual(len(self.pagina.context.pages), 1)
        self.assertEqual(self.pagina.evaluate("window.envios"), 2)

    def test_cep_travado_pula_a_linha_recomeca_e_emite_as_seguintes(self):
        def preencher_pessoas(pagina, data, documento, **kwargs):
            if documento.endswith("2"):
                raise lote.pessoas.CepNaoEncontrado("A busca do CEP 33230-080 do tomador ficou travada no portal.")

        operacao = self.criar_lote(self.parar)
        recomecos = []
        with (
            patch.object(lote.pessoas, "preencher_pessoas", side_effect=preencher_pessoas),
            patch.object(lote.pessoas, "avancar_pessoas", side_effect=lambda p: p.set_content(SERVICO)),
            patch.object(lote.servico, "preencher_servico"),
            patch.object(lote.servico, "avancar_servico", side_effect=lambda p: p.set_content(VALORES)),
            patch.object(lote.valores, "preencher_valores"),
            patch.object(lote.valores, "avancar_valores", side_effect=self.criar_tela_emissao),
            patch.object(operacao, "recomecar", side_effect=lambda: (recomecos.append(1),
                                                                      self.pagina.set_content(PESSOAS))),
        ):
            operacao.executar()

        workbook = load_workbook(self.excel)
        try:
            aba = workbook.active
            self.assertIsNone(aba["E2"].value)
            self.assertRegex(aba["F2"].value, r"^Pulada \d\d/\d\d \d\d:\d\d \(CEP travado\): A busca do CEP")
            for celula in ("E4", "E5"):
                self.assertEqual(aba[celula].value, CHAVE)
        finally:
            workbook.close()
        self.assertEqual(operacao.linhas_puladas, [2])
        self.assertEqual(operacao.contagem["puladas"], 1)
        self.assertEqual(operacao.contagem["emitidas"], 2)
        self.assertEqual(len(recomecos), 1)
        self.assertIn("Pulada", [e["etapa"] for e in self.eventos])

    def test_botao_pular_so_vale_antes_de_emitir(self):
        pular = Event()
        operacao = lote.Lote(self.pagina, self.excel, self.eventos.append, lambda prazo=None: pular.set(),
                             Event(), self.logger, pular=pular)
        operacao.pode_pular = True
        with self.assertRaises(lote.PularLinha):
            operacao.pausa("CEP demorando.")
        self.assertTrue(self.eventos[-1]["pode_pular"])
        self.assertFalse(pular.is_set())

        operacao.pode_pular = False  # depois do clique em Emitir
        operacao.pausa("Feche a planilha no Excel.")
        self.assertFalse(self.eventos[-1]["pode_pular"])
        self.assertFalse(pular.is_set())

    def test_pausa_sem_resposta_anota_o_erro_pula_e_a_linha_volta_no_proximo_lote(self):
        def preencher_pessoas(pagina, data, documento, **kwargs):
            if documento.endswith("2"):
                raise RuntimeError("O portal não confirmou o regime federal e municipal do Simples Nacional.")

        operacao = self.criar_lote(self.sem_resposta)
        self.emitir_com(operacao, preencher_pessoas)
        e2, f2, e4, e5 = self.celulas("E2", "F2", "E4", "E5")
        self.assertEqual((e2, e4, e5), (None, CHAVE, CHAVE))
        self.assertRegex(f2, r"^Pulada .* \(sem resposta em 60 s\): Pessoas: O portal não confirmou o regime")
        self.assertEqual(operacao.contagem, {"emitidas": 2, "ignoradas": 1, "erros": 0, "puladas": 1})
        pausa = next(e for e in self.eventos if e["etapa"] == "Pausa")
        self.assertEqual((pausa["sozinho"], pausa["prazo"]), ("pular", lote.ESPERA_PAUSA_S))

        # Próximo lote: a anotação não bloqueia; ao emitir, a chave entra e a anotação some.
        self.pagina.set_content(PESSOAS)
        self.emitir_com(self.criar_lote(self.parar), lambda *a, **k: None)
        self.assertEqual(self.celulas("E2", "F2"), [CHAVE, None])

    def test_competencia_sem_ibs_cbs_emite_sem_endereco_mesmo_com_cep_ruim(self):
        workbook = load_workbook(self.excel)
        aba = workbook.active
        aba.insert_cols(4)
        aba["D1"], aba["D2"], aba["D4"] = "CEP", "33.230-080", "33.400-000"
        workbook.save(self.excel)
        workbook.close()
        operacao = self.criar_lote(self.parar)
        with patch.object(lote.pessoas, "preencher_cep_tomador") as cep_tomador:
            self.emitir_com(operacao, lambda *a, **k: None)
        cep_tomador.assert_not_called()
        self.assertEqual(self.celulas("F2", "F4", "F5"), [CHAVE, CHAVE, CHAVE])
        self.assertEqual(operacao.contagem["emitidas"], 3)

        # A partir de 2027 (IBS/CBS Sim) o endereço volta a ser preenchido pelo CEP da coluna D.
        self.assertTrue(lote.pessoas.informa_endereco("01/01/2027"))
        self.assertFalse(lote.pessoas.informa_endereco("31/12/2026"))

    def test_muitas_notas_puladas_seguidas_param_para_o_operador(self):
        def preencher_pessoas(pagina, data, documento, **kwargs):
            raise RuntimeError("Falha geral do portal.")

        operacao = self.criar_lote(self.sem_resposta)
        with self.assertRaises(lote.PararLote):
            self.emitir_com(operacao, preencher_pessoas, patches=[(lote, "LIMITE_PULOS_SEGUIDOS", 1)])
        self.assertEqual(operacao.linhas_puladas, [2])
        self.assertIsNone(self.eventos[-1]["sozinho"])
        self.assertIn("puladas seguidas", self.eventos[-1]["mensagem"])
        self.assertIsNone(self.celulas("F4")[0])

    def test_emissao_incerta_sem_resposta_marca_erro_e_segue(self):
        capturas = iter([ValueError("Resposta incerta."), CHAVE, CHAVE])

        def capturar(pagina):
            resultado = next(capturas)
            if isinstance(resultado, Exception):
                raise resultado
            return resultado

        operacao = self.criar_lote(self.sem_resposta)
        self.emitir_com(operacao, lambda *a, **k: None, patches=[(lote, "capturar_chave", capturar)])
        e2, f2, e4, e5 = self.celulas("E2", "F2", "E4", "E5")
        self.assertIsNone(e2)
        self.assertRegex(f2, r"^Erro .*sem confirmação")
        self.assertEqual((e4, e5), (CHAVE, CHAVE))
        self.assertIsNone(operacao.registro.ler_pendente())
        self.assertEqual(operacao.contagem["erros"], 1)
        # Com "Erro" a linha fica bloqueada até o operador conferir no portal.
        self.pagina.set_content(PESSOAS)
        self.emitir_com(self.criar_lote(self.parar), lambda *a, **k: None)
        self.assertIsNone(self.celulas("E2")[0])

    def test_resposta_incerta_bloqueia_novo_envio_ate_conferencia(self):
        self.criar_tela_emissao(self.pagina)
        operacao = self.criar_lote(self.parar)
        operacao.linha = 2
        _, dados = operacao.registro.ler_linha(2, lambda aba: None)
        with patch.object(lote, "capturar_chave", side_effect=ValueError("Resposta incerta.")):
            with self.assertRaises(lote.PararLote):
                operacao.enviar_nota(dados)
        self.assertIsNotNone(operacao.registro.ler_pendente())
        with self.assertRaises(lote.PararLote):
            self.criar_lote(self.parar).executar()
        self.assertEqual(self.pagina.evaluate("window.envios"), 1)
        workbook = load_workbook(self.excel)
        try:
            self.assertIsNone(workbook.active["E2"].value)
            self.assertIsNone(workbook.active["F2"].value)
        finally:
            workbook.close()

    def test_revisao_funciona_com_emissao_pendente_sem_escrever_no_excel(self):
        operacao = self.criar_lote(self.parar)
        _, dados = operacao.registro.ler_linha(2, lambda _: None)
        operacao.registro.salvar_pendente(dados)
        excel_original = self.excel.read_bytes()
        with (
            patch.object(lote.pessoas, "preencher_pessoas"),
            patch.object(lote.pessoas, "avancar_pessoas", side_effect=lambda p: p.set_content(SERVICO)),
            patch.object(lote.servico, "preencher_servico"),
            patch.object(lote.servico, "avancar_servico", side_effect=lambda p: p.set_content(VALORES)),
            patch.object(lote.valores, "preencher_valores"),
            patch.object(lote.valores, "avancar_valores", side_effect=self.criar_tela_emissao),
        ):
            operacao.executar(teste=True, linha_unica=2)

        self.assertEqual(self.eventos[-1]["etapa"], "Revisão")
        self.assertIsNone(self.pagina.evaluate("window.envios"))
        self.assertEqual(self.excel.read_bytes(), excel_original)
        self.assertEqual(operacao.registro.ler_pendente(), dados)
        self.assertFalse(operacao.registro.trava.exists())

    def test_linha_unica_aguarda_confirmacao_e_nao_emite_outra_nota(self):
        confirmacoes = []

        def confirmar():
            self.assertTrue(self.pagina.get_by_role("button", name="Emitir NFS-e").is_visible())
            self.assertIsNone(self.pagina.evaluate("window.envios"))
            confirmacoes.append(True)

        operacao = self.criar_lote(confirmar)
        with (
            patch.object(lote.pessoas, "preencher_pessoas"),
            patch.object(lote.pessoas, "avancar_pessoas", side_effect=lambda p: p.set_content(SERVICO)),
            patch.object(lote.servico, "preencher_servico"),
            patch.object(lote.servico, "avancar_servico", side_effect=lambda p: p.set_content(VALORES)),
            patch.object(lote.valores, "preencher_valores"),
            patch.object(lote.valores, "avancar_valores", side_effect=self.criar_tela_emissao),
        ):
            operacao.executar(linha_unica=2)

        self.assertEqual(confirmacoes, [True])
        self.assertEqual(self.pagina.evaluate("window.envios"), 1)
        self.assertEqual(operacao.contagem, {"emitidas": 1, "ignoradas": 0, "erros": 0, "puladas": 0})
        workbook = load_workbook(self.excel)
        try:
            self.assertEqual(workbook.active["E2"].value, CHAVE)
            self.assertIsNone(workbook.active["E5"].value)
            self.assertEqual(workbook.active["G13"].value, 4)
        finally:
            workbook.close()

    def test_timeout_repete_acao_segura_e_erro_de_rede_pausa(self):
        operacao = self.criar_lote(self.parar)
        tentativas = iter([TimeoutError("Espera excedida."), None])

        def acao():
            erro = next(tentativas)
            if erro:
                raise erro

        with patch.object(lote, "INTERVALO_TENTATIVA_S", 0):
            operacao.passo("Serviço", acao)
        self.assertTrue(any("Tentativa 2" in e["mensagem"] for e in self.eventos))
        with self.assertRaises(lote.PararLote):
            operacao.passo("Serviço", lambda: self.falhar_rede())
        self.assertIn("Falha de conexão", self.eventos[-1]["mensagem"])

    def test_avanco_de_pessoas_aguarda_o_formulario_de_servico_visivel(self):
        self.pagina.set_content(
            PESSOAS + """
            <button id="btnAvancar" onclick="
              document.body.innerHTML = '<select id=ServicoPrestado_CodigoTributacaoNacional></select>'
                + '<textarea id=ServicoPrestado_Descricao hidden></textarea>';
              setTimeout(() => document.querySelector('textarea').hidden = false, 300);
            ">Avançar</button>
            """
        )
        lote.pessoas.avancar_pessoas(self.pagina)
        self.assertTrue(self.pagina.locator(lote.servico.CAMPO_DESCRICAO).is_visible())

    def test_servico_reverifica_tela_sem_pausar_quando_formulario_demora(self):
        self.pagina.set_content(
            '<textarea id="ServicoPrestado_Descricao" hidden></textarea>'
            '<script>setTimeout(() => document.querySelector("textarea").hidden = false, 350)</script>'
        )
        operacao = self.criar_lote(self.parar)
        tela = self.pagina.locator(lote.servico.CAMPO_DESCRICAO)
        with patch.object(lote, "ESPERA_TELA_MS", 200):
            operacao.passo("Serviço", lambda: tela.fill("Descrição"), tela=tela)

        self.assertEqual(tela.input_value(), "Descrição")
        self.assertTrue(any("Aguardando a tela" in e["mensagem"] for e in self.eventos))
        self.assertFalse(any(e["etapa"] == "Pausa" for e in self.eventos))

    def test_avanco_nao_repete_clique_quando_destino_aparece_apos_timeout(self):
        self.pagina.set_content(PESSOAS + '<textarea id="ServicoPrestado_Descricao" hidden></textarea>')
        operacao = self.criar_lote(self.parar)
        tela = self.pagina.locator(lote.CAMPO_PESSOAS)
        destino = self.pagina.locator(lote.servico.CAMPO_DESCRICAO)
        envios = []

        def avancar():
            envios.append(True)
            self.pagina.evaluate("() => {setTimeout(() => document.querySelector('textarea').hidden = false, 100);}")
            raise TimeoutError("Resposta do avanço ainda não chegou.")

        with patch.object(lote, "INTERVALO_TENTATIVA_S", 0.25):
            operacao.passo("Avançar de Pessoas", avancar, tela=tela, pronto=destino)

        self.assertEqual(len(envios), 1)
        self.assertTrue(destino.is_visible())

    def preparar_lista_dependente(self, seletor, origem, codigo, *, prefixo_visual=""):
        self.pagina.evaluate(
            """({seletor, origem, codigo, prefixoVisual}) => {
              const campo = document.querySelector(seletor);
              const menu = campo.nextElementSibling.querySelector('.chosen-single');
              campo.disabled = true;
              window.jQuery = (el) => ({trigger: (evento) => {
                if (evento === 'chosen:updated') menu.textContent = prefixoVisual + el.selectedOptions[0].text;
              }});
              window.selecoesDependentes = 0;
              campo.addEventListener('change', () => window.selecoesDependentes++);
              document.querySelector(origem).addEventListener('change', () => {
                setTimeout(() => {
                  campo.add(new Option(codigo + ' - opção correta', codigo));
                  campo.disabled = false;
                }, 250);
              }, {once: true});
            }""",
            {"seletor": seletor, "origem": origem, "codigo": codigo, "prefixoVisual": prefixo_visual},
        )

    def conferir_lista_dependente(self, seletor, codigo, *, prefixo_visual=""):
        self.assertEqual(self.pagina.locator(seletor).input_value(), codigo)
        menu = self.pagina.locator(f"{seletor} + .chosen-container .chosen-single")
        self.assertEqual(menu.inner_text(), f"{prefixo_visual}{codigo} - opção correta")
        self.assertEqual(self.pagina.evaluate("window.selecoesDependentes"), 1)

    def test_servico_aguarda_indicador_carregado_apos_nbs(self):
        self.pagina.set_content(
            """
            <select id="LocalPrestacao_CodigoMunicipioPrestacao"><option>Lagoa Santa/MG</option></select>
            <select id="ServicoPrestado_CodigoTributacaoNacional"><option>08.02.01 - Instrução</option></select>
            <label><input type="radio" name="ServicoPrestado.HaExportacaoImunidadeNaoIncidencia">Não</label>
            <select id="ServicoPrestado_CodigoNBS">
              <option>Selecione</option><option>122051300 - Educação</option>
            </select>
            <select id="ServicoPrestado_CodigoIndOp" hidden><option>Selecione</option></select>
            <div class="chosen-container"><button class="chosen-single">Selecione</button></div>
            <textarea id="ServicoPrestado_Descricao"></textarea>
            """
        )
        seletor = "#ServicoPrestado_CodigoIndOp"
        self.preparar_lista_dependente(seletor, "#ServicoPrestado_CodigoNBS", "100301")
        lote.servico.preencher_servico(self.pagina, "Descrição de teste")
        self.conferir_lista_dependente(seletor, "100301")

    def test_servico_sem_ibs_cbs_nao_mexe_no_indicador_desativado(self):
        self.pagina.set_content(
            """
            <select id="LocalPrestacao_CodigoMunicipioPrestacao"><option>Lagoa Santa/MG</option></select>
            <select id="ServicoPrestado_CodigoTributacaoNacional"><option>08.02.01 - Instrução</option></select>
            <label><input type="radio" name="ServicoPrestado.HaExportacaoImunidadeNaoIncidencia">Não</label>
            <select id="ServicoPrestado_CodigoNBS"><option>Selecione</option><option>122051300 - Educação</option></select>
            <select id="ServicoPrestado_CodigoIndOp" disabled><option></option></select>
            <div class="chosen-container chosen-disabled"><button class="chosen-single" disabled></button></div>
            <textarea id="ServicoPrestado_Descricao"></textarea>
            """
        )
        self.pagina.set_default_timeout(3000)
        lote.servico.preencher_servico(self.pagina, "Descrição de teste", ibs_cbs=False)
        self.assertEqual(self.pagina.locator("#ServicoPrestado_Descricao").input_value(), "Descrição de teste")
        self.assertEqual(self.pagina.locator("#ServicoPrestado_CodigoIndOp").input_value(), "")

    def test_municipio_tenta_de_novo_quando_portal_ignora_o_clique(self):
        # Select2 simulado: lista carregada enquanto se digita e primeiro clique perdido.
        self.pagina.set_content(r"""
            <select id="LocalPrestacao_CodigoMunicipioPrestacao"><option value="">Selecione</option></select>
            <span class="select2"><span role="combobox" aria-expanded="false"
                onclick="abrir()">Selecione</span></span>
            <div id="drop"></div>
            <script>
              window.cliques = 0;
              function abrir() {
                document.querySelector('[role=combobox]').setAttribute('aria-expanded', 'true');
                document.querySelector('#drop').innerHTML = `<span class="select2-container--open">
                  <input class="select2-search__field" oninput="buscar(this.value)">
                  <ul id="res"></ul></span>`;
              }
              function buscar(v) {
                const res = document.querySelector('#res');
                res.innerHTML = '<li class="select2-results__option loading-results">Buscando...</li>';
                setTimeout(() => {
                  if (!'Lagoa Santa/MG'.startsWith(v)) { res.innerHTML = ''; return; }
                  res.innerHTML = '<li class="select2-results__option" onclick="escolher()">Lagoa Santa/MG</li>';
                }, 150);
              }
              function escolher() {
                window.cliques++;
                if (window.cliques === 1) return;  // portal ocupado: clique perdido
                const s = document.querySelector('#LocalPrestacao_CodigoMunicipioPrestacao');
                s.innerHTML = '<option value="1" selected>Lagoa Santa/MG</option>';
                document.querySelector('#drop').innerHTML = '';
                document.querySelector('[role=combobox]').setAttribute('aria-expanded', 'false');
              }
            </script>
        """)
        with (
            patch.object(lote.servico, "PAUSA_LISTA_MS", 50),
            patch.object(lote.servico, "DIGITACAO_BUSCA_MS", 5),
            patch.object(lote.servico, "CONFIRMACAO_MS", 500),
        ):
            lote.servico.selecionar_resultado(
                self.pagina, lote.servico.CAMPO_MUNICIPIO, "Lagoa Santa/MG",
                lote.re.compile(r"^\s*Lagoa Santa\s*/\s*MG\s*$") if hasattr(lote, "re") else __import__("re").compile(r"^\s*Lagoa Santa\s*/\s*MG\s*$"),
            )
        self.assertEqual(self.pagina.evaluate("window.cliques"), 2)
        self.assertEqual(self.pagina.locator("#LocalPrestacao_CodigoMunicipioPrestacao option:checked").inner_text(),
                         "Lagoa Santa/MG")

    def test_valores_aguarda_classificacao_carregada_apos_cst(self):
        self.pagina.set_content(
            """
            <input id="Valores_ValorServico">
            <label><input type="radio" name="ISSQN.HaSuspensao">Não</label>
            <label><input type="radio" name="ISSQN.HaRetencao">Não</label>
            <label><input type="radio" name="ISSQN.HaBeneficioMunicipal">Não</label>
            <select id="TributacaoFederal_PISCofins_SituacaoTributaria"><option>00 - Nenhum</option></select>
            <select id="TributacaoFederal_PISCofins_TipoRetencao"><option>0 - Sem retenção</option></select>
            <select id="ValorTributos_CodigoSituacaoTributaria">
              <option>Selecione</option><option>000 - Tributação integral</option>
            </select>
            <select id="ValorTributos_CodigoClassificacaoTributaria" hidden><option>Selecione</option></select>
            <div class="chosen-container">
              <button class="chosen-single"
                onclick="this.parentElement.classList.add('chosen-with-drop'); this.nextElementSibling.hidden=false"
              >Selecione</button>
              <ul class="chosen-results" hidden>
                <li class="active-result" onclick="
                  const campo = document.querySelector('#ValorTributos_CodigoClassificacaoTributaria');
                  campo.value = '000001';
                  campo.dispatchEvent(new Event('change'));
                  this.closest('.chosen-container').querySelector('button').textContent = this.textContent;
                ">000001 - opção correta</li>
              </ul>
            </div>
            <label><input type="radio" name="ValorTributos.TipoValorTributos">Informar alíquota do Simples Nacional</label>
            <input id="ValorTributos_AliquotaSN">
            """
        )
        seletor = "#ValorTributos_CodigoClassificacaoTributaria"
        self.preparar_lista_dependente(seletor, "#ValorTributos_CodigoSituacaoTributaria", "000001")
        lote.valores.preencher_valores(self.pagina, Decimal("1.00"), Decimal("4.16"))
        self.conferir_lista_dependente(seletor, "000001")

    def test_ibs_cbs_marcado_pela_competencia_do_simples_nacional(self):
        self.assertFalse(lote.pessoas.exige_ibs_cbs("31/12/2026"))
        self.assertTrue(lote.pessoas.exige_ibs_cbs("01/01/2027"))
        for data, esperado in (("30/11/2026", "Não"), ("05/01/2027", "Sim")):
            with self.subTest(data=data):
                self.pagina.set_content(f"""
                    <label><input type="radio" name="PreencherInfoIBSCBS" value="1">Sim</label>
                    <label><input type="radio" name="PreencherInfoIBSCBS" value="0">Não</label>
                    <input id="DataCompetencia" value="{data}">
                    <button id="btnMaisInfoEmitente">Exibir detalhes do emitente</button>
                """ + ("""
                    <label><input type="radio" name="EhCompraGovernamental">Não</label>
                    <label><input type="radio" name="DestinatarioEhOAdquirente">Sim</label>
                """ if esperado == "Sim" else ""))  # com IBS/CBS Não o portal não cria esses campos
                self.pagina.set_default_timeout(3000)
                with (
                    patch.object(lote.pessoas, "selecionar_regime_simples"),
                    patch.object(lote.pessoas, "preencher_cep_emitente"),
                    patch.object(lote.pessoas, "pesquisar_tomador"),
                ):
                    lote.pessoas.preencher_pessoas(self.pagina, data, "01234567890")
                marcado = self.pagina.locator('input[name="PreencherInfoIBSCBS"]:checked')
                self.assertEqual(marcado.evaluate("r => r.labels[0].textContent.trim()"), esperado)

    def formulario_dezembro(self, pergunta_ibs=True):
        """Portal em 22/12/2026: data, depois IBS/CBS, depois emitente, e só então o resto."""
        self.pagina.set_default_timeout(800)
        self.pagina.set_content("""
            <input id="DataCompetencia" type="date" onchange="aposData()">
            <div id="ibs" hidden>
                <label><input type="radio" name="PreencherInfoIBSCBS" value="1" onchange="aposIbs()">Sim</label>
                <label><input type="radio" name="PreencherInfoIBSCBS" value="0" onchange="aposIbs()">Não</label>
            </div>
            <fieldset id="emitente" disabled>
                <label><input type="radio" name="TipoEmitente" onchange="aposEmitente()">Prestador/Fornecedor</label>
                <label><input type="radio" name="TipoEmitente">Tomador/Adquirente</label>
            </fieldset>
            <button id="btnMaisInfoEmitente" disabled>Exibir detalhes do emitente</button>
            <fieldset id="grupoIbs" disabled>
                <label><input type="radio" name="EhCompraGovernamental">Não</label>
                <label><input type="radio" name="DestinatarioEhOAdquirente">Sim</label>
            </fieldset>
            <fieldset id="resto" disabled>
                <label><input type="radio" name="Tomador.LocalDomicilio">Brasil</label>
                <input id="Tomador_Inscricao">
                <button id="btn_Tomador_Inscricao_pesquisar"
                    onclick="document.querySelector('#Tomador_Nome').value='Teste'">Pesquisar</button>
                <input id="Tomador_Nome">
            </fieldset>
        """)
        self.pagina.evaluate("""pergunta => {
            const q = s => document.querySelector(s);
            window.aposData = () => setTimeout(() => {
                if (pergunta) q('#ibs').hidden = false; else q('#emitente').disabled = false;
            }, 400);
            window.aposIbs = () => setTimeout(() => {
                q('#emitente').disabled = false;
                window.comIbs = q('[name=PreencherInfoIBSCBS]').checked;
            }, 400);
            window.aposEmitente = () => {
                q('#btnMaisInfoEmitente').disabled = false; q('#resto').disabled = false;
                q('#grupoIbs').disabled = !window.comIbs;
            };
        }""", pergunta_ibs)

    def preencher_formulario_dezembro(self, data):
        with (
            patch.object(lote.pessoas, "selecionar_regime_simples"),
            patch.object(lote.pessoas, "preencher_cep_emitente"),
            patch.object(lote.pessoas, "DIGITACAO_MASCARA_MS", 0),
        ):
            lote.pessoas.preencher_pessoas(self.pagina, data, "01234567890")

    def test_pergunta_ibs_que_so_aparece_depois_da_data(self):
        for data, valor, grupo_ibs in (("21/12/2026", "0", 0), ("04/01/2027", "1", 2)):
            with self.subTest(data=data):
                self.formulario_dezembro()
                self.preencher_formulario_dezembro(data)
                self.assertEqual(
                    self.pagina.locator('[name="PreencherInfoIBSCBS"]:checked').get_attribute("value"), valor)
                self.assertEqual(self.pagina.locator('[name="TipoEmitente"]:checked').count(), 1)
                # Com Não, Compras Governamentais e Destinatário ficam visíveis, mas desativados.
                self.assertEqual(self.pagina.locator("#grupoIbs input:checked").count(), grupo_ibs)
                self.assertEqual(self.pagina.locator("#Tomador_Nome").input_value(), "Teste")
                # Repetir a etapa na mesma tela não pode travar nem mudar as respostas.
                self.preencher_formulario_dezembro(data)
                self.assertEqual(
                    self.pagina.locator('[name="PreencherInfoIBSCBS"]:checked').get_attribute("value"), valor)

    def test_chave_com_letras_e_capturada_e_gravada(self):
        chave = "3137601" + "2" * 38 + "ABCD3"
        self.pagina.set_content(f'<dl class="dl-horizontal"><dt>Chave de Acesso:</dt><dd>{chave}</dd></dl>')
        self.assertEqual(lote.capturar_chave(self.pagina), chave)
        registro = lote.Registro(self.excel)
        _, dados = registro.ler_linha(2, lambda aba: None)
        registro.salvar_pendente({**dados, "chave": chave})
        registro.reconciliar(registro.ler_pendente())
        workbook = load_workbook(self.excel)
        try:
            self.assertEqual(workbook.active["E2"].value, chave)
        finally:
            workbook.close()
        self.assertIsNone(registro.ler_pendente())
        for invalida in (chave[:-1], chave.lower(), "A" * 50):
            self.assertIsNone(lote.CHAVE_NFSE.fullmatch(invalida))

    def test_pessoas_segue_quando_portal_nao_pergunta_ibs(self):
        self.formulario_dezembro(pergunta_ibs=False)
        self.preencher_formulario_dezembro("21/12/2026")
        self.assertEqual(self.pagina.locator('[name="TipoEmitente"]:checked').count(), 1)
        self.assertEqual(self.pagina.locator("#Tomador_Nome").input_value(), "Teste")

    def test_competencia_digitada_tecla_a_tecla_libera_emitente(self):
        # Simula o portal: máscara dd/mm/aaaa e emitente liberado só após teclas reais e Tab.
        self.pagina.set_content(r"""
            <input id="DataCompetencia" value="27/11/2026">
            <button id="btnMaisInfoEmitente" disabled>Exibir detalhes do emitente</button>
            <script>
              const campo = document.querySelector('#DataCompetencia');
              window.teclas = 0;
              campo.addEventListener('keydown', e => { if (/^\d$/.test(e.key)) window.teclas++; });
              campo.addEventListener('input', () => {
                const d = campo.value.replace(/\D/g, '').slice(0, 8);
                campo.value = [d.slice(0, 2), d.slice(2, 4), d.slice(4)].filter(Boolean).join('/');
              });
              campo.addEventListener('keydown', e => {
                if (e.key !== 'Tab') return;
                document.querySelector('#btnMaisInfoEmitente').disabled =
                  !(window.teclas >= 8 && /^\d{2}\/\d{2}\/\d{4}$/.test(campo.value));
              });
            </script>
        """)
        with patch.object(lote.pessoas, "DIGITACAO_DATA_MS", 0):
            lote.pessoas.preencher_data_competencia(self.pagina, "02/11/2026")
        self.assertEqual(self.pagina.locator("#DataCompetencia").input_value(), "02/11/2026")
        self.assertGreaterEqual(self.pagina.evaluate("window.teclas"), 8)
        self.assertTrue(self.pagina.locator("#btnMaisInfoEmitente").is_enabled())

    # Imita o portal: a máscara entra um instante depois da tecla, e a saída do campo
    # recusa (e apaga) o CEP que ainda não está no formato 99.999-999.
    EMITENTE_COM_MASCARA = """
        <button id="btnMaisInfoEmitente">Detalhes</button>
        <input id="Prestador_EnderecoNacional_CEP">
        <script>
            window.recusas = 0; window.recusarSempre = false; window.recusarPrimeira = false;
            const cep = document.querySelector('#Prestador_EnderecoNacional_CEP');
            cep.addEventListener('keyup', () => setTimeout(() => {
                const d = cep.value.replace(/\\D/g, '').slice(0, 8);
                cep.value = d.replace(/^(\\d{2})(\\d)/, '$1.$2').replace(/^(\\d{2}\\.\\d{3})(\\d)/, '$1-$2');
            }, 0));
            cep.addEventListener('blur', () => {
                const primeira = window.recusarPrimeira && !window.recusas;
                if (cep.value.length === 10 && !window.recusarSempre && !primeira) return;
                window.recusas += 1; cep.value = '';
                document.body.insertAdjacentHTML('beforeend',
                    `<div class="jconfirm jconfirm-open" style="position:fixed;inset:0;background:#fff">
                     <div class="jconfirm-content">O CEP informado não é válido.</div>
                     <div class="jconfirm-buttons"><button onclick="this.closest('.jconfirm').remove()">Fechar</button></div></div>`);
            });
        </script>"""

    def test_cep_do_emitente_digitado_respeita_a_mascara_do_portal(self):
        self.pagina.set_content(self.EMITENTE_COM_MASCARA)
        lote.pessoas.preencher_cep_emitente(self.pagina)
        self.assertEqual(self.pagina.locator("#Prestador_EnderecoNacional_CEP").input_value(), "33.230-190")
        self.assertEqual(self.pagina.evaluate("window.recusas"), 0)

    def test_cep_do_emitente_recusado_uma_vez_fecha_o_aviso_e_digita_de_novo(self):
        self.pagina.set_content(self.EMITENTE_COM_MASCARA)
        self.pagina.evaluate("window.recusarPrimeira = true")
        lote.pessoas.preencher_cep_emitente(self.pagina)
        self.assertEqual(self.pagina.locator("#Prestador_EnderecoNacional_CEP").input_value(), "33.230-190")
        self.assertEqual(self.pagina.evaluate("window.recusas"), 1)
        self.assertEqual(self.pagina.locator(".jconfirm").count(), 0)

    def test_retomar_com_o_aviso_de_cep_aberto_fecha_e_continua(self):
        self.pagina.set_content(self.EMITENTE_COM_MASCARA)
        self.pagina.locator("#Prestador_EnderecoNacional_CEP").focus()
        self.pagina.locator("#Prestador_EnderecoNacional_CEP").blur()
        self.assertEqual(self.pagina.locator(".jconfirm").count(), 1)
        self.pagina.set_default_timeout(3000)
        lote.pessoas.preencher_cep_emitente(self.pagina)
        self.assertEqual(self.pagina.locator("#Prestador_EnderecoNacional_CEP").input_value(), "33.230-190")

    def test_cep_do_emitente_recusado_sempre_para_com_mensagem_clara(self):
        self.pagina.set_content(self.EMITENTE_COM_MASCARA)
        self.pagina.evaluate("window.recusarSempre = true")
        with self.assertRaisesRegex(RuntimeError, "3 tentativas.*não é válido"):
            lote.pessoas.preencher_cep_emitente(self.pagina)
        self.assertEqual(self.pagina.evaluate("window.recusas"), 3)

    def test_cep_geral_que_trava_a_busca_vira_mensagem_clara(self):
        self.pagina.set_content("""
            <div id="modalLoading">Por favor, aguarde...</div>
            <input id="Tomador_EnderecoNacional_CEP">
            <input id="Tomador_EnderecoNacional_Logradouro">
            <input id="Tomador_EnderecoNacional_Numero">
        """)
        with patch.object(lote.pessoas, "ESPERA_CEP_MS", 300):
            with self.assertRaisesRegex(lote.pessoas.CepNaoEncontrado, "CEP 33400-000 do tomador ficou travada"):
                lote.pessoas.preencher_cep_tomador(self.pagina, "33400000")
        self.assertEqual(self.pagina.locator("#Tomador_EnderecoNacional_Numero").input_value(), "")

    def test_valores_sem_ibs_cbs_nao_procura_cst_nem_classificacao(self):
        self.pagina.set_content(
            """
            <input id="Valores_ValorServico">
            <label><input type="radio" name="ISSQN.HaSuspensao">Não</label>
            <label><input type="radio" name="ISSQN.HaRetencao">Não</label>
            <label><input type="radio" name="ISSQN.HaBeneficioMunicipal">Não</label>
            <select id="TributacaoFederal_PISCofins_SituacaoTributaria"><option>00 - Nenhum</option></select>
            <select id="TributacaoFederal_PISCofins_TipoRetencao"><option>0 - Sem retenção</option></select>
            <label><input type="radio" name="ValorTributos.TipoValorTributos">Informar alíquota do Simples Nacional</label>
            <input id="ValorTributos_AliquotaSN">
            """
        )
        self.pagina.set_default_timeout(3000)
        lote.valores.preencher_valores(self.pagina, Decimal("1.00"), Decimal("4.16"), ibs_cbs=False)
        self.assertEqual(self.pagina.locator("#ValorTributos_AliquotaSN").input_value(), "4,16")

    @staticmethod
    def falhar_rede():
        raise Error("net::ERR_INTERNET_DISCONNECTED")
