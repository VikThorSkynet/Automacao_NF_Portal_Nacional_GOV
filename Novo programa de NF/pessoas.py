import re
from collections.abc import Callable
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook
from playwright.sync_api import Locator, Page, expect

from planilha import colunas_planilha, ler_cep, validar_linha


CEP_EMITENTE = "33230190"
# Ato Conjunto RFB/CGIBS nº 4/2026: no Simples Nacional, IBS/CBS são obrigatórios
# nos documentos fiscais a partir desta competência. Antes dela, informar é opcional.
INICIO_IBS_CBS_SIMPLES = date(2027, 1, 1)
DIGITACAO_DATA_MS = 120
DIGITACAO_MASCARA_MS = 80
ESPERA_MASCARA_MS = 300
TENTATIVAS_CEP_EMITENTE = 3
ESPERA_CEP_MS = 20000
ESPERA_LIBERACAO_MS = 10000
NUMERO_SEM_NUMERO = "S/N"
REGIME_SIMPLES = re.compile(
    r"^\s*Regime de apuração dos tributos federais e municipa(?:l|is) pelo Simples Nacional\s*$",
    re.IGNORECASE,
)


class CepNaoEncontrado(RuntimeError):
    """A busca do CEP do tomador ficou em "Por favor, aguarde..."; a linha é pulada."""


def ler_dados_pessoas(
    caminho_excel: Path, linha: int, *, aceitar_cnpj: bool = False, com_endereco: bool | None = None
) -> tuple[str, str, str | None]:
    planilha = load_workbook(caminho_excel, read_only=True, data_only=True)
    try:
        return dados_pessoas(planilha.active, linha, aceitar_cnpj=aceitar_cnpj, com_endereco=com_endereco)
    finally:
        planilha.close()


def informa_endereco(data: str) -> bool:
    """Indica se a nota leva o endereço do tomador (CEP da coluna D).

    O portal só exigiu o endereço por causa do indicador da operação, que existe com IBS/CBS = Sim.
    Com IBS/CBS = Não, a NFS-e da linha 24 saiu sem endereço em 30/11/2026. Sem endereço,
    os CEPs que a base do portal não tem deixam de travar a busca ("Por favor, aguarde...").
    """
    return exige_ibs_cbs(data)


def dados_pessoas(
    aba, linha: int, *, aceitar_cnpj: bool = False, com_endereco: bool | None = None
) -> tuple[str, str, str | None]:
    """Devolve (competência, documento, CEP). O CEP é None quando a nota vai sem endereço.

    com_endereco=None decide pela competência (informa_endereco); True força ler o CEP (Testar até o CEP).
    """
    competencia = f"{colunas_planilha(aba).parametros}7"
    data = aba[competencia].value
    documento, _ = validar_linha(aba, linha, aceitar_cnpj=aceitar_cnpj)
    if not isinstance(data, date):
        raise ValueError(f"{competencia} da aba ativa deve conter uma data do Excel.")
    texto_data = data.strftime("%d/%m/%Y")
    if com_endereco is None:
        com_endereco = informa_endereco(texto_data)
    cep = ler_cep(aba, linha) if com_endereco else None
    return texto_data, documento, cep


def exige_ibs_cbs(data: str) -> bool:
    """Indica se a competência (dd/mm/aaaa) deve ter IBS/CBS informados."""
    return datetime.strptime(data, "%d/%m/%Y").date() >= INICIO_IBS_CBS_SIMPLES


def preencher_data_competencia(pagina: Page, data: str) -> None:
    campo = pagina.locator("input#DataCompetencia:visible")
    try:
        if campo.get_attribute("type") == "date":
            iso = datetime.strptime(data, "%d/%m/%Y").date().isoformat()
            if campo.input_value() == iso:
                return
            campo.fill(iso)
            campo.blur()
            expect(campo).to_have_value(iso)
            return

        if campo.input_value() == data:
            return
        # O portal só libera o emitente com digitação real: colar (fill) não dispara os eventos de tecla.
        campo.click()
        for tentativa in (data.replace("/", ""), data):
            campo.press("Control+A")
            campo.press("Backspace")
            campo.press_sequentially(tentativa, delay=DIGITACAO_DATA_MS)
            if campo.input_value() == data:
                break
        campo.press("Tab")
        expect(campo).to_have_value(data)
    except AssertionError as erro:
        raise RuntimeError(f"O portal não manteve a data de competência {data}.") from erro


def grupo_exibido(pagina: Page, grupo: str) -> bool:
    # O portal pode esconder o input nativo e exibir apenas seu rótulo.
    return pagina.locator(f'input[type="radio"][name="{grupo}"]').evaluate_all(
        """radios => radios.some(r => [r, ...r.labels].some(el =>
            el.getClientRects().length && getComputedStyle(el).visibility === 'visible'))"""
    )


def grupo_liberado(pagina: Page, grupo: str) -> bool:
    """Exibido e habilitado: o portal mantém na tela, desativadas, perguntas que não se aplicam."""
    return grupo_exibido(pagina, grupo) and pagina.locator(
        f'input[type="radio"][name="{grupo}"]:enabled'
    ).count() > 0


def responder_ibs_cbs(pagina: Page, data: str, informar: Callable[[str], None] | None = None) -> None:
    """Responde à pergunta de IBS/CBS e espera o portal liberar o emitente.

    Desde 12/2026 a pergunta só aparece depois da data de competência; antes vinha primeiro.
    """
    # Formulário atual: libera primeiro a escolha do emitente (Prestador/Fornecedor), que abre o resto.
    liberado = pagina.locator(
        '#btnMaisInfoEmitente:enabled, input[type="radio"][name="TipoEmitente"]:enabled'
    )
    for _ in range(ESPERA_LIBERACAO_MS // 250):
        if grupo_liberado(pagina, "PreencherInfoIBSCBS"):
            opcao = "Sim" if exige_ibs_cbs(data) else "Não"
            if informar:
                informar(f"IBS/CBS: {opcao}")
            marcar_opcao(pagina, "PreencherInfoIBSCBS", opcao)
            break
        if liberado.count():
            break
        pagina.wait_for_timeout(250)
    try:
        expect(liberado.first).to_be_attached(timeout=ESPERA_LIBERACAO_MS)
    except AssertionError as erro:
        raise RuntimeError(
            "O portal não liberou o emitente após a competência e a pergunta de IBS/CBS."
        ) from erro


def selecionar_prestador(pagina: Page) -> None:
    rotulo = pagina.locator("label:visible").filter(
        has_text=re.compile(r"^\s*Prestador\s*/\s*Fornecedor\s*$", re.I)
    )
    if not rotulo.count():
        return
    if not rotulo.evaluate("label => label.control?.type === 'radio'"):
        raise RuntimeError("Confira a opção Prestador/Fornecedor no portal.")
    if not rotulo.evaluate("label => label.control.checked"):
        rotulo.click()
    if not rotulo.evaluate("label => label.control.checked"):
        raise RuntimeError("O portal não confirmou Prestador/Fornecedor.")


def marcar_opcao(pagina: Page, grupo: str, texto: str) -> None:
    radios = pagina.locator(f'input[type="radio"][name="{grupo}"]')
    radios.first.wait_for(state="attached")
    correspondencias = radios.evaluate_all(
        """(radios, texto) => {
            const rotulos = [...document.querySelectorAll('label')];
            return radios.flatMap((radio, indice) =>
                [...radio.labels]
                    .filter(label => label.textContent.trim() === texto)
                    .map(label => [indice, rotulos.indexOf(label)])
            );
        }""",
        texto,
    )
    if len(correspondencias) != 1:
        raise RuntimeError(f"Não foi possível identificar a opção {texto} de {grupo}.")
    indice_radio, indice_rotulo = correspondencias[0]
    opcao = radios.nth(indice_radio)
    if not opcao.is_checked():
        label = pagina.locator("label").nth(indice_rotulo)
        if label.is_visible():
            label.click()
        else:
            opcao.check()
    expect(opcao).to_be_checked()


def selecionar_regime_simples(pagina: Page) -> None:
    campo = pagina.locator("#SimplesNacional_RegimeApuracaoTributosSN")
    opcao = campo.locator("option").filter(has_text=REGIME_SIMPLES)
    try:
        expect(opcao).to_have_count(1)
        # Alguns menus exibem um controle visual sobre o select nativo.
        campo.select_option(label=opcao.text_content().strip(), force=not campo.is_visible())
        expect(opcao.and_(pagina.locator("option:checked"))).to_have_count(1)
    except AssertionError as erro:
        raise RuntimeError("O portal não confirmou o regime federal e municipal do Simples Nacional.") from erro


def digitar_com_mascara(pagina: Page, campo: Locator, digitos: str) -> bool:
    """Digita tecla a tecla, sai do campo e diz se o portal manteve o valor.

    A máscara do portal entra um instante depois de cada tecla. Colar (fill) e sair logo em seguida
    deixa a validação ver o número sem formato: ela recusa e apaga o campo, às vezes sim, às vezes não.
    """
    campo.click()
    # Ctrl+A e Backspace não servem aqui: a máscara desfaz a seleção e sobra número antigo no campo.
    campo.fill("")
    campo.press_sequentially(digitos, delay=DIGITACAO_MASCARA_MS)
    pagina.wait_for_timeout(ESPERA_MASCARA_MS)
    campo.blur()
    pagina.wait_for_timeout(ESPERA_MASCARA_MS)
    return re.sub(r"\D", "", campo.input_value()) == digitos


def fechar_aviso_de_cep(pagina: Page) -> str:
    """Fecha o aviso do portal sobre o CEP e devolve o texto. Outros avisos ficam na tela para o operador."""
    aviso = pagina.locator(".jconfirm.jconfirm-open").filter(has_text=re.compile(r"\bCEP\b")).filter(visible=True)
    if not aviso.count():
        return ""
    texto = " ".join(aviso.last.locator(".jconfirm-content").inner_text().split())
    aviso.last.locator(".jconfirm-buttons button").first.click()
    expect(aviso).to_have_count(0)
    return texto


def preencher_cep_emitente(pagina: Page) -> None:
    """Abre os detalhes do emitente e preenche o CEP na etapa Pessoas."""
    fechar_aviso_de_cep(pagina)  # sobra de uma tentativa anterior cobre a tela ao retomar
    campo_cep = pagina.locator("#Prestador_EnderecoNacional_CEP")
    if not campo_cep.is_visible():
        detalhes = pagina.locator("#btnMaisInfoEmitente")
        try:
            expect(detalhes).to_be_enabled(timeout=10000)
        except AssertionError as erro:
            raise RuntimeError(
                "Exibir detalhes do emitente está desabilitado. "
                "Confira IBS/CBS e a data de competência no portal."
            ) from erro
        detalhes.click()

    aviso = ""
    for _ in range(TENTATIVAS_CEP_EMITENTE):
        manteve = digitar_com_mascara(pagina, campo_cep, CEP_EMITENTE)
        recusa = fechar_aviso_de_cep(pagina)
        if manteve and not recusa:
            return
        aviso = recusa or aviso
    raise RuntimeError(
        f"O portal não manteve o CEP 33230-190 após {TENTATIVAS_CEP_EMITENTE} tentativas. {aviso}".strip()
    )


def pesquisar_tomador(pagina: Page, documento: str) -> None:
    marcar_opcao(pagina, "Tomador.LocalDomicilio", "Brasil")
    campo = pagina.locator("#Tomador_Inscricao")
    if not digitar_com_mascara(pagina, campo, documento) and not digitar_com_mascara(pagina, campo, documento):
        raise RuntimeError("O portal não manteve o documento completo do tomador.")
    pagina.locator("#btn_Tomador_Inscricao_pesquisar").click()
    expect(pagina.locator("#Tomador_Nome")).to_have_value(re.compile(r"\S"), timeout=10000)


def preencher_cep_tomador(pagina: Page, cep: str) -> None:
    campo = pagina.locator("#Tomador_EnderecoNacional_CEP")
    if not campo.is_visible():
        pagina.locator("#pnlTomadorInformarEnderecoCheck label:visible").click()
    expect(campo).to_be_editable()
    campo.fill(cep)
    campo.blur()
    if re.sub(r"\D", "", campo.input_value()) != cep:
        campo.fill("")
        campo.press_sequentially(cep)
        campo.blur()
    if re.sub(r"\D", "", campo.input_value()) != cep:
        raise RuntimeError("O portal não manteve o CEP do tomador informado na coluna D.")

    # A busca do CEP mostra "Por favor, aguarde..."; com CEP geral de cidade (ex.: 33400-000) ela não termina.
    carregando = pagina.locator("#modalLoading")
    try:
        expect(carregando).to_be_hidden(timeout=ESPERA_CEP_MS)
    except AssertionError as erro:
        raise CepNaoEncontrado(
            f"A busca do CEP {cep[:5]}-{cep[5:]} do tomador ficou travada no portal."
        ) from erro
    try:
        expect(pagina.locator("#Tomador_EnderecoNacional_Logradouro")).to_have_value(re.compile(r"\S"))
    except AssertionError as erro:
        raise RuntimeError(f"O portal não trouxe a rua do CEP {cep}. Confira o CEP na coluna D.") from erro

    numero = pagina.locator("#Tomador_EnderecoNacional_Numero")
    if not numero.input_value().strip():
        # A planilha não tem o número; decisão do usuário em 30/11/2026: usar S/N.
        numero.click()
        numero.press_sequentially(NUMERO_SEM_NUMERO, delay=80)
        numero.press("Tab")
    if not numero.input_value().strip():
        raise RuntimeError("O portal não manteve o número do endereço do tomador.")


def preencher_pessoas(
    pagina: Page,
    data: str,
    documento: str,
    informar: Callable[[str], None] | None = None,
    *,
    retomar_apos_data: bool = False,
) -> None:
    if retomar_apos_data:
        data_na_tela = pagina.locator("input#DataCompetencia:visible").input_value()
        if not data_na_tela.strip():
            raise RuntimeError("Preencha a competência no portal antes de retomar.")
        if informar:
            informar(f"Competência preservada no portal: {data_na_tela}")
    def executar(descricao, acao, *argumentos):
        if informar:
            informar(descricao)
        acao(pagina, *argumentos)

    if not retomar_apos_data:
        pagina.locator("input#DataCompetencia").wait_for(state="attached")
        if grupo_liberado(pagina, "PreencherInfoIBSCBS"):
            # Formulário antigo: a data só é aceita depois da resposta.
            opcao = "Sim" if exige_ibs_cbs(data) else "Não"
            executar(f"IBS/CBS: {opcao}", marcar_opcao, "PreencherInfoIBSCBS", opcao)
        executar("Data de competência", preencher_data_competencia, data)
        responder_ibs_cbs(pagina, data, informar)
    executar("Emitente: Prestador/Fornecedor", selecionar_prestador)
    executar("Regime do Simples Nacional", selecionar_regime_simples)
    executar("Detalhes e CEP do emitente", preencher_cep_emitente)
    # Com IBS/CBS = Não o portal pode esconder estas perguntas ou deixá-las desativadas.
    if grupo_liberado(pagina, "EhCompraGovernamental"):
        executar("Compras Governamentais: Não", marcar_opcao, "EhCompraGovernamental", "Não")
    executar("Pesquisa do CPF/CNPJ do tomador", pesquisar_tomador, documento)
    if grupo_liberado(pagina, "DestinatarioEhOAdquirente"):
        executar("Destinatário do Serviço: Sim", marcar_opcao, "DestinatarioEhOAdquirente", "Sim")
    if not retomar_apos_data:
        campo_data = pagina.locator("input#DataCompetencia:visible")
        esperado = datetime.strptime(data, "%d/%m/%Y").date().isoformat() if (
            campo_data.get_attribute("type") == "date"
        ) else data
        if campo_data.input_value() != esperado:
            raise RuntimeError(f"O portal alterou a competência da planilha ({data}). Confira antes de avançar.")


def avancar_pessoas(pagina: Page) -> None:
    expect(pagina.locator("#DataCompetencia")).to_be_visible()
    pagina.locator("#btnAvancar").click()
    pagina.locator("#ServicoPrestado_Descricao").wait_for(state="visible", timeout=15000)
