import re
from decimal import Decimal
from pathlib import Path
from typing import NamedTuple

from openpyxl import load_workbook

# CEP geral de Lagoa Santa: a busca do Portal Nacional fica em "Por favor, aguarde..." (30/11/2026).
CEPS_GERAIS = {"33400000"}


class ColunasPlanilha(NamedTuple):
    cep: str | None
    valor: str
    chave: str
    erro: str
    parametros: str


def colunas_planilha(aba) -> ColunasPlanilha:
    if str(aba["D1"].value).strip().upper() == "CEP":
        return ColunasPlanilha("D", "E", "F", "G", "H")
    return ColunasPlanilha(None, "D", "E", "F", "G")


def ler_intervalo(caminho_excel: Path, *, linha: int | None = None, exigir_cep: bool = False) -> range:
    planilha = load_workbook(caminho_excel, read_only=True, data_only=True)
    try:
        aba = planilha.active
        colunas = colunas_planilha(aba)
        if exigir_cep and colunas.cep is None:
            raise ValueError("Para testar o CEP, a coluna D precisa ter o cabeçalho CEP.")
        inicio = aba[f"{colunas.parametros}10"].value
        quantidade = aba[f"{colunas.parametros}13"].value
    finally:
        planilha.close()
    if type(inicio) is not int or not 2 <= inicio <= 1_048_576:
        raise ValueError(f"{colunas.parametros}10 deve conter uma linha inicial inteira a partir de 2.")
    if type(quantidade) is not int or not 1 <= quantidade <= 1_048_577 - inicio:
        raise ValueError(f"{colunas.parametros}13 deve conter uma quantidade inteira positiva dentro dos limites do Excel.")
    intervalo = range(inicio, inicio + quantidade)
    if linha is None:
        return intervalo
    if linha not in intervalo:
        raise ValueError(f"A linha {linha} está fora do intervalo configurado na planilha.")
    return range(linha, linha + 1)


def ler_cep(aba, linha: int) -> str | None:
    coluna = colunas_planilha(aba).cep
    if coluna is None:
        return None

    valor = aba[f"{coluna}{linha}"].value
    if type(valor) in (int, float) and 0 < valor <= 99_999_999 and valor == int(valor):
        return str(int(valor)).zfill(8)
    texto = valor.strip() if isinstance(valor, str) else ""
    # Aceita qualquer grafia com exatamente 8 dígitos: 33230049, 33230-049, 33.230-049, MG 33230049...
    digitos = re.sub(r"\D", "", texto)
    if digitos in CEPS_GERAIS:
        raise ValueError(
            f"Linha {linha} ignorada: {coluna}{linha} tem o CEP geral da cidade; use o CEP da rua."
        )
    if len(digitos) == 8 and digitos != "00000000":
        return digitos
    raise ValueError(f"Linha {linha} ignorada: preencha {coluna}{linha} com um CEP de 8 dígitos.")


def validar_linha(aba, linha: int, *, aceitar_cnpj: bool = False) -> tuple[str, Decimal]:
    """Valida os dados antes de usar uma linha da planilha para uma nota."""
    if linha < 2:
        raise ValueError("Os dados da planilha começam na linha 2.")

    colunas = colunas_planilha(aba)
    numero_nf = aba[f"{colunas.chave}{linha}"].value
    erro = aba[f"{colunas.erro}{linha}"].value
    if numero_nf is not None and str(numero_nf).strip():
        raise ValueError(f"Linha {linha} ignorada: coluna {colunas.chave} já preenchida.")
    # "Erro..." bloqueia; "Pulada ..." é só anotação e a linha volta no lote.
    if isinstance(erro, str) and erro.strip().upper().startswith("ERRO"):
        raise ValueError(f"Linha {linha} ignorada: coluna {colunas.erro} marcada com Erro.")

    valor_cpf = aba[f"C{linha}"].value
    if isinstance(valor_cpf, int) and valor_cpf > 0:
        documento = str(valor_cpf).zfill(11)
    else:
        pontuacao = r"[./\s-]" if aceitar_cnpj else r"[.\s-]"
        documento = re.sub(pontuacao, "", str(valor_cpf or ""))
    formato = r"(?:[0-9]{11}|[0-9]{14})" if aceitar_cnpj else r"[0-9]{11}"
    if not re.fullmatch(formato, documento):
        tipo = "CPF ou CNPJ" if aceitar_cnpj else "CPF de 11 dígitos"
        raise ValueError(f"Linha {linha} ignorada: C{linha} sem {tipo}.")

    celula = aba[f"{colunas.valor}{linha}"]
    preenchimento = getattr(celula, "fill", None)
    if preenchimento and preenchimento.patternType == "solid":
        cor = preenchimento.start_color
        if cor.type == "rgb" and cor.rgb[-6:].upper() == "FFFF00":
            raise ValueError(f"Linha {linha} ignorada: {celula.coordinate} está em amarelo.")

    if type(celula.value) not in (int, float):
        raise ValueError(f"Linha {linha} ignorada: {colunas.valor}{linha} precisa ser um número do Excel.")
    valor = Decimal(str(celula.value))
    if not valor.is_finite():
        raise ValueError(f"Linha {linha} ignorada: {celula.coordinate} contém um valor inválido.")
    return documento, valor
