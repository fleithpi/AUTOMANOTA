import re
from typing import Optional


def _limpar_digitos(valor: Optional[str]) -> str:
    if not valor:
        return ""
    return re.sub(r"\D", "", str(valor))


def validar_cnpj(cnpj: Optional[str]) -> bool:
    digitos = _limpar_digitos(cnpj)
    if len(digitos) != 14 or len(set(digitos)) == 1:
        return False

    def calcular_dv(base: str, pesos: list[int]) -> str:
        soma = sum(int(digito) * peso for digito, peso in zip(base, pesos))
        resto = soma % 11
        return "0" if resto < 2 else str(11 - resto)

    pesos_1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos_2 = [6] + pesos_1
    dv1 = calcular_dv(digitos[:12], pesos_1)
    dv2 = calcular_dv(digitos[:12] + dv1, pesos_2)
    return digitos[-2:] == dv1 + dv2


def validar_cpf(cpf: Optional[str]) -> bool:
    digitos = _limpar_digitos(cpf)
    if len(digitos) != 11 or len(set(digitos)) == 1:
        return False

    def calcular_dv(base: str, peso_inicial: int) -> str:
        soma = sum(
            int(digito) * (peso_inicial - indice)
            for indice, digito in enumerate(base)
        )
        resto = (soma * 10) % 11
        return "0" if resto == 10 else str(resto)

    dv1 = calcular_dv(digitos[:9], 10)
    dv2 = calcular_dv(digitos[:9] + dv1, 11)
    return digitos[-2:] == dv1 + dv2
