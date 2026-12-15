import io
import json
import logging
import os
import random
import re
import shutil
import threading
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Callable, Iterator, Optional

from dotenv import load_dotenv
from google import genai
from google.genai import types
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pydantic import BaseModel, Field
from pypdf import PdfReader, PdfWriter

from validacao_documentos import validar_cnpj, validar_cpf

# ==============================================================================
# CONFIGURAÇÕES DE PASTAS
# ==============================================================================
BASE_DIR = Path(__file__).resolve().parent
PASTA_ENTRADA = BASE_DIR / "entrada_notas"
PASTA_PROCESSADAS = BASE_DIR / "processadas"
PASTA_ERROS = BASE_DIR / "erros_revisao"
PASTA_SAIDA = BASE_DIR / "saida"

for pasta in (PASTA_ENTRADA, PASTA_PROCESSADAS, PASTA_ERROS, PASTA_SAIDA):
    pasta.mkdir(parents=True, exist_ok=True)

load_dotenv(BASE_DIR / ".env")

logger = logging.getLogger("automanota")
if not logger.handlers:
    logger.setLevel(logging.INFO)
    _fmt = logging.Formatter("%(asctime)s [%(levelname)s] %(message)s")
    _fh = logging.FileHandler(PASTA_SAIDA / "execucao.log", encoding="utf-8")
    _fh.setFormatter(_fmt)
    _sh = logging.StreamHandler()
    _sh.setFormatter(_fmt)
    logger.addHandler(_fh)
    logger.addHandler(_sh)

EXTENSOES_SUPORTADAS = {
    ".pdf": "application/pdf",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
}

MODELOS_FALLBACK = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-3.6-flash",
    "gemini-3.7-flash",
    "gemini-3.8-flash",
    "gemini-3.1-flash-lite",
]
MODELO_GEMINI = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
MAX_WORKERS = 2
MAX_TENTATIVAS = 5
LIMITE_BYTES_INLINE = 15 * 1024 * 1024
PAGINAS_DIRETO_MAX = 10
PAGINAS_POR_BLOCO = 10
SOBREPOSICAO_PAGINAS = 1
TIMEOUT_HTTP_MS = 40_000
CNPJ_INSTITUTO_MARIA_SCHMITT = "28750530007336"


def criar_cliente_gemini(api_key: Optional[str] = None) -> genai.Client:
    """Cria cliente Gemini sem retentativas ocultas do SDK e com timeout controlado."""
    return genai.Client(
        api_key=api_key or os.getenv("GEMINI_API_KEY"),
        http_options=types.HttpOptions(
            timeout=TIMEOUT_HTTP_MS,
            retry_options=types.HttpRetryOptions(attempts=1),
        ),
    )


# ==============================================================================
# ESQUEMA ESTRUTURADO MULTI-NOTAS POR DOCUMENTO
# ==============================================================================
class NotaFiscalSchema(BaseModel):
    pagina_inicial: Optional[int] = Field(
        None, description="Número da página inicial onde esta nota aparece (começando em 1)"
    )
    pagina_final: Optional[int] = Field(
        None, description="Número da página final onde esta nota aparece"
    )
    tipo_documento: Optional[str] = Field(
        None, description="Ex: NF-e, NFS-e, NFC-e, Cupom Fiscal, Recibo, Comprovante"
    )
    numero_nota: Optional[str] = Field(None, description="Número da nota fiscal ou documento")
    serie: Optional[str] = Field(None, description="Série da nota, se houver")
    data_emissao: Optional[str] = Field(
        None, description="Data de emissão no formato DD/MM/AAAA"
    )
    hora_emissao: Optional[str] = Field(
        None, description="Hora de emissão no formato HH:MM ou HH:MM:SS, se houver"
    )
    cpf_motorista: Optional[str] = Field(
        None,
        description=(
            "CPF completo (11 dígitos) ou CPF parcial (ex: 4 dígitos visíveis ou mascarado) "
            "do motorista, condutor ou portador, se constar no documento ou observações"
        ),
    )
    nome_motorista: Optional[str] = Field(
        None,
        description="Nome completo ou parcial do motorista, condutor ou portador, se houver",
    )
    nome_funcionario: Optional[str] = Field(
        None, description="Nome do servidor público ou funcionário responsável pela despesa"
    )
    cnpj_empresa: Optional[str] = Field(
        None, description="Somente os 14 dígitos do CNPJ da empresa emitente/fornecedor"
    )
    razao_social_emitente: Optional[str] = Field(
        None, description="Nome ou razão social da empresa emitente"
    )
    municipio_empresa: Optional[str] = Field(
        None, description="Município e UF da empresa emitente (ex: Garopaba - SC)"
    )
    local_entrega: Optional[str] = Field(
        None, description="Endereço ou local de entrega indicado na nota fiscal"
    )
    cnpj_cpf_destinatario: Optional[str] = Field(
        None, description="Somente dígitos do CNPJ/CPF do destinatário"
    )
    razao_social_destinatario: Optional[str] = Field(
        None, description="Nome ou razão social do destinatário"
    )
    descricao_resumida: Optional[str] = Field(
        None, description="Resumo objetivo dos produtos ou serviços"
    )
    valor_total: Optional[float] = Field(
        None,
        description=(
            "Valor total deste documento (nota fiscal, boleto ou comprovante) em float "
            "usando ponto decimal"
        ),
    )
    valor_iss_icms: Optional[float] = Field(
        None, description="Valor principal de imposto destacado (ISS ou ICMS), se houver"
    )
    chave_acesso: Optional[str] = Field(
        None, description="44 dígitos (ou 50 na NFS-e nacional) da chave de acesso, se presente"
    )
    carimbo_detectado: Optional[bool] = Field(
        None, description="Se há carimbo visual no documento; null se não for possível confirmar"
    )
    assinatura_detectada: Optional[bool] = Field(
        None, description="Se há assinatura manuscrita ou digital visível; null se inconclusivo"
    )
    carimbo_modelo_correspondente: Optional[bool] = Field(
        None, description="Se o carimbo visível corresponde às imagens de referência fornecidas"
    )


class ExtracaoDocumentoSchema(BaseModel):
    total_paginas_lidas: Optional[int] = Field(
        None, description="Quantidade total de páginas analisadas neste envio"
    )
    notas: list[NotaFiscalSchema] = Field(
        default_factory=list,
        description=(
            "Documentos identificados. Inclua também boletos e comprovantes de pagamento "
            "como itens separados para que sejam conciliados por valor com a nota fiscal."
        ),
    )


# ==============================================================================
# FUNÇÕES DE VALIDAÇÃO E NORMALIZAÇÃO CONTÁBIL
# ==============================================================================
def limpar_digitos(valor: Optional[str]) -> str:
    if not valor:
        return ""
    return re.sub(r"\D", "", str(valor))


def formatar_cpf_cnpj(valor: Optional[str]) -> str:
    d = limpar_digitos(valor)
    if len(d) == 14:
        return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    return (valor or "").strip()


formatar_cnpj = formatar_cpf_cnpj


def formatar_cpf_motorista(valor: Optional[str]) -> str:
    """Formata CPF completo (11 dígitos) ou preserva CPF parcial (ex.: 4 dígitos ou mascarado)."""
    if not valor:
        return ""
    bruto = str(valor).strip()
    d = limpar_digitos(bruto)
    if len(d) == 11:
        return f"{d[:3]}.{d[3:6]}.{d[6:9]}-{d[9:]}"
    if "*" in bruto or "x" in bruto.lower():
        return bruto
    if d:
        return d
    return bruto


def validar_chave_acesso_nfe(chave: Optional[str]) -> bool:
    """Valida o dígito verificador (módulo 11) de chave de acesso de 44 dígitos."""
    d = limpar_digitos(chave)
    if len(d) != 44:
        return False
    soma = 0
    for i, ch in enumerate(d[:43]):
        peso = 2 + ((42 - i) % 8)
        soma += int(ch) * peso
    resto = soma % 11
    dv = 0 if resto in (0, 1) else 11 - resto
    return int(d[43]) == dv


def parse_data_br(texto: Optional[str]) -> Optional[date]:
    if not texto:
        return None
    s = str(texto).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
        try:
            return datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def normalizar_hora(texto: Optional[str]) -> Optional[str]:
    if not texto:
        return None
    s = str(texto).strip()
    m = re.search(r"\b(\d{1,2})[:h](\d{2})(?::(\d{2}))?\b", s)
    if not m:
        return s or None
    hh, mm, ss = int(m.group(1)), int(m.group(2)), m.group(3)
    if hh > 23 or mm > 59 or (ss is not None and int(ss) > 59):
        return s
    if ss is not None:
        return f"{hh:02d}:{mm:02d}:{int(ss):02d}"
    return f"{hh:02d}:{mm:02d}"


def validar_hora_str(texto: Optional[str]) -> bool:
    if not texto:
        return True
    s = str(texto).strip()
    for fmt in ("%H:%M", "%H:%M:%S"):
        try:
            datetime.strptime(s, fmt)
            return True
        except ValueError:
            continue
    return False


def normalizar_numero_float(valor: Any) -> Optional[float]:
    if valor is None or valor == "":
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor).strip()
    s = re.sub(r"[^\d,.\-]", "", s)
    if not s:
        return None
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _formatar_paginas_ref(p_ini: Optional[int], p_fim: Optional[int]) -> str:
    if p_ini is None and p_fim is None:
        return ""
    if p_ini is not None and (p_fim is None or p_fim == p_ini):
        return str(p_ini)
    if p_ini is None:
        return str(p_fim)
    return f"{p_ini}-{p_fim}"


def normalizar_registro(dados: dict) -> dict:
    """Normaliza formatos dos campos extraídos antes da auditoria."""
    out = dict(dados)

    cnpj_bruto = out.get("cnpj_empresa") or out.get("cnpj_emitente")
    cnpj_fmt = formatar_cpf_cnpj(cnpj_bruto)
    out["cnpj_empresa"] = cnpj_fmt
    out["cnpj_emitente"] = cnpj_fmt  # alias de compatibilidade

    out["cnpj_cpf_destinatario"] = formatar_cpf_cnpj(out.get("cnpj_cpf_destinatario"))
    out["cpf_motorista"] = formatar_cpf_motorista(out.get("cpf_motorista"))
    if out.get("nome_motorista"):
        out["nome_motorista"] = str(out["nome_motorista"]).strip()
    if out.get("municipio_empresa"):
        out["municipio_empresa"] = str(out["municipio_empresa"]).strip()
    if out.get("nome_funcionario"):
        out["nome_funcionario"] = str(out["nome_funcionario"]).strip()
    if out.get("local_entrega"):
        out["local_entrega"] = str(out["local_entrega"]).strip()

    out["valor_total"] = normalizar_numero_float(out.get("valor_total"))
    out["valor_iss_icms"] = normalizar_numero_float(out.get("valor_iss_icms"))

    dt = parse_data_br(out.get("data_emissao"))
    if dt:
        out["data_emissao"] = dt.strftime("%d/%m/%Y")

    out["hora_emissao"] = normalizar_hora(out.get("hora_emissao"))

    chave_dig = limpar_digitos(out.get("chave_acesso"))
    if chave_dig:
        out["chave_acesso"] = chave_dig
    elif out.get("chave_acesso") is not None:
        out["chave_acesso"] = str(out.get("chave_acesso")).strip() or None

    p_ini = out.get("pagina_inicial")
    p_fim = out.get("pagina_final")
    try:
        p_ini = int(p_ini) if p_ini not in (None, "") else None
    except (TypeError, ValueError):
        p_ini = None
    try:
        p_fim = int(p_fim) if p_fim not in (None, "") else None
    except (TypeError, ValueError):
        p_fim = None
    out["pagina_inicial"] = p_ini
    out["pagina_final"] = p_fim
    if not out.get("paginas_ref"):
        out["paginas_ref"] = _formatar_paginas_ref(p_ini, p_fim)

    return out


def _aplicar_associacoes_aprendidas(registro: dict) -> None:
    import database as db

    cpf = registro.get("cpf_motorista")
    if cpf and not registro.get("nome_motorista"):
        nome = db.buscar_associacao_aprendida("CPF", cpf)
        if nome:
            registro["nome_motorista"] = nome

    cnpj_empresa = registro.get("cnpj_empresa")
    if cnpj_empresa and not registro.get("razao_social_emitente"):
        nome_empresa = db.buscar_associacao_aprendida("CNPJ", cnpj_empresa)
        if nome_empresa:
            registro["razao_social_emitente"] = nome_empresa

    cnpj_destinatario = registro.get("cnpj_cpf_destinatario")
    if cnpj_destinatario and not registro.get("razao_social_destinatario"):
        nome_destinatario = db.buscar_associacao_aprendida("CNPJ", cnpj_destinatario)
        if nome_destinatario:
            registro["razao_social_destinatario"] = nome_destinatario


def _endereco_e_rua_marques_guimaraes(endereco: Optional[str]) -> bool:
    texto = unicodedata.normalize("NFKD", str(endereco or ""))
    texto = texto.encode("ascii", "ignore").decode("ascii").casefold()
    texto = re.sub(r"[^a-z0-9]+", " ", texto).strip()
    return bool(re.search(r"\b(?:rua|r)\s+marques\s+guimaraes\b", texto))


def _normalizar_tipo_documento(registro: dict) -> str:
    tipo = unicodedata.normalize("NFKD", str(registro.get("tipo_documento") or ""))
    tipo = tipo.encode("ascii", "ignore").decode("ascii").casefold()
    return re.sub(r"\s+", " ", tipo).strip()


def _tipo_documento_apoio(registro: dict) -> Optional[str]:
    tipo = _normalizar_tipo_documento(registro)

    if "boleto" in tipo or "ficha de compensacao" in tipo or "linha digitavel" in tipo:
        return "boleto"
    if (
        "comprovante" in tipo
        or "recibo de pagamento" in tipo
        or "pagamento pix" in tipo
        or "transferencia bancaria" in tipo
        or "transacao bancaria" in tipo
        or re.search(r"\b(pix|ted|doc)\b", tipo)
    ):
        return "comprovante_pagamento"
    return None


def _eh_nota_fiscal(registro: dict) -> bool:
    tipo = _normalizar_tipo_documento(registro)
    if any(
        identificador in tipo
        for identificador in ("nota fiscal", "nf-e", "nfe", "nfs-e", "nfce", "nfc-e", "cupom fiscal")
    ):
        return True
    chave = limpar_digitos(registro.get("chave_acesso"))
    cnpj = limpar_digitos(registro.get("cnpj_empresa") or registro.get("cnpj_emitente"))
    return bool(chave) or (bool(cnpj) and bool(registro.get("numero_nota")))


def _eh_recibo_generico(registro: dict) -> bool:
    tipo = _normalizar_tipo_documento(registro)
    return (
        tipo.startswith("recibo")
        and "recibo de pagamento" not in tipo
        and "recibo de despesa" not in tipo
        and "recibo fiscal" not in tipo
    )


def _valores_monetarios_iguais(valor_a: Any, valor_b: Any) -> Optional[bool]:
    numero_a = normalizar_numero_float(valor_a)
    numero_b = normalizar_numero_float(valor_b)
    if numero_a is None or numero_b is None:
        return None
    centavo = Decimal("0.01")
    try:
        decimal_a = Decimal(str(numero_a)).quantize(centavo, rounding=ROUND_HALF_UP)
        decimal_b = Decimal(str(numero_b)).quantize(centavo, rounding=ROUND_HALF_UP)
    except InvalidOperation:
        return None
    return decimal_a == decimal_b


def _adicionar_alerta_registro(registro: dict, mensagem: str) -> None:
    alertas = str(registro.get("alertas_auditoria") or "")
    if mensagem not in alertas:
        registro["alertas_auditoria"] = f"{alertas}; {mensagem}" if alertas else mensagem
    if registro.get("status") != "ERRO":
        registro["status"] = "REVISAR"


def consolidar_documentos_pagamento(registros: list[dict]) -> list[dict]:
    """Vincula boletos e comprovantes às notas sem somar documentos de apoio como despesas."""
    despesas: list[dict] = []
    documentos_apoio: list[tuple[str, dict]] = []
    recibos_genericos: list[dict] = []
    for registro in registros:
        tipo_apoio = _tipo_documento_apoio(registro)
        if tipo_apoio:
            documentos_apoio.append((tipo_apoio, registro))
        elif _eh_recibo_generico(registro):
            recibos_genericos.append(registro)
        else:
            despesas.append(registro)

    tem_nota_fiscal = any(_eh_nota_fiscal(registro) for registro in despesas)
    for recibo in recibos_genericos:
        if tem_nota_fiscal:
            documentos_apoio.append(("comprovante_pagamento", recibo))
        else:
            despesas.append(recibo)

    campos = {
        "comprovante_pagamento": (
            "comprovante_pagamento_detectado",
            "valor_comprovante_pagamento",
            "comprovante_valor_compativel",
        ),
        "boleto": ("boleto_detectado", "valor_boleto", "boleto_valor_compativel"),
    }
    for registro in despesas:
        for campo_detectado, campo_valor, campo_compativel in campos.values():
            registro.setdefault(campo_detectado, False)
            registro.setdefault(campo_valor, None)
            registro.setdefault(campo_compativel, None)

    vinculados: dict[int, dict[str, list[dict]]] = {
        id(registro): {"comprovante_pagamento": [], "boleto": []}
        for registro in despesas
    }
    inconclusivos: dict[int, set[str]] = {id(registro): set() for registro in despesas}

    for tipo_apoio, documento in documentos_apoio:
        valor_apoio = normalizar_numero_float(documento.get("valor_total"))
        correspondencias = [
            registro
            for registro in despesas
            if _valores_monetarios_iguais(registro.get("valor_total"), valor_apoio) is True
        ]
        if len(correspondencias) == 1:
            destino = correspondencias[0]
            vinculados[id(destino)][tipo_apoio].append(documento)
        elif len(despesas) == 1:
            vinculados[id(despesas[0])][tipo_apoio].append(documento)
        else:
            candidatos = correspondencias if correspondencias else despesas
            for candidato in candidatos:
                inconclusivos[id(candidato)].add(tipo_apoio)

    for registro in despesas:
        docs_vinculados = vinculados[id(registro)]
        for tipo_apoio, (campo_detectado, campo_valor, campo_compativel) in campos.items():
            documentos = docs_vinculados[tipo_apoio]
            if documentos:
                valores = [normalizar_numero_float(doc.get("valor_total")) for doc in documentos]
                valor_apoio = (
                    round(sum(valor for valor in valores if valor is not None), 2)
                    if all(valor is not None for valor in valores)
                    else None
                )
                registro[campo_detectado] = True
                registro[campo_valor] = valor_apoio
                compativel = _valores_monetarios_iguais(
                    registro.get("valor_total"), valor_apoio
                )
                registro[campo_compativel] = compativel
                if compativel is False:
                    rotulo = "Comprovante de pagamento" if tipo_apoio == "comprovante_pagamento" else "Boleto"
                    _adicionar_alerta_registro(
                        registro,
                        f"Valor do {rotulo.lower()} diverge do valor da nota",
                    )
                elif compativel is None:
                    rotulo = "comprovante de pagamento" if tipo_apoio == "comprovante_pagamento" else "boleto"
                    _adicionar_alerta_registro(
                        registro,
                        f"Não foi possível comparar o valor do {rotulo} com o da nota",
                    )
            if tipo_apoio in inconclusivos[id(registro)]:
                if not documentos:
                    registro[campo_detectado] = None
                rotulo = "Comprovante de pagamento" if tipo_apoio == "comprovante_pagamento" else "Boleto"
                _adicionar_alerta_registro(
                    registro,
                    f"{rotulo} encontrado, mas não associado a uma nota de forma única pelo valor",
                )

    if not despesas and documentos_apoio:
        for tipo_apoio, documento in documentos_apoio:
            registro_apoio = dict(documento)
            valor_apoio = normalizar_numero_float(registro_apoio.get("valor_total"))
            registro_apoio["valor_total"] = None
            if tipo_apoio == "comprovante_pagamento":
                registro_apoio["comprovante_pagamento_detectado"] = True
                registro_apoio["valor_comprovante_pagamento"] = valor_apoio
                registro_apoio["comprovante_valor_compativel"] = None
                registro_apoio["boleto_detectado"] = False
                registro_apoio["valor_boleto"] = None
                registro_apoio["boleto_valor_compativel"] = None
            else:
                registro_apoio["comprovante_pagamento_detectado"] = False
                registro_apoio["valor_comprovante_pagamento"] = None
                registro_apoio["comprovante_valor_compativel"] = None
                registro_apoio["boleto_detectado"] = True
                registro_apoio["valor_boleto"] = valor_apoio
                registro_apoio["boleto_valor_compativel"] = None
            registro_apoio["status"] = "REVISAR"
            _adicionar_alerta_registro(
                registro_apoio,
                "Documento de apoio sem nota fiscal correspondente; valor não somado ao total",
            )
            despesas.append(registro_apoio)

    return despesas


def auditar_dados(
    dados: dict,
    data_base_diarias: Optional[str] = None,
) -> tuple[str, str]:
    alertas: list[str] = []

    if not dados.get("numero_nota"):
        alertas.append("Sem número da nota")

    data_raw = dados.get("data_emissao")
    if not data_raw:
        alertas.append("Sem data")
    elif parse_data_br(data_raw) is None:
        alertas.append(f"Data inválida ({data_raw})")

    hora_raw = dados.get("hora_emissao")
    if hora_raw and not validar_hora_str(hora_raw):
        alertas.append(f"Hora inválida ({hora_raw})")

    valor = normalizar_numero_float(dados.get("valor_total"))
    if valor is None or valor <= 0:
        alertas.append("Valor total ausente ou zerado")

    cnpj_em = limpar_digitos(dados.get("cnpj_empresa") or dados.get("cnpj_emitente"))
    if not cnpj_em:
        alertas.append("CNPJ empresa ausente")
    elif not validar_cnpj(cnpj_em):
        alertas.append("CNPJ empresa inválido")

    # Valida CPF do motorista apenas quando vier completo (11 dígitos); CPF parcial (ex: 4 dígitos) é aceito
    cpf_mot_raw = dados.get("cpf_motorista") or ""
    cpf_mot_dig = limpar_digitos(cpf_mot_raw)
    if cpf_mot_dig and len(cpf_mot_dig) == 11 and "*" not in cpf_mot_raw:
        if not validar_cpf(cpf_mot_dig):
            alertas.append("CPF motorista inválido")

    dest_dig = limpar_digitos(dados.get("cnpj_cpf_destinatario"))
    if dest_dig:
        if len(dest_dig) == 14 and not validar_cnpj(dest_dig):
            alertas.append("CNPJ destinatário inválido")
        elif len(dest_dig) == 11 and not validar_cpf(dest_dig):
            alertas.append("CPF destinatário inválido")
        elif len(dest_dig) not in (11, 14):
            alertas.append("CNPJ/CPF destinatário com tamanho inválido")

    categoria = dados.get("categoria")
    if categoria == "diarias" and data_base_diarias and _eh_nota_fiscal(dados):
        data_base = parse_data_br(data_base_diarias)
        data_emissao = parse_data_br(data_raw)
        if data_base is None:
            alertas.append(f"Data base inválida ({data_base_diarias})")
        elif data_emissao is not None and data_emissao < data_base:
            alertas.append(
                "Data da nota/cupom é anterior à data base "
                f"({data_base.strftime('%d/%m/%Y')})"
            )

    if categoria == "comissao":
        if dest_dig != CNPJ_INSTITUTO_MARIA_SCHMITT:
            alertas.append(
                "Destinatário não confirmado como Instituto Maria Schmitt "
                "(CNPJ 28.750.530/0073-36)"
            )
        nome_destinatario = unicodedata.normalize(
            "NFKD", str(dados.get("razao_social_destinatario") or "")
        ).encode("ascii", "ignore").decode("ascii").casefold()
        if "instituto maria schmitt" not in nome_destinatario:
            alertas.append("Razão social do destinatário não confirmada como Instituto Maria Schmitt")
        if not _endereco_e_rua_marques_guimaraes(dados.get("local_entrega")):
            alertas.append("Endereço de entrega não confirmado como Rua Marques Guimarães")
    elif categoria in ("adiantamento", "diarias") and not dados.get("nome_funcionario"):
        alertas.append("Nome do funcionário/servidor não identificado")

    if categoria != "diarias":
        if dados.get("carimbo_detectado") is not True:
            alertas.append(
                "Carimbo não identificado" if dados.get("carimbo_detectado") is False
                else "Presença de carimbo inconclusiva"
            )
        if dados.get("assinatura_detectada") is not True:
            alertas.append(
                "Assinatura não identificada" if dados.get("assinatura_detectada") is False
                else "Presença de assinatura inconclusiva"
            )
        status_carimbo_modelo = dados.get("status_carimbo_modelo")
        if status_carimbo_modelo == "DIFERENTE":
            alertas.append("Carimbo divergente dos modelos cadastrados")
        elif status_carimbo_modelo == "INCONCLUSIVO":
            alertas.append("Correspondência do carimbo com os modelos inconclusiva")

    chave_dig = limpar_digitos(dados.get("chave_acesso"))
    if chave_dig:
        if len(chave_dig) == 44:
            if not validar_chave_acesso_nfe(chave_dig):
                alertas.append("Chave de acesso com dígito verificador inválido")
            elif cnpj_em and chave_dig[6:20] != cnpj_em:
                alertas.append("CNPJ da chave de acesso diverge da empresa")
        elif len(chave_dig) != 50:
            alertas.append(f"Chave de acesso com {len(chave_dig)} dígitos (esperado 44)")

    if alertas:
        return "REVISAR", "; ".join(alertas)
    return "OK", ""


def avaliar_prestacao_diarias(
    registros: list[dict],
    data_base_diarias: Optional[str],
    numero_diarias: Optional[int],
) -> dict[str, Any]:
    if not data_base_diarias or not numero_diarias:
        return {
            "status": "INCONCLUSIVO",
            "mensagem": "Informe a data inicial e o número de diárias para gerar o parecer.",
        }

    data_base = parse_data_br(data_base_diarias)
    if data_base is None:
        return {
            "status": "INCONCLUSIVO",
            "mensagem": "A data inicial informada é inválida; não foi possível avaliar as notas.",
        }

    notas = [
        registro
        for registro in registros
        if registro.get("categoria") == "diarias"
        and not registro.get("duplicada")
        and _eh_nota_fiscal(registro)
    ]
    if not notas:
        return {
            "status": "INCONCLUSIVO",
            "mensagem": (
                f"Foram informadas {numero_diarias} diárias, mas nenhuma nota ou cupom fiscal "
                "foi identificado para comparar."
            ),
        }

    anteriores = [
        registro
        for registro in notas
        if (emissao := parse_data_br(registro.get("data_emissao"))) is not None
        and emissao < data_base
    ]
    posteriores = [
        registro
        for registro in notas
        if (emissao := parse_data_br(registro.get("data_emissao"))) is not None
        and emissao >= data_base
    ]
    sem_data = [
        registro for registro in notas
        if parse_data_br(registro.get("data_emissao")) is None
    ]
    erros_leitura = sum(1 for registro in registros if registro.get("status") == "ERRO")
    periodo = data_base.strftime("%d/%m/%Y")
    contexto = (
        f"Foram informadas {numero_diarias} diárias. "
        f"Para atender ao mínimo, cada nota/cupom deve ter emissão em {periodo} ou depois, "
        "sem data final."
    )

    if sem_data or erros_leitura:
        detalhes = []
        if sem_data:
            detalhes.append(f"{len(sem_data)} nota(s)/cupom(ns) sem data válida")
        if erros_leitura:
            detalhes.append(f"{erros_leitura} arquivo(s) com falha de leitura")
        return {
            "status": "INCONCLUSIVO",
            "mensagem": (
                f"Não foi possível verificar todos os documentos: {', '.join(detalhes)}. "
                f"Foram confirmadas {len(posteriores)} nota(s)/cupom(ns) únicos "
                f"em {periodo} ou depois. "
                f"{contexto}"
            ),
            "notas_avaliadas": len(notas),
            "notas_validas_periodo": len(posteriores),
            "notas_anteriores": len(anteriores),
            "notas_sem_data": len(sem_data),
        }

    if len(posteriores) < numero_diarias:
        return {
            "status": "NAO_CONFORME",
            "mensagem": (
                f"Foram informadas {numero_diarias} diárias, mas apenas "
                f"{len(posteriores)} nota(s)/cupom(ns) único(s) têm emissão em "
                f"{periodo} ou depois. Documentos anteriores à data-base "
                f"({len(anteriores)}) não entram na contagem. {contexto}"
            ),
            "notas_avaliadas": len(notas),
            "notas_validas_periodo": len(posteriores),
            "notas_anteriores": len(anteriores),
            "notas_sem_data": 0,
        }

    observacao_anteriores = (
        f" {len(anteriores)} documento(s) anterior(es) à data-base não entraram na contagem."
        if anteriores
        else ""
    )
    return {
        "status": "CONFORME",
        "mensagem": (
            f"Foram encontradas {len(posteriores)} nota(s)/cupom(ns) único(s) com emissão "
            f"em {periodo} ou depois, atendendo ao mínimo de {numero_diarias} diárias."
            f"{observacao_anteriores} {contexto}"
        ),
        "notas_avaliadas": len(notas),
        "notas_validas_periodo": len(posteriores),
        "notas_anteriores": len(anteriores),
        "notas_sem_data": 0,
    }


def marcar_duplicidades(registros: list[dict]) -> None:
    """Marca duplicatas no lote sem removê-las dos registros de auditoria."""
    grupos: list[list[int]] = []
    grupos_por_chave: dict[str, int] = {}
    grupos_por_nota: dict[tuple[str, str, str], list[int]] = {}
    prefixos_alerta_duplicidade = (
        "Chave duplicada com ",
        "Nota duplicada com ",
        "Duplicata não contabilizada; ",
    )

    def limpar_alerta_duplicidade(registro: dict) -> None:
        alertas = str(registro.get("alertas_auditoria") or "")
        partes = [
            parte.strip()
            for parte in alertas.split(";")
            if parte.strip()
            and not parte.strip().startswith(prefixos_alerta_duplicidade)
        ]
        registro["alertas_auditoria"] = "; ".join(partes)

    def dados_compativeis(a: dict, b: dict) -> bool:
        chave_a = chave_primaria(a)
        chave_b = chave_primaria(b)
        if chave_a and chave_b and chave_a != chave_b:
            return False
        data_a = parse_data_br(a.get("data_emissao"))
        data_b = parse_data_br(b.get("data_emissao"))
        if data_a is not None and data_b is not None and data_a != data_b:
            return False
        return _valores_monetarios_iguais(a.get("valor_total"), b.get("valor_total")) is not False

    def chave_primaria(registro: dict) -> str:
        chave = limpar_digitos(registro.get("chave_acesso"))
        if (len(chave) == 44 and validar_chave_acesso_nfe(chave)) or len(chave) == 50:
            return chave
        return ""

    def pontuacao(registro: dict) -> tuple[int, int]:
        ignorar = {
            "arquivo",
            "caminho_origem",
            "caminho_atual",
            "pagina_inicial",
            "pagina_final",
            "paginas_ref",
            "modelo_usado",
            "status",
            "alertas_auditoria",
            "duplicada",
            "db_id",
        }
        preenchidos = sum(
            1
            for chave, valor in registro.items()
            if not chave.startswith("_")
            and chave not in ignorar
            and valor not in (None, "", 0)
        )
        return preenchidos, int(registro.get("status") == "OK")

    for registro in registros:
        registro["duplicada"] = False
        limpar_alerta_duplicidade(registro)

    for indice, registro in enumerate(registros):
        if registro.get("status") == "ERRO" or _tipo_documento_apoio(registro):
            continue
        if not _eh_nota_fiscal(registro):
            continue

        chave = chave_primaria(registro)
        chave_primaria_registro = chave
        cnpj = limpar_digitos(registro.get("cnpj_empresa") or registro.get("cnpj_emitente"))
        numero = str(registro.get("numero_nota") or "").strip()
        if numero.isdigit():
            numero = numero.lstrip("0") or "0"
        else:
            numero = numero.casefold()
        serie = str(registro.get("serie") or "").strip().casefold()
        assinatura_nota = (
            (cnpj, numero, serie)
            if len(cnpj) == 14 and validar_cnpj(cnpj) and numero
            else None
        )

        grupo_idx = (
            grupos_por_chave.get(chave_primaria_registro)
            if chave_primaria_registro
            else None
        )
        if grupo_idx is None and assinatura_nota:
            candidatos = [
                candidato
                for candidato in grupos_por_nota.get(assinatura_nota, [])
                if all(
                    dados_compativeis(registro, registros[membro])
                    for membro in grupos[candidato]
                )
            ]
            if len(candidatos) == 1:
                grupo_idx = candidatos[0]

        if grupo_idx is None:
            grupo_idx = len(grupos)
            grupos.append([])

        grupos[grupo_idx].append(indice)
        if chave_primaria_registro:
            grupos_por_chave.setdefault(chave_primaria_registro, grupo_idx)
        if assinatura_nota:
            grupos_nota = grupos_por_nota.setdefault(assinatura_nota, [])
            if grupo_idx not in grupos_nota:
                grupos_nota.append(grupo_idx)

    for grupo in grupos:
        if len(grupo) < 2:
            continue
        indice_principal = max(grupo, key=lambda idx: pontuacao(registros[idx]))
        principal = registros[indice_principal]
        etiqueta_principal = str(principal.get("arquivo") or "registro principal")
        if principal.get("paginas_ref"):
            etiqueta_principal += f" (pág. {principal['paginas_ref']})"

        for indice in grupo:
            if indice == indice_principal:
                continue
            duplicata = registros[indice]
            duplicata["duplicada"] = True
            mensagem = f"Duplicata não contabilizada; documento principal: {etiqueta_principal}"
            alertas = str(duplicata.get("alertas_auditoria") or "")
            duplicata["alertas_auditoria"] = f"{alertas}; {mensagem}" if alertas else mensagem


# ==============================================================================
# CONTROLE DE COTA, RATE LIMIT E FALLBACK ENTRE MODELOS
# ==============================================================================
def _classificar_erro_api(exc: Exception) -> tuple[str, float]:
    msg = str(exc)
    upper = msg.upper()

    if any(c in upper for c in ("API_KEY_INVALID", "PERMISSION_DENIED", "UNAUTHENTICATED", "401", "403")):
        return "auth", 0.0

    if "404" in upper or "NOT_FOUND" in upper:
        return "not_found", 0.0

    delay = 0.0
    m1 = re.search(r"retryDelay['\"]?\s*:\s*['\"](\d+(?:\.\d+)?)s", msg)
    m2 = re.search(r"retry in (\d+(?:\.\d+)?)s", msg, re.IGNORECASE)
    if m1:
        delay = float(m1.group(1))
    elif m2:
        delay = float(m2.group(1))

    if "429" in upper or "RESOURCE_EXHAUSTED" in upper:
        if "PERDAY" in upper or "PER_DAY" in upper or ("DAY" in upper and delay > 120):
            return "quota_diaria", delay
        return "rate_limit", max(delay, 12.0)

    if (
        "503" in upper
        or "504" in upper
        or "500" in upper
        or "UNAVAILABLE" in upper
        or "HIGH DEMAND" in upper
        or "DEADLINE_EXCEEDED" in upper
        or "TIMED OUT" in upper
        or "TIMEOUT" in upper
    ):
        return "indisponivel", 45.0

    return "outro", 2.0


class ControladorModelos:
    """Coordena fallback entre modelos, prioridade dinâmica por saúde e espaçamento."""

    def __init__(
        self,
        modelo_inicial: str = MODELO_GEMINI,
        usar_fallback: bool = True,
        intervalo_seg: float = 0.5,
    ) -> None:
        ordem = [modelo_inicial]
        if usar_fallback:
            for m in MODELOS_FALLBACK:
                if m not in ordem:
                    ordem.append(m)
        self.modelos = ordem
        self.intervalo_seg = max(0.0, float(intervalo_seg))
        self._lock = threading.Lock()
        self._bloqueados: set[str] = set()
        self._cooldown_ate: dict[str, float] = {}
        self._ultimo_envio: dict[str, float] = {}

    def obter_modelo_e_aguardar(self, ignorar: Optional[set[str]] = None) -> tuple[Optional[str], float]:
        ignorar = ignorar or set()
        while True:
            espera_necessaria = 0.0

            with self._lock:
                agora = time.monotonic()
                candidatos = [
                    m for m in self.modelos
                    if m not in self._bloqueados and m not in ignorar
                ]
                if not candidatos:
                    candidatos = [m for m in self.modelos if m not in self._bloqueados]
                if not candidatos:
                    return None, 0.0

                prontos = [m for m in candidatos if self._cooldown_ate.get(m, 0.0) <= agora]
                if prontos:
                    # Escolhe o primeiro pronto cujo intervalo já venceu; se vários estão livres, distribui carga
                    livres_agora = [
                        m for m in prontos
                        if (self._ultimo_envio.get(m, 0.0) + self.intervalo_seg) <= agora
                    ]
                    if livres_agora:
                        escolhido = min(livres_agora, key=lambda m: self._ultimo_envio.get(m, 0.0))
                        self._ultimo_envio[escolhido] = agora
                        return escolhido, 0.0

                    proximo = min(prontos, key=lambda m: self._ultimo_envio.get(m, 0.0))
                    espera_necessaria = max(0.05, (self._ultimo_envio.get(proximo, 0.0) + self.intervalo_seg) - agora)
                else:
                    proximo = min(candidatos, key=lambda m: self._cooldown_ate.get(m, 0.0))
                    espera_necessaria = max(0.5, self._cooldown_ate[proximo] - agora)

            if espera_necessaria > 90.0:
                return None, espera_necessaria
            time.sleep(min(espera_necessaria, 10.0))

    def registrar_sucesso(self, modelo: str) -> None:
        with self._lock:
            self._cooldown_ate.pop(modelo, None)

    def registrar_bloqueio_definitivo(self, modelo: str, motivo: str) -> None:
        with self._lock:
            if modelo not in self._bloqueados:
                self._bloqueados.add(modelo)
                logger.warning(f"Modelo {modelo} desativado para este lote ({motivo}).")

    def registrar_cooldown(self, modelo: str, segundos: float) -> None:
        with self._lock:
            ate = time.monotonic() + min(max(segundos, 1.0), 75.0)
            atual = self._cooldown_ate.get(modelo, 0.0)
            if ate > atual:
                self._cooldown_ate[modelo] = ate
            # Move o modelo instável para o final da preferência para não atrasar as próximas notas
            if modelo in self.modelos and len(self.modelos) > 1:
                self.modelos.remove(modelo)
                self.modelos.append(modelo)


# ==============================================================================
# LEITURA MULTI-PÁGINA DE PDF E CHAMADA À IA
# ==============================================================================
def mover_arquivo_unico(origem: Path, pasta_destino: Path) -> Path:
    pasta_destino.mkdir(parents=True, exist_ok=True)
    destino = pasta_destino / origem.name
    if destino.exists():
        stem = origem.stem
        suffix = origem.suffix
        contador = 1
        while True:
            candidato = pasta_destino / f"{stem}_{contador}{suffix}"
            if not candidato.exists():
                destino = candidato
                break
            contador += 1
    shutil.move(str(origem), str(destino))
    return destino


def _extrair_lista_resposta(response: Any) -> list[dict]:
    parsed = getattr(response, "parsed", None)
    if parsed is not None:
        if isinstance(parsed, ExtracaoDocumentoSchema):
            return [n.model_dump() for n in parsed.notas]
        if isinstance(parsed, BaseModel):
            dumped = parsed.model_dump()
            if "notas" in dumped:
                return list(dumped["notas"])
            return [dumped]
        if isinstance(parsed, dict):
            if "notas" in parsed and isinstance(parsed["notas"], list):
                return parsed["notas"]
            return [parsed]

    texto = getattr(response, "text", None)
    if not texto or not str(texto).strip():
        raise ValueError("Resposta vazia retornada pelo modelo Gemini.")
    data = json.loads(texto)
    if isinstance(data, dict) and isinstance(data.get("notas"), list):
        return data["notas"]
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        return [data]
    return []


def _extrair_texto_puro_paginas(paginas: list[Any]) -> Optional[str]:
    """
    Se todas as páginas do bloco forem texto digital puro (sem imagens embutidas e >= 150 chars/pág),
    retorna texto estruturado por página para leitura 5x mais rápida sem perda visual.
    """
    partes: list[str] = []
    for idx_rel, pg in enumerate(paginas, start=1):
        try:
            if len(pg.images) > 0:
                return None
            txt = (pg.extract_text() or "").strip()
            if len(txt) < 150:
                return None
            partes.append(f"--- PÁGINA {idx_rel} ---\n{txt}")
        except Exception:
            return None
    return "\n\n".join(partes)


def _gerar_blocos_pdf(
    caminho: Path,
) -> tuple[Iterator[tuple[Optional[bytes], Optional[str], int, int]], int]:
    """
    Gera blocos sob demanda para evitar manter todas as cópias parciais do PDF na memória.
    Retorna o iterador de (bytes_pdf, texto_puro, pagina_inicial_real, total_paginas_pdf)
    e a quantidade total de blocos.
    """
    conteudo_bruto = caminho.read_bytes()
    try:
        reader = PdfReader(io.BytesIO(conteudo_bruto))
        total_paginas = len(reader.pages)
    except Exception:
        return iter([(conteudo_bruto, None, 1, 1)]), 1

    if total_paginas <= PAGINAS_DIRETO_MAX:
        texto_puro = _extrair_texto_puro_paginas(list(reader.pages))
        return iter([(conteudo_bruto, texto_puro, 1, total_paginas)]), 1

    passo = max(1, PAGINAS_POR_BLOCO - SOBREPOSICAO_PAGINAS)
    total_blocos = (
        max(0, total_paginas - PAGINAS_POR_BLOCO) + passo - 1
    ) // passo + 1

    def iterar_blocos() -> Iterator[tuple[Optional[bytes], Optional[str], int, int]]:
        inicio = 0
        while inicio < total_paginas:
            fim = min(inicio + PAGINAS_POR_BLOCO, total_paginas)
            sub_paginas = [reader.pages[idx] for idx in range(inicio, fim)]
            texto_puro = _extrair_texto_puro_paginas(sub_paginas)
            writer = PdfWriter()
            for pagina in sub_paginas:
                writer.add_page(pagina)
            buffer = io.BytesIO()
            writer.write(buffer)
            yield buffer.getvalue(), texto_puro, inicio + 1, total_paginas
            if fim >= total_paginas:
                break
            inicio += passo

    return iterar_blocos(), total_blocos


def _chamar_gemini_parte(
    client: genai.Client,
    conteudo_bytes: Optional[bytes],
    texto_puro: Optional[str],
    mime_type: str,
    prompt: str,
    controlador: ControladorModelos,
    nome_log: str,
    modelos_carimbo: Optional[list[tuple[bytes, str]]] = None,
) -> tuple[list[dict], str]:
    ultimo_erro = None
    modelos_tentados: set[str] = set()
    max_tentativas = max(MAX_TENTATIVAS, len(controlador.modelos) + 2)
    usar_thinking_minimal = True

    for tentativa in range(1, max_tentativas + 1):
        modelo_atual, _ = controlador.obter_modelo_e_aguardar(modelos_tentados)
        if not modelo_atual:
            raise RuntimeError(
                "Cota diária ou limite de requisições atingido em todos os modelos disponíveis. "
                "Aguarde a renovação da cota, reduza o lote ou ative o faturamento no Google AI Studio."
            )

        uploaded_file = None
        try:
            if texto_puro is not None:
                conteudos_req: list[Any] = [f"{prompt}\n\nCONTEÚDO EXTRAÍDO DO PDF:\n{texto_puro}"]
            else:
                conteudos_req = []
            if conteudo_bytes is not None:
                assert conteudo_bytes is not None
                if len(conteudo_bytes) > LIMITE_BYTES_INLINE:
                    uploaded_file = client.files.upload(
                        file=io.BytesIO(conteudo_bytes),
                        config={"mime_type": mime_type},
                    )
                    conteudo_parte: Any = uploaded_file
                else:
                    conteudo_parte = types.Part.from_bytes(
                        data=conteudo_bytes, mime_type=mime_type
                    )
                conteudos_req = [conteudo_parte, prompt]
                if texto_puro is not None:
                    conteudos_req = [
                        conteudo_parte,
                        f"{prompt}\n\nTEXTO EXTRAÍDO DO PDF:\n{texto_puro}",
                    ]
            elif texto_puro is not None:
                conteudos_req[0] = f"{prompt}\n\nCONTEÚDO EXTRAÍDO DO PDF:\n{texto_puro}"

            for imagem_modelo, mime_modelo in modelos_carimbo or []:
                conteudos_req.append(
                    types.Part.from_bytes(data=imagem_modelo, mime_type=mime_modelo)
                )

            cfg_kwargs: dict[str, Any] = {
                "response_mime_type": "application/json",
                "response_schema": ExtracaoDocumentoSchema,
                "temperature": 0.0,
                "max_output_tokens": 16384,
            }
            if usar_thinking_minimal:
                cfg_kwargs["thinking_config"] = types.ThinkingConfig(thinking_level="MINIMAL")

            response = client.models.generate_content(
                model=modelo_atual,
                contents=conteudos_req,
                config=types.GenerateContentConfig(**cfg_kwargs),
            )

            itens = _extrair_lista_resposta(response)
            controlador.registrar_sucesso(modelo_atual)
            return itens, modelo_atual

        except Exception as exc:
            msg_upper = str(exc).upper()
            if usar_thinking_minimal and "THINKING" in msg_upper and ("400" in msg_upper or "INVALID_ARGUMENT" in msg_upper):
                usar_thinking_minimal = False
                continue

            ultimo_erro = f"[{modelo_atual}] {exc}"
            tipo_erro, delay_sugerido = _classificar_erro_api(exc)
            logger.warning(
                f"Tentativa {tentativa}/{max_tentativas} falhou para {nome_log} ({modelo_atual}): {exc}"
            )

            if tipo_erro == "auth":
                raise RuntimeError(ultimo_erro) from exc
            if tipo_erro in ("not_found", "quota_diaria"):
                controlador.registrar_bloqueio_definitivo(modelo_atual, tipo_erro)
                modelos_tentados.add(modelo_atual)
                continue
            if tipo_erro == "rate_limit":
                controlador.registrar_cooldown(modelo_atual, delay_sugerido + 1.5)
                modelos_tentados.add(modelo_atual)
                continue
            if tipo_erro == "indisponivel":
                controlador.registrar_cooldown(modelo_atual, delay_sugerido)
                modelos_tentados.add(modelo_atual)
                continue

            time.sleep(0.8 + random.uniform(0.1, 0.5))
        finally:
            if uploaded_file is not None:
                try:
                    client.files.delete(name=uploaded_file.name)
                except Exception:
                    pass

    raise RuntimeError(ultimo_erro or "Falha desconhecida ao consultar o modelo Gemini.")


def _deduplicar_notas_blocos(notas: list[dict]) -> list[dict]:
    """Remove apenas releituras da mesma nota na página sobreposta entre blocos."""
    unicas: list[dict] = []
    vistas: dict[tuple, int] = {}

    def _score(d: dict) -> tuple[int, int]:
        ok_bonus = 1 if d.get("status") == "OK" else 0
        preenchidos = sum(1 for k, v in d.items() if not k.startswith("_") and v not in (None, "", 0))
        return (ok_bonus, preenchidos)

    for nota in notas:
        bloco_idx = nota.get("_bloco_idx")
        papel_documento = _tipo_documento_apoio(nota) or "despesa"
        chave = limpar_digitos(nota.get("chave_acesso"))
        cnpj = limpar_digitos(nota.get("cnpj_empresa"))
        num = str(nota.get("numero_nota") or "").strip().lstrip("0")
        val = nota.get("valor_total")
        data_s = str(nota.get("data_emissao") or "").strip()
        serie = str(nota.get("serie") or "").strip().casefold()

        if chave and len(chave) >= 20:
            assinatura: tuple = ("chave", papel_documento, chave)
        elif cnpj and num:
            assinatura = ("nota", papel_documento, cnpj, num, serie, data_s, val)
        else:
            assinatura = (
                "pagina",
                papel_documento,
                nota.get("pagina_inicial"),
                num,
                val,
                data_s,
                str(nota.get("razao_social_emitente") or "").strip(),
            )

        assinatura_pagina = (assinatura, nota.get("pagina_inicial"))
        idx_existente = vistas.get(assinatura_pagina)
        if idx_existente is not None and unicas[idx_existente].get("_bloco_idx") == bloco_idx:
            idx_existente = None

        if idx_existente is not None:
            if _score(nota) > _score(unicas[idx_existente]):
                unicas[idx_existente] = nota
        else:
            novo_idx = len(unicas)
            vistas[assinatura_pagina] = novo_idx
            unicas.append(nota)

    for item in unicas:
        item.pop("_bloco_idx", None)

    return unicas


def processar_arquivo(
    client: genai.Client,
    caminho: Path,
    modelo: str = MODELO_GEMINI,
    controlador: Optional[ControladorModelos] = None,
    categoria: Optional[str] = None,
    modelos_carimbo: Optional[list[Path]] = None,
    data_base_diarias: Optional[str] = None,
    block_progress_cb: Optional[Callable[[str, int, int], None]] = None,
) -> list[dict]:
    ext = caminho.suffix.lower()
    if ext not in EXTENSOES_SUPORTADAS:
        return [
            {
                "arquivo": caminho.name,
                "caminho_origem": str(caminho),
                "status": "ERRO",
                "alertas_auditoria": f"Extensão não suportada: {ext}",
            }
        ]

    if controlador is None:
        controlador = ControladorModelos(modelo_inicial=modelo)

    mime_type = EXTENSOES_SUPORTADAS[ext]

    try:
        imagens_modelo = [
            (
                p.read_bytes(),
                EXTENSOES_SUPORTADAS[p.suffix.lower()],
            )
            for p in (modelos_carimbo or [])
            if categoria != "diarias"
            and p.is_file()
            and p.suffix.lower() in EXTENSOES_SUPORTADAS
        ]
        if ext == ".pdf":
            blocos, total_blocos = _gerar_blocos_pdf(caminho)
        else:
            blocos = iter([(caminho.read_bytes(), None, 1, 1)])
            total_blocos = 1
    except Exception as exc:
        return [
            {
                "arquivo": caminho.name,
                "caminho_origem": str(caminho),
                "status": "ERRO",
                "alertas_auditoria": f"Erro ao ler arquivo local: {exc}",
            }
        ]

    notas_coletadas: list[dict] = []
    try:
        for idx_bloco, (bloco_bytes, texto_puro, pag_offset, total_pags) in enumerate(blocos, start=1):
            if block_progress_cb:
                block_progress_cb(caminho.name, idx_bloco, total_blocos)
            regras_prompt = [
                "Nunca invente dados; se estiver ilegível ou ausente, retorne null.",
                "Informe `pagina_inicial` e `pagina_final` (relativas às páginas deste envio, iniciando em 1).",
                "Converta datas para DD/MM/AAAA e extraia `hora_emissao` (HH:MM ou HH:MM:SS) se presente.",
                "Em `valor_total`, extraia o valor total da nota, do boleto ou do comprovante "
                "(conforme o documento); em `valor_iss_icms`, extraia o imposto da nota. Use número "
                "decimal puro (ex: 1250.50). Não some valores de documentos diferentes.",
                "Em `cnpj_empresa` (CNPJ do emitente), `cnpj_cpf_destinatario` e `chave_acesso`, extraia apenas os números.",
                "Extraia `municipio_empresa` (Município e UF do emitente).",
                "Para `cpf_motorista` e `nome_motorista`: procure por motorista, condutor, portador ou CPF/nome citado nas observações, "
                "dados adicionais ou rodapé. Se não houver CPF completo de 11 dígitos, extraia o CPF parcial "
                "(ex: apenas os 4 dígitos visíveis ou trecho mascarado) juntamente com o nome do motorista.",
                "Extraia `nome_funcionario` do servidor/funcionário responsável pela despesa, se constar; "
                "extraia `local_entrega` do endereço/local de entrega, sem confundir com o município do emitente. "
                "No fluxo Comissão, procure e copie com precisão o endereço de destino, especialmente a rua.",
                "Classifique comprovantes bancários, PIX, transferências e recibos de pagamento "
                "que acompanham uma nota como "
                "`Comprovante de pagamento`; classifique boletos e fichas de compensação como `Boleto`. "
                "Mantenha `Nota fiscal`, `Cupom fiscal`, `Recibo fiscal` e `Recibo de despesa` como "
                "documentos fiscais/da despesa. "
                "Para documentos de apoio, extraia em `valor_total` o valor pago ou cobrado mostrado no próprio documento.",
            ]
            if categoria != "diarias":
                regras_prompt.insert(
                    8,
                    "Verifique visualmente a presença de carimbo e assinatura manuscrita ou digital visível. "
                    "Retorne null quando a imagem não permitir conclusão, sem inferir assinatura apenas por nome impresso.",
                )
                regras_prompt.append(
                    "Se imagens de referência de carimbos forem anexadas após o documento, compare o carimbo "
                    "da nota visualmente com essas referências. Retorne null se não houver carimbo ou se a comparação "
                    "não for confiável. As referências não são páginas da nota."
                )

            prompt = (
                "Analise TODAS as páginas deste arquivo fiscal brasileiro, da página 1 até a última página enviada. "
                "Crie um item na lista `notas` para cada documento físico identificado, inclusive boletos "
                "e comprovantes de pagamento, usando `tipo_documento` para classificá-los claramente. "
                "Esses itens de apoio serão conciliados com a nota pelo código; não trate boleto ou "
                "comprovante como uma despesa/nota fiscal adicional.\n"
                "Regras obrigatórias:\n"
                + "\n".join(
                    f"{indice}) {regra}"
                    for indice, regra in enumerate(regras_prompt, start=1)
                )
            )

            nome_log = (
                f"{caminho.name} [bloco {idx_bloco}/{total_blocos}]"
                if total_blocos > 1
                else caminho.name
            )
            itens_brutos, modelo_usado = _chamar_gemini_parte(
                client=client,
                conteudo_bytes=bloco_bytes,
                texto_puro=texto_puro,
                mime_type=mime_type,
                prompt=prompt,
                controlador=controlador,
                nome_log=nome_log,
                modelos_carimbo=imagens_modelo,
            )

            for item in itens_brutos:
                # Ajusta numeração relativa do bloco para página real do PDF
                p_ini_rel = item.get("pagina_inicial")
                p_fim_rel = item.get("pagina_final")
                if p_ini_rel is not None:
                    try:
                        p_ini_real = pag_offset + int(p_ini_rel) - 1
                        item["pagina_inicial"] = max(1, min(total_pags, p_ini_real))
                    except (TypeError, ValueError):
                        item["pagina_inicial"] = pag_offset
                else:
                    item["pagina_inicial"] = pag_offset

                if p_fim_rel is not None:
                    try:
                        p_fim_real = pag_offset + int(p_fim_rel) - 1
                        item["pagina_final"] = max(item["pagina_inicial"], min(total_pags, p_fim_real))
                    except (TypeError, ValueError):
                        item["pagina_final"] = item["pagina_inicial"]
                else:
                    item["pagina_final"] = item["pagina_inicial"]

                reg = normalizar_registro(item)
                _aplicar_associacoes_aprendidas(reg)
                reg["categoria"] = categoria
                if categoria == "diarias":
                    reg["carimbo_detectado"] = None
                    reg["assinatura_detectada"] = None
                    reg["carimbo_modelo_correspondente"] = None
                    reg["status_carimbo_modelo"] = None
                elif imagens_modelo:
                    correspondencia = reg.get("carimbo_modelo_correspondente")
                    reg["status_carimbo_modelo"] = (
                        "CORRESPONDENTE" if correspondencia is True
                        else "DIFERENTE" if correspondencia is False
                        else "INCONCLUSIVO"
                    )
                else:
                    reg["status_carimbo_modelo"] = "MODELOS_NAO_CONFIGURADOS"
                status, alertas = auditar_dados(reg, data_base_diarias)
                reg["arquivo"] = caminho.name
                reg["caminho_origem"] = str(caminho)
                reg["modelo_usado"] = modelo_usado
                reg["status"] = status
                reg["alertas_auditoria"] = alertas
                reg["_bloco_idx"] = idx_bloco
                notas_coletadas.append(reg)

    except Exception as exc:
        if notas_coletadas:
            # Preserva o que já foi lido nos blocos anteriores e registra erro parcial
            notas_coletadas.append(
                {
                    "arquivo": caminho.name,
                    "caminho_origem": str(caminho),
                    "status": "ERRO",
                    "alertas_auditoria": f"Leitura interrompida em bloco posterior: {exc}",
                }
            )
            return consolidar_documentos_pagamento(_deduplicar_notas_blocos(notas_coletadas))
        return [
            {
                "arquivo": caminho.name,
                "caminho_origem": str(caminho),
                "status": "ERRO",
                "alertas_auditoria": f"Falha na leitura: {exc}",
            }
        ]

    if not notas_coletadas:
        return [
            {
                "arquivo": caminho.name,
                "caminho_origem": str(caminho),
                "pagina_inicial": 1,
                "pagina_final": 1,
                "paginas_ref": "1",
                "status": "REVISAR",
                "alertas_auditoria": "Nenhuma nota fiscal identificada nas páginas do documento",
            }
        ]

    return consolidar_documentos_pagamento(
        _deduplicar_notas_blocos(notas_coletadas)
    )


# ==============================================================================
# GERAÇÃO DA PLANILHA EXCEL PROFISSIONAL
# ==============================================================================
def gerar_excel(registros: list[dict], caminho_saida: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Notas Fiscais"

    colunas = [
        ("status", "Status"),
        ("duplicada", "Duplicata"),
        ("arquivo", "Arquivo"),
        ("paginas_ref", "Páginas"),
        ("tipo_documento", "Tipo"),
        ("numero_nota", "Número"),
        ("serie", "Série"),
        ("data_emissao", "Data Emissão"),
        ("hora_emissao", "Hora"),
        ("cpf_motorista", "CPF Motorista"),
        ("nome_motorista", "Nome Motorista"),
        ("nome_funcionario", "Nome Funcionário/Servidor"),
        ("cnpj_empresa", "CNPJ Vendedor (Empresa)"),
        ("razao_social_emitente", "Vendedor / Emitente"),
        ("municipio_empresa", "Município Empresa"),
        ("local_entrega", "Local da Entrega"),
        ("cnpj_cpf_destinatario", "CNPJ/CPF Comprador (Dest.)"),
        ("razao_social_destinatario", "Comprador / Destinatário"),
        ("categoria", "Categoria"),
        ("carimbo_detectado", "Carimbo Detectado"),
        ("assinatura_detectada", "Assinatura Detectada"),
        ("status_carimbo_modelo", "Correspondência do Carimbo"),
        ("comprovante_pagamento_detectado", "Comprovante de Pagamento"),
        ("valor_comprovante_pagamento", "Valor Comprovante (R$)"),
        ("comprovante_valor_compativel", "Comprovante Confere com Nota"),
        ("boleto_detectado", "Boleto Detectado"),
        ("valor_boleto", "Valor Boleto (R$)"),
        ("boleto_valor_compativel", "Boleto Confere com Nota"),
        ("descricao_resumida", "Descrição / Serviço"),
        ("valor_total", "Valor Total (R$)"),
        ("valor_iss_icms", "ISS / ICMS (R$)"),
        ("chave_acesso", "Chave de Acesso"),
        ("alertas_auditoria", "Observações / Alertas"),
    ]
    chaves_ordem = [c[0] for c in colunas]
    idx_col_valor = chaves_ordem.index("valor_total") + 1
    idx_col_imposto = chaves_ordem.index("valor_iss_icms") + 1
    idx_col_duplicada = chaves_ordem.index("duplicada") + 1
    idx_col_label_total = chaves_ordem.index("descricao_resumida") + 1

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    ok_fill = PatternFill("solid", fgColor="E2EFDA")
    rev_fill = PatternFill("solid", fgColor="FFF2CC")
    err_fill = PatternFill("solid", fgColor="FCE4D6")
    zebra_fill = PatternFill("solid", fgColor="F9FAFB")
    total_fill = PatternFill("solid", fgColor="EDF2F7")
    thin_side = Side(style="thin", color="D9D9D9")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    ws.append([titulo for _, titulo in colunas])
    for col_idx in range(1, len(colunas) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    ws.row_dimensions[1].height = 26

    for row_idx, reg in enumerate(registros, start=2):
        linha_valores = []
        for chave, _ in colunas:
            val = reg.get(chave)
            if chave == "cnpj_empresa" and not val:
                val = reg.get("cnpj_emitente")
            elif chave == "duplicada":
                val = "Sim" if reg.get("duplicada") else "Não"
            elif chave == "data_emissao":
                dt = parse_data_br(val)
                val = dt if dt is not None else val
            elif chave in (
                "valor_total",
                "valor_iss_icms",
                "valor_comprovante_pagamento",
                "valor_boleto",
            ):
                val = normalizar_numero_float(val)
            elif chave in (
                "comprovante_pagamento_detectado",
                "comprovante_valor_compativel",
                "boleto_detectado",
                "boleto_valor_compativel",
            ):
                val = "Sim" if val is True else "Não" if val is False else "Inconclusivo"
            linha_valores.append(val)

        ws.append(linha_valores)
        status = reg.get("status", "")

        for col_idx, (chave, _) in enumerate(colunas, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.border = border
            cell.alignment = Alignment(vertical="center")

            if row_idx % 2 == 1:
                cell.fill = zebra_fill

            if chave == "status":
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if status == "OK":
                    cell.fill = ok_fill
                elif status == "REVISAR":
                    cell.fill = rev_fill
                else:
                    cell.fill = err_fill

            elif chave in (
                "valor_total",
                "valor_iss_icms",
                "valor_comprovante_pagamento",
                "valor_boleto",
            ):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")

            elif chave == "data_emissao":
                if isinstance(cell.value, date):
                    cell.number_format = "DD/MM/YYYY"
                cell.alignment = Alignment(horizontal="center", vertical="center")

            elif chave in ("paginas_ref", "numero_nota", "serie", "hora_emissao"):
                cell.alignment = Alignment(horizontal="center", vertical="center")

            elif chave in ("descricao_resumida", "alertas_auditoria"):
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    ultima_linha = max(len(registros) + 1, 2)
    linha_total = len(registros) + 2

    if registros:
        for col_idx in range(1, len(colunas) + 1):
            c = ws.cell(row=linha_total, column=col_idx)
            c.fill = total_fill
            c.border = border

        lbl_cell = ws.cell(row=linha_total, column=idx_col_label_total, value="TOTAL GERAL:")
        lbl_cell.font = Font(bold=True)
        lbl_cell.alignment = Alignment(horizontal="right", vertical="center")

        for col_num in (idx_col_valor, idx_col_imposto):
            col_letra = get_column_letter(col_num)
            cell = ws.cell(row=linha_total, column=col_num)
            col_duplicada = get_column_letter(idx_col_duplicada)
            cell.value = (
                f'=SUMIF(${col_duplicada}$2:${col_duplicada}${ultima_linha},'
                f'"Não",{col_letra}2:{col_letra}{ultima_linha})'
            )
            cell.font = Font(bold=True)
            cell.number_format = "#,##0.00"
            cell.alignment = Alignment(horizontal="right", vertical="center")

        ws.auto_filter.ref = f"A1:{get_column_letter(len(colunas))}{ultima_linha}"

    ws.freeze_panes = "A2"

    max_row_largura = linha_total if registros else 1
    for col_idx, (chave, _) in enumerate(colunas, start=1):
        col_letra = get_column_letter(col_idx)
        tamanhos = []
        for r in range(1, max_row_largura + 1):
            val = ws.cell(row=r, column=col_idx).value
            if isinstance(val, date):
                tamanhos.append(10)
            elif isinstance(val, (int, float)):
                tamanhos.append(len(f"{val:,.2f}"))
            elif isinstance(val, str) and val.startswith("=SUM("):
                tamanhos.append(16)
            else:
                tamanhos.append(len(str(val or "")))
        max_len = max(tamanhos) if tamanhos else 12
        limite_max = 50 if chave in ("descricao_resumida", "alertas_auditoria", "chave_acesso") else 40
        ws.column_dimensions[col_letra].width = min(max(max_len + 4, 10), limite_max)

    ws_resumo = wb.create_sheet("Resumo")
    ws_resumo.append(["Métrica", "Valor"])
    for col_idx in (1, 2):
        c = ws_resumo.cell(row=1, column=col_idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    registros_contabilizados = [r for r in registros if not r.get("duplicada")]
    total_valor = sum(
        (normalizar_numero_float(r.get("valor_total")) or 0.0)
        for r in registros_contabilizados
    )
    total_impostos = sum(
        (normalizar_numero_float(r.get("valor_iss_icms")) or 0.0)
        for r in registros_contabilizados
    )

    linhas_resumo = [
        ("Total de notas extraídas", len(registros_contabilizados), "0"),
        ("Duplicatas ignoradas", len(registros) - len(registros_contabilizados), "0"),
        ("Status OK", sum(1 for r in registros_contabilizados if r.get("status") == "OK"), "0"),
        ("Para Revisão", sum(1 for r in registros_contabilizados if r.get("status") == "REVISAR"), "0"),
        ("Com Erro", sum(1 for r in registros_contabilizados if r.get("status") == "ERRO"), "0"),
        ("Soma Valor Total (R$)", total_valor, "R$ #,##0.00"),
        ("Soma ISS / ICMS (R$)", total_impostos, "R$ #,##0.00"),
    ]
    for r_idx, (metrica, val, num_fmt) in enumerate(linhas_resumo, start=2):
        ws_resumo.append([metrica, val])
        c1 = ws_resumo.cell(row=r_idx, column=1)
        c2 = ws_resumo.cell(row=r_idx, column=2)
        c1.border = border
        c2.border = border
        c2.number_format = num_fmt
        c2.alignment = Alignment(horizontal="right", vertical="center")

    ws_resumo.column_dimensions["A"].width = 34
    ws_resumo.column_dimensions["B"].width = 20

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho_saida)


# ==============================================================================
# EXECUÇÃO EM LOTE REUTILIZÁVEL (CLI E APP WEB)
# ==============================================================================
def processar_lote(
    arquivos: list[Path],
    max_workers: int = MAX_WORKERS,
    mover_arquivos: bool = True,
    modelo: str = MODELO_GEMINI,
    usar_fallback: bool = True,
    intervalo_seg: float = 0.5,
    pasta_processadas: Path = PASTA_PROCESSADAS,
    pasta_erros: Path = PASTA_ERROS,
    pasta_saida: Path = PASTA_SAIDA,
    progress_cb: Optional[Callable[[int, int, list[dict]], None]] = None,
    categoria: Optional[str] = None,
    modelos_carimbo: Optional[list[Path]] = None,
    data_base_diarias: Optional[str] = None,
    block_progress_cb: Optional[Callable[[str, int, int], None]] = None,
) -> tuple[list[dict], Path]:
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY não encontrada no arquivo .env.")

    if not arquivos:
        raise ValueError("Nenhum arquivo suportado informado para processamento.")

    logger.info(
        f"Iniciando processamento de {len(arquivos)} arquivo(s) (modelo={modelo}, fallback={usar_fallback}, workers={max_workers})..."
    )
    client = criar_cliente_gemini(api_key=api_key)
    controlador = ControladorModelos(
        modelo_inicial=modelo,
        usar_fallback=usar_fallback,
        intervalo_seg=intervalo_seg,
    )
    resultados: list[dict] = []

    workers = max(1, min(int(max_workers), len(arquivos)))
    with ThreadPoolExecutor(max_workers=workers) as executor:
        futuros = {
            executor.submit(
                processar_arquivo,
                client,
                arq,
                modelo,
                controlador,
                categoria,
                modelos_carimbo,
                data_base_diarias,
                block_progress_cb,
            ): arq
            for arq in arquivos
        }
        for i, futuro in enumerate(as_completed(futuros), start=1):
            itens = futuro.result()
            for item in itens:
                item.setdefault("categoria", categoria)
            resultados.extend(itens)
            logger.info(
                f"[{i}/{len(arquivos)}] {futuros[futuro].name} -> {len(itens)} nota(s) extraída(s)"
            )
            if progress_cb:
                progress_cb(i, len(arquivos), itens)

    resultados.sort(key=lambda x: (x.get("arquivo", ""), x.get("pagina_inicial") or 0))
    marcar_duplicidades(resultados)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    arquivo_excel = pasta_saida / f"notas_fiscais_{timestamp}.xlsx"
    gerar_excel(resultados, arquivo_excel)
    logger.info(f"Planilha finalizada com sucesso: {arquivo_excel}")

    # Move cada arquivo de origem após salvar o Excel; só vai para processadas/ se TODAS as notas dele estiverem OK
    if mover_arquivos:
        status_por_origem: dict[str, set[str]] = {}
        for res in resultados:
            orig = res.get("caminho_origem")
            if orig:
                status_por_origem.setdefault(orig, set()).add(res.get("status", "ERRO"))

        novos_caminhos: dict[str, Path] = {}
        for orig_str, conjunto_status in status_por_origem.items():
            origem = Path(orig_str)
            if not origem.exists():
                continue
            destino_dir = pasta_processadas if conjunto_status == {"OK"} else pasta_erros
            novos_caminhos[orig_str] = mover_arquivo_unico(origem, destino_dir)

        for res in resultados:
            orig_str = res.get("caminho_origem")
            if orig_str in novos_caminhos:
                res["caminho_atual"] = str(novos_caminhos[orig_str])
                res["pasta_atual"] = novos_caminhos[orig_str].parent.name

    return resultados, arquivo_excel


def main() -> None:
    if not os.getenv("GEMINI_API_KEY"):
        raise RuntimeError("GEMINI_API_KEY não encontrada no arquivo .env.")

    arquivos = sorted(
        p
        for p in PASTA_ENTRADA.iterdir()
        if p.is_file() and p.suffix.lower() in EXTENSOES_SUPORTADAS
    )

    if not arquivos:
        logger.info("Nenhum arquivo encontrado em 'entrada_notas'.")
        return

    resultados, arquivo_excel = processar_lote(arquivos)
    try:
        import database as db
        db.salvar_lote_e_notas(
            lote_id=f"cli_{datetime.now().strftime('%Y%m%d_%H%M%S')}",
            modelo=MODELO_GEMINI,
            total_arquivos=len(arquivos),
            excel_nome=arquivo_excel.name,
            registros=resultados,
        )
    except Exception as exc:
        logger.warning(f"Falha ao salvar lote no SQLite: {exc}")


if __name__ == "__main__":
    main()
