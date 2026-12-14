import os
import re
import threading
import uuid
import webbrowser
from datetime import datetime
from pathlib import Path
from typing import Any

from flask import Flask, abort, jsonify, render_template, request, send_file

import database as db
import processar_notas as pn

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200 MB por envio

db.inicializar_banco()

JOBS: dict[str, dict[str, Any]] = {}
JOBS_LOCK = threading.Lock()
CATEGORIAS = {"comissao", "adiantamento", "diarias"}
PASTA_MODELOS_CARIMBO = pn.BASE_DIR / "modelos_carimbo"
EXTENSOES_MODELO_CARIMBO = {".png", ".jpg", ".jpeg", ".webp"}


def sanitizar_nome_arquivo(nome: str) -> str:
    base = Path(nome).name
    limpo = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", base).strip(" .")
    return limpo or f"nota_{uuid.uuid4().hex[:8]}"


def normalizar_data_base_diarias(
    valor: Any,
    categoria: str,
) -> tuple[str | None, str | None]:
    if categoria != "diarias" or not str(valor or "").strip():
        return None, None
    try:
        return datetime.strptime(str(valor).strip(), "%Y-%m-%d").date().isoformat(), None
    except ValueError:
        return None, "Data base inválida. Informe uma data válida."


def normalizar_numero_diarias(
    valor: Any,
    categoria: str,
) -> tuple[int | None, str | None]:
    if categoria != "diarias" or not str(valor or "").strip():
        return None, None
    try:
        numero = int(str(valor).strip())
    except ValueError:
        return None, "Número de diárias inválido. Informe um número inteiro."
    if numero < 1:
        return None, "O número de diárias deve ser maior que zero."
    return numero, None


def salvar_upload_unico(file_storage, pasta_destino: Path) -> Path:
    pasta_destino.mkdir(parents=True, exist_ok=True)
    nome_seguro = sanitizar_nome_arquivo(file_storage.filename or "nota.pdf")
    caminho = pasta_destino / nome_seguro
    if caminho.exists():
        stem = caminho.stem
        suffix = caminho.suffix
        contador = 1
        while True:
            candidato = pasta_destino / f"{stem}_{contador}{suffix}"
            if not candidato.exists():
                caminho = candidato
                break
            contador += 1
    file_storage.save(str(caminho))
    return caminho


def _calcular_resumo(resultados: list[dict]) -> dict[str, Any]:
    contabilizados = [r for r in resultados if not r.get("duplicada")]
    total = len(contabilizados)
    ok = sum(1 for r in contabilizados if r.get("status") == "OK")
    revisar = sum(1 for r in contabilizados if r.get("status") == "REVISAR")
    erro = sum(1 for r in contabilizados if r.get("status") == "ERRO")
    valor_total = sum(
        (pn.normalizar_numero_float(r.get("valor_total")) or 0.0)
        for r in contabilizados
    )
    valor_impostos = sum(
        (pn.normalizar_numero_float(r.get("valor_iss_icms")) or 0.0)
        for r in contabilizados
    )
    return {
        "total": total,
        "duplicadas": len(resultados) - total,
        "ok": ok,
        "revisar": revisar,
        "erro": erro,
        "valor_total": round(valor_total, 2),
        "valor_impostos": round(valor_impostos, 2),
    }


def _iniciar_job(
    arquivos: list[Path],
    max_workers: int,
    mover_arquivos: bool,
    modelo: str = pn.MODELO_GEMINI,
    usar_fallback: bool = True,
    intervalo_seg: float = 1.5,
    resultados_base: list[dict] | None = None,
    categoria: str = "comissao",
    data_base_diarias: str | None = None,
    numero_diarias: int | None = None,
) -> str:
    job_id = uuid.uuid4().hex[:12]
    with JOBS_LOCK:
        JOBS[job_id] = {
            "id": job_id,
            "status": "running",
            "processados": 0,
            "total": len(arquivos),
            "resultados": list(resultados_base or []),
            "resumo": _calcular_resumo(resultados_base or []),
            "excel_nome": None,
            "excel_caminho": None,
            "erro": None,
            "eventos": [],
            "mover_arquivos": mover_arquivos,
            "modelo": modelo,
            "usar_fallback": usar_fallback,
            "intervalo_seg": intervalo_seg,
            "max_workers": max_workers,
            "categoria": categoria,
            "data_base_diarias": data_base_diarias,
            "numero_diarias": numero_diarias,
            "analise_diarias": None,
        }
    modelos_carimbo = sorted(
        p for p in PASTA_MODELOS_CARIMBO.iterdir()
        if p.is_file() and p.suffix.lower() in EXTENSOES_MODELO_CARIMBO
    ) if PASTA_MODELOS_CARIMBO.exists() else []

    def on_progress(atual: int, total: int, itens: list[dict]) -> None:
        with JOBS_LOCK:
            job = JOBS[job_id]
            job["processados"] = atual
            for res in itens:
                modelo_info = f" ({res['modelo_usado']})" if res.get("modelo_usado") else ""
                pag_info = f" [p.{res['paginas_ref']}]" if res.get("paginas_ref") else ""
                job["eventos"].append(
                    {
                        "arquivo": f"{res.get('arquivo')}{pag_info}",
                        "status": f"{res.get('status')}{modelo_info}",
                        "alertas": res.get("alertas_auditoria", ""),
                    }
                )
            if len(job["eventos"]) > 150:
                job["eventos"] = job["eventos"][-150:]

    def on_block_progress(arquivo: str, bloco: int, total_blocos: int) -> None:
        with JOBS_LOCK:
            job = JOBS[job_id]
            job["eventos"].append(
                {
                    "arquivo": arquivo,
                    "status": "LENDO",
                    "alertas": f"Bloco {bloco}/{total_blocos}",
                }
            )
            if len(job["eventos"]) > 150:
                job["eventos"] = job["eventos"][-150:]

    def worker() -> None:
        try:
            novos_resultados, caminho_excel = pn.processar_lote(
                arquivos=arquivos,
                max_workers=max_workers,
                mover_arquivos=mover_arquivos,
                modelo=modelo,
                usar_fallback=usar_fallback,
                intervalo_seg=intervalo_seg,
                progress_cb=on_progress,
                categoria=categoria,
                modelos_carimbo=modelos_carimbo,
                data_base_diarias=data_base_diarias,
                block_progress_cb=on_block_progress,
            )
            for resultado in novos_resultados:
                resultado.setdefault("categoria", categoria)

            if resultados_base:
                caminhos_reprocessados = {str(p) for p in arquivos}
                mantidos = [
                    r
                    for r in resultados_base
                    if not (
                        r.get("status") == "ERRO"
                        and (r.get("caminho_atual") or r.get("caminho_origem")) in caminhos_reprocessados
                    )
                ]
                finais = mantidos + novos_resultados
                finais.sort(key=lambda x: (x.get("arquivo", ""), x.get("pagina_inicial") or 0))
                pn.marcar_duplicidades(finais)
                pn.gerar_excel(finais, caminho_excel)
            else:
                finais = novos_resultados

            # Salva todas as notas extraídas no banco SQLite local
            db.salvar_lote_e_notas(
                lote_id=job_id,
                modelo=modelo,
                total_arquivos=len(arquivos),
                excel_nome=caminho_excel.name,
                registros=finais,
            )
            analise_diarias = (
                pn.avaliar_prestacao_diarias(
                    finais,
                    data_base_diarias,
                    numero_diarias,
                )
                if categoria == "diarias"
                else None
            )

            with JOBS_LOCK:
                job = JOBS[job_id]
                job["status"] = "done"
                job["processados"] = len(arquivos)
                job["resultados"] = finais
                job["resumo"] = _calcular_resumo(finais)
                job["excel_nome"] = caminho_excel.name
                job["excel_caminho"] = str(caminho_excel)
                job["analise_diarias"] = analise_diarias
        except Exception as exc:
            with JOBS_LOCK:
                job = JOBS[job_id]
                job["status"] = "error"
                job["erro"] = str(exc)

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    return job_id


def _listar_planilhas() -> list[dict[str, Any]]:
    planilhas = []
    if pn.PASTA_SAIDA.exists():
        for arq in sorted(
            pn.PASTA_SAIDA.glob("*.xlsx"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        ):
            stat = arq.stat()
            planilhas.append(
                {
                    "nome": arq.name,
                    "tamanho_kb": round(stat.st_size / 1024, 1),
                    "modificado_em": stat.st_mtime,
                }
            )
    return planilhas


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/status-inicial", methods=["GET"])
def status_inicial():
    arquivos_entrada = sorted(
        p
        for p in pn.PASTA_ENTRADA.iterdir()
        if p.is_file() and p.suffix.lower() in pn.EXTENSOES_SUPORTADAS
    )
    return jsonify(
        {
            "api_configurada": bool(os.getenv("GEMINI_API_KEY")),
            "modelo": pn.MODELO_GEMINI,
            "modelos_disponiveis": pn.MODELOS_FALLBACK,
            "extensoes_suportadas": sorted(pn.EXTENSOES_SUPORTADAS.keys()),
            "entrada_notas": [
                {"nome": p.name, "tamanho_kb": round(p.stat().st_size / 1024, 1)}
                for p in arquivos_entrada
            ],
            "modelos_carimbo": [
                {"nome": p.name}
                for p in sorted(PASTA_MODELOS_CARIMBO.iterdir())
                if p.is_file() and p.suffix.lower() in EXTENSOES_MODELO_CARIMBO
            ] if PASTA_MODELOS_CARIMBO.exists() else [],
            "planilhas": _listar_planilhas(),
            "banco_resumo": db.contar_resumo_db(),
        }
    )


@app.route("/api/processar-upload", methods=["POST"])
def processar_upload():
    if not os.getenv("GEMINI_API_KEY"):
        return jsonify({"erro": "GEMINI_API_KEY não configurada no arquivo .env."}), 400

    arquivos_req = request.files.getlist("arquivos")
    if not arquivos_req:
        return jsonify({"erro": "Nenhum arquivo enviado."}), 400

    mover_arquivos = request.form.get("mover_arquivos", "true").lower() == "true"
    usar_fallback = request.form.get("usar_fallback", "true").lower() == "true"
    modelo = request.form.get("modelo") or pn.MODELO_GEMINI
    categoria = request.form.get("categoria", "comissao")
    if categoria not in CATEGORIAS:
        return jsonify({"erro": "Categoria inválida. Escolha comissão, adiantamento ou diárias."}), 400
    data_base_diarias, erro_data_base = normalizar_data_base_diarias(
        request.form.get("data_base_diarias"),
        categoria,
    )
    if erro_data_base:
        return jsonify({"erro": erro_data_base}), 400
    numero_diarias, erro_numero_diarias = normalizar_numero_diarias(
        request.form.get("numero_diarias"),
        categoria,
    )
    if erro_numero_diarias:
        return jsonify({"erro": erro_numero_diarias}), 400
    try:
        max_workers = max(1, min(6, int(request.form.get("max_workers", 1))))
    except ValueError:
        max_workers = 1
    intervalo_seg = 1.5 if max_workers == 1 else 0.5

    caminhos_salvos: list[Path] = []
    rejeitados: list[str] = []

    for f in arquivos_req:
        if not f or not f.filename:
            continue
        ext = Path(f.filename).suffix.lower()
        if ext not in pn.EXTENSOES_SUPORTADAS:
            rejeitados.append(f.filename)
            continue
        caminhos_salvos.append(salvar_upload_unico(f, pn.PASTA_ENTRADA))

    if not caminhos_salvos:
        return (
            jsonify(
                {
                    "erro": "Nenhum arquivo com formato suportado (PDF, PNG, JPG, JPEG, WEBP).",
                    "rejeitados": rejeitados,
                }
            ),
            400,
        )

    job_id = _iniciar_job(
        caminhos_salvos,
        max_workers=max_workers,
        mover_arquivos=mover_arquivos,
        modelo=modelo,
        usar_fallback=usar_fallback,
        intervalo_seg=intervalo_seg,
        categoria=categoria,
        data_base_diarias=data_base_diarias,
        numero_diarias=numero_diarias,
    )
    return jsonify(
        {
            "job_id": job_id,
            "total": len(caminhos_salvos),
            "rejeitados": rejeitados,
        }
    )


@app.route("/api/processar-pasta", methods=["POST"])
def processar_pasta():
    if not os.getenv("GEMINI_API_KEY"):
        return jsonify({"erro": "GEMINI_API_KEY não configurada no arquivo .env."}), 400

    payload = request.get_json(silent=True) or {}
    mover_arquivos = bool(payload.get("mover_arquivos", True))
    usar_fallback = bool(payload.get("usar_fallback", True))
    modelo = payload.get("modelo") or pn.MODELO_GEMINI
    categoria = payload.get("categoria", "comissao")
    if categoria not in CATEGORIAS:
        return jsonify({"erro": "Categoria inválida. Escolha comissão, adiantamento ou diárias."}), 400
    data_base_diarias, erro_data_base = normalizar_data_base_diarias(
        payload.get("data_base_diarias"),
        categoria,
    )
    if erro_data_base:
        return jsonify({"erro": erro_data_base}), 400
    numero_diarias, erro_numero_diarias = normalizar_numero_diarias(
        payload.get("numero_diarias"),
        categoria,
    )
    if erro_numero_diarias:
        return jsonify({"erro": erro_numero_diarias}), 400
    try:
        max_workers = max(1, min(6, int(payload.get("max_workers", 1))))
    except (TypeError, ValueError):
        max_workers = 1
    intervalo_seg = 1.5 if max_workers == 1 else 0.5

    selecionados = payload.get("arquivos")
    todos_entrada = sorted(
        p
        for p in pn.PASTA_ENTRADA.iterdir()
        if p.is_file() and p.suffix.lower() in pn.EXTENSOES_SUPORTADAS
    )

    if selecionados:
        conjunto = set(selecionados)
        arquivos = [p for p in todos_entrada if p.name in conjunto]
    else:
        arquivos = todos_entrada

    limite = payload.get("limite")
    if limite is not None:
        try:
            lim_int = int(limite)
            if lim_int > 0:
                arquivos = arquivos[:lim_int]
        except (TypeError, ValueError):
            pass

    if not arquivos:
        return jsonify({"erro": "Nenhum arquivo encontrado em 'entrada_notas'."}), 400

    job_id = _iniciar_job(
        arquivos,
        max_workers=max_workers,
        mover_arquivos=mover_arquivos,
        modelo=modelo,
        usar_fallback=usar_fallback,
        intervalo_seg=intervalo_seg,
        categoria=categoria,
        data_base_diarias=data_base_diarias,
        numero_diarias=numero_diarias,
    )
    return jsonify({"job_id": job_id, "total": len(arquivos)})


@app.route("/api/jobs/<job_id>/reprocessar-erros", methods=["POST"])
def reprocessar_erros(job_id: str):
    if not os.getenv("GEMINI_API_KEY"):
        return jsonify({"erro": "GEMINI_API_KEY não configurada no arquivo .env."}), 400

    payload = request.get_json(silent=True) or {}
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job or job["status"] != "done":
            return jsonify({"erro": "Lote não encontrado ou ainda em execução."}), 404
        resultados_atuais = list(job["resultados"])
        modelo = payload.get("modelo") or job.get("modelo", pn.MODELO_GEMINI)
        usar_fallback = bool(payload.get("usar_fallback", job.get("usar_fallback", True)))
        mover_arquivos = bool(job.get("mover_arquivos", True))
        max_workers = int(payload.get("max_workers", job.get("max_workers", 1)))
        categoria = job.get("categoria", "comissao")
        data_base_diarias = job.get("data_base_diarias")
        numero_diarias = job.get("numero_diarias")

    vistos: set[str] = set()
    caminhos_erro: list[Path] = []
    for reg in resultados_atuais:
        if reg.get("status") != "ERRO":
            continue
        cand_str = reg.get("caminho_atual") or reg.get("caminho_origem") or ""
        if cand_str in vistos:
            continue
        cand = Path(cand_str)
        if cand.exists():
            vistos.add(cand_str)
            caminhos_erro.append(cand)

    if not caminhos_erro:
        return jsonify({"erro": "Não há notas com ERRO disponíveis para reprocessar."}), 400

    novo_job_id = _iniciar_job(
        arquivos=caminhos_erro,
        max_workers=max(1, min(6, max_workers)),
        mover_arquivos=mover_arquivos,
        modelo=modelo,
        usar_fallback=usar_fallback,
        intervalo_seg=1.5 if max_workers == 1 else 0.5,
        resultados_base=resultados_atuais,
        categoria=categoria,
        data_base_diarias=data_base_diarias,
        numero_diarias=numero_diarias,
    )
    return jsonify({"job_id": novo_job_id, "total": len(caminhos_erro)})


@app.route("/api/jobs/<job_id>", methods=["GET"])
def consultar_job(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job:
            return jsonify({"erro": "Processamento não encontrado."}), 404
        return jsonify(
            {
                "id": job["id"],
                "status": job["status"],
                "processados": job["processados"],
                "total": job["total"],
                "resultados": job["resultados"],
                "resumo": job["resumo"],
                "analise_diarias": job.get("analise_diarias"),
                "excel_nome": job["excel_nome"],
                "erro": job["erro"],
                "eventos": job["eventos"],
            }
        )


@app.route("/api/jobs/<job_id>/registro/<int:idx>", methods=["POST"])
def atualizar_registro(job_id: str, idx: int):
    payload = request.get_json(silent=True)
    if not isinstance(payload, dict):
        return jsonify({"erro": "Dados inválidos."}), 400

    campos_editaveis = {
        "tipo_documento",
        "numero_nota",
        "serie",
        "data_emissao",
        "hora_emissao",
        "cpf_motorista",
        "nome_motorista",
        "nome_funcionario",
        "cnpj_empresa",
        "razao_social_emitente",
        "municipio_empresa",
        "local_entrega",
        "cnpj_cpf_destinatario",
        "razao_social_destinatario",
        "descricao_resumida",
        "valor_total",
        "valor_iss_icms",
        "chave_acesso",
    }

    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job or job["status"] != "done":
            return jsonify({"erro": "Lote não encontrado ou ainda em execução."}), 404
        if idx < 0 or idx >= len(job["resultados"]):
            return jsonify({"erro": "Índice de registro inválido."}), 404

        atual = dict(job["resultados"][idx])
        for campo in campos_editaveis:
            if campo in payload:
                val = payload[campo]
                atual[campo] = None if val == "" else val

        normalizado = pn.normalizar_registro(atual)
        status, alertas = pn.auditar_dados(
            normalizado,
            job.get("data_base_diarias"),
        )
        normalizado["status"] = status
        normalizado["alertas_auditoria"] = alertas
        job["resultados"][idx] = normalizado
        marcacoes_anteriores = {
            registro.get("db_id"): (
                bool(registro.get("duplicada")),
                registro.get("alertas_auditoria"),
            )
            for registro in job["resultados"]
            if registro.get("db_id")
        }
        pn.marcar_duplicidades(job["resultados"])
        normalizado = job["resultados"][idx]
        marcacoes_alteradas = [
            dict(registro)
            for registro in job["resultados"]
            if registro.get("db_id")
            and registro["db_id"] != normalizado.get("db_id")
            and marcacoes_anteriores.get(registro["db_id"])
            != (
                bool(registro.get("duplicada")),
                registro.get("alertas_auditoria"),
            )
        ]

        job["resumo"] = _calcular_resumo(job["resultados"])
        if job.get("categoria") == "diarias":
            job["analise_diarias"] = pn.avaliar_prestacao_diarias(
                job["resultados"],
                job.get("data_base_diarias"),
                job.get("numero_diarias"),
            )
        excel_caminho = Path(job["excel_caminho"]) if job.get("excel_caminho") else None
        resultados_copia = list(job["resultados"])
        resumo_copia = dict(job["resumo"])
        analise_diarias = job.get("analise_diarias")

    if normalizado.get("db_id"):
        db.atualizar_nota_db(normalizado["db_id"], normalizado)
    for registro in marcacoes_alteradas:
        db.atualizar_marcacao_duplicidade_db(registro["db_id"], registro)

    if excel_caminho:
        pn.gerar_excel(resultados_copia, excel_caminho)

    return jsonify(
        {
            "registro": normalizado,
            "resumo": resumo_copia,
            "analise_diarias": analise_diarias,
        }
    )


def _filtrar_registros(
    registros: list[dict],
    status: str = "TODOS",
    busca: str = "",
    cnpj_vendedor: str = "",
    cnpj_comprador: str = "",
    categoria: str = "TODOS",
    nome_funcionario: str = "",
    razao_social_emitente: str = "",
    local_entrega: str = "",
    carimbo_detectado: str = "TODOS",
    assinatura_detectada: str = "TODOS",
    comprovante_pagamento_detectado: str = "TODOS",
) -> list[dict]:
    dig_v = pn.limpar_digitos(cnpj_vendedor)
    txt_v = cnpj_vendedor.strip().lower()
    dig_c = pn.limpar_digitos(cnpj_comprador)
    txt_c = cnpj_comprador.strip().lower()
    termo = busca.strip().lower()

    filtrados: list[dict] = []
    for r in registros:
        if status and status != "TODOS" and r.get("status") != status:
            continue

        if categoria and categoria != "TODOS" and r.get("categoria") != categoria:
            continue

        if txt_v:
            cnpj_r = pn.limpar_digitos(r.get("cnpj_empresa") or r.get("cnpj_emitente"))
            nome_r = str(r.get("razao_social_emitente") or "").lower()
            if dig_v:
                if dig_v not in cnpj_r:
                    continue
            elif txt_v not in nome_r and txt_v not in str(r.get("cnpj_empresa") or "").lower():
                continue

        if txt_c:
            cnpj_d = pn.limpar_digitos(r.get("cnpj_cpf_destinatario"))
            nome_d = str(r.get("razao_social_destinatario") or "").lower()
            if dig_c:
                if dig_c not in cnpj_d:
                    continue
            elif txt_c not in nome_d and txt_c not in str(r.get("cnpj_cpf_destinatario") or "").lower():
                continue

        if nome_funcionario.strip() and nome_funcionario.strip().lower() not in str(r.get("nome_funcionario") or "").lower():
            continue
        if razao_social_emitente.strip() and razao_social_emitente.strip().lower() not in str(r.get("razao_social_emitente") or "").lower():
            continue
        if local_entrega.strip() and local_entrega.strip().lower() not in str(r.get("local_entrega") or "").lower():
            continue
        for campo, filtro in (
            ("carimbo_detectado", carimbo_detectado),
            ("assinatura_detectada", assinatura_detectada),
            ("comprovante_pagamento_detectado", comprovante_pagamento_detectado),
        ):
            if filtro == "SIM" and r.get(campo) not in (True, 1):
                continue
            if filtro == "NAO" and r.get(campo) not in (False, 0):
                continue
            if filtro == "INCONCLUSIVO" and r.get(campo) is not None:
                continue

        if termo:
            blob = " ".join(
                str(r.get(k) or "")
                for k in (
                    "arquivo",
                    "paginas_ref",
                    "razao_social_emitente",
                    "numero_nota",
                    "cnpj_empresa",
                    "cnpj_emitente",
                    "municipio_empresa",
                    "cnpj_cpf_destinatario",
                    "razao_social_destinatario",
                    "cpf_motorista",
                    "nome_motorista",
                    "nome_funcionario",
                    "chave_acesso",
                    "descricao_resumida",
                    "local_entrega",
                    "categoria",
                    "alertas_auditoria",
                )
            ).lower()
            if termo not in blob:
                continue

        filtrados.append(r)

    return filtrados


@app.route("/api/jobs/<job_id>/exportar", methods=["GET"])
def exportar_job_filtrado(job_id: str):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job or job["status"] != "done":
            return jsonify({"erro": "Lote não encontrado ou ainda em execução."}), 404
        resultados = list(job["resultados"])

    filtrados = _filtrar_registros(
        resultados,
        status=request.args.get("status", "TODOS"),
        busca=request.args.get("busca", ""),
        cnpj_vendedor=request.args.get("cnpj_vendedor", ""),
        cnpj_comprador=request.args.get("cnpj_comprador", ""),
        categoria=request.args.get("categoria", "TODOS"),
        nome_funcionario=request.args.get("nome_funcionario", ""),
        razao_social_emitente=request.args.get("razao_social_emitente", ""),
        local_entrega=request.args.get("local_entrega", ""),
        carimbo_detectado=request.args.get("carimbo_detectado", "TODOS"),
        assinatura_detectada=request.args.get("assinatura_detectada", "TODOS"),
        comprovante_pagamento_detectado=request.args.get(
            "comprovante_pagamento_detectado", "TODOS"
        ),
    )
    if not filtrados:
        return jsonify({"erro": "Nenhuma nota corresponde aos filtros atuais."}), 400

    nome = f"notas_filtradas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    destino = pn.PASTA_SAIDA / nome
    pn.gerar_excel(filtrados, destino)
    return send_file(destino, as_attachment=True, download_name=nome)


@app.route("/api/banco/notas", methods=["GET"])
def consultar_banco_notas():
    status = request.args.get("status", "TODOS")
    busca = request.args.get("busca", "")
    cnpj_vendedor = request.args.get("cnpj_vendedor", "")
    cnpj_comprador = request.args.get("cnpj_comprador", "")
    filtros = {
        "categoria": request.args.get("categoria", "TODOS"),
        "nome_funcionario": request.args.get("nome_funcionario", ""),
        "razao_social_emitente": request.args.get("razao_social_emitente", ""),
        "local_entrega": request.args.get("local_entrega", ""),
        "carimbo_detectado": request.args.get("carimbo_detectado", "TODOS"),
        "assinatura_detectada": request.args.get("assinatura_detectada", "TODOS"),
        "comprovante_pagamento_detectado": request.args.get(
            "comprovante_pagamento_detectado", "TODOS"
        ),
    }
    notas = db.listar_notas_db(
        status=status,
        busca=busca,
        cnpj_vendedor=cnpj_vendedor,
        cnpj_comprador=cnpj_comprador,
        **filtros,
        limite=500,
    )
    resumo = db.contar_resumo_db(
        status=status,
        busca=busca,
        cnpj_vendedor=cnpj_vendedor,
        cnpj_comprador=cnpj_comprador,
        **filtros,
    )
    cnpjs = db.listar_cnpjs_distintos_db()
    return jsonify({"notas": notas, "resumo": resumo, "cnpjs": cnpjs})


@app.route("/api/banco/exportar", methods=["GET"])
def exportar_banco_excel():
    status = request.args.get("status", "TODOS")
    busca = request.args.get("busca", "")
    cnpj_vendedor = request.args.get("cnpj_vendedor", "")
    cnpj_comprador = request.args.get("cnpj_comprador", "")
    filtros = {
        "categoria": request.args.get("categoria", "TODOS"),
        "nome_funcionario": request.args.get("nome_funcionario", ""),
        "razao_social_emitente": request.args.get("razao_social_emitente", ""),
        "local_entrega": request.args.get("local_entrega", ""),
        "carimbo_detectado": request.args.get("carimbo_detectado", "TODOS"),
        "assinatura_detectada": request.args.get("assinatura_detectada", "TODOS"),
        "comprovante_pagamento_detectado": request.args.get(
            "comprovante_pagamento_detectado", "TODOS"
        ),
    }
    notas = db.listar_notas_db(
        status=status,
        busca=busca,
        cnpj_vendedor=cnpj_vendedor,
        cnpj_comprador=cnpj_comprador,
        **filtros,
        limite=5000,
    )
    if not notas:
        return jsonify({"erro": "Nenhuma nota encontrada no banco local para os filtros selecionados."}), 400
    nome = f"banco_notas_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    destino = pn.PASTA_SAIDA / nome
    pn.gerar_excel(notas, destino)
    return send_file(destino, as_attachment=True, download_name=nome)


@app.route("/api/modelos-carimbo", methods=["POST"])
def carregar_modelo_carimbo():
    arquivos = request.files.getlist("modelos")
    validos = [
        arquivo for arquivo in arquivos
        if arquivo and arquivo.filename
        and Path(arquivo.filename).suffix.lower() in EXTENSOES_MODELO_CARIMBO
    ]
    rejeitados = [
        arquivo.filename for arquivo in arquivos
        if arquivo and arquivo.filename
        and Path(arquivo.filename).suffix.lower() not in EXTENSOES_MODELO_CARIMBO
    ]
    if not validos:
        return jsonify({"erro": "Envie imagens PNG, JPG, JPEG ou WEBP dos carimbos.", "rejeitados": rejeitados}), 400

    PASTA_MODELOS_CARIMBO.mkdir(parents=True, exist_ok=True)
    salvos = [salvar_upload_unico(arquivo, PASTA_MODELOS_CARIMBO).name for arquivo in validos]
    return jsonify({"modelos_carimbo": salvos, "rejeitados": rejeitados})


@app.route("/api/arquivo/<job_id>/<int:idx>", methods=["GET"])
def visualizar_arquivo(job_id: str, idx: int):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        if not job or idx < 0 or idx >= len(job["resultados"]):
            abort(404)
        reg = job["resultados"][idx]
        caminho_str = reg.get("caminho_atual") or reg.get("caminho_origem")

    if not caminho_str:
        abort(404)

    caminho = Path(caminho_str).resolve()
    base_resolvida = pn.BASE_DIR.resolve()
    if base_resolvida not in caminho.parents or not caminho.exists():
        abort(404)

    mime = pn.EXTENSOES_SUPORTADAS.get(caminho.suffix.lower(), "application/octet-stream")
    return send_file(caminho, mimetype=mime, as_attachment=False)


@app.route("/api/planilhas/<path:nome>", methods=["GET"])
def baixar_planilha(nome: str):
    nome_limpo = Path(nome).name
    caminho = (pn.PASTA_SAIDA / nome_limpo).resolve()
    if pn.PASTA_SAIDA.resolve() not in caminho.parents or not caminho.exists():
        abort(404)
    return send_file(caminho, as_attachment=True, download_name=nome_limpo)


if __name__ == "__main__":
    porta = int(os.getenv("PORT", "5000"))
    url = f"http://127.0.0.1:{porta}"
    if os.getenv("NO_BROWSER") != "1":
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print(f"AutomaNota Web rodando em {url}")
    app.run(host="127.0.0.1", port=porta, debug=False)
