from contextlib import contextmanager
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Iterator, Optional

BASE_DIR = Path(__file__).resolve().parent
PASTA_SAIDA = BASE_DIR / "saida"
CAMINHO_DB = PASTA_SAIDA / "notas.db"


@contextmanager
def _conectar(db_path: Optional[Path] = None) -> Iterator[sqlite3.Connection]:
    caminho = db_path or CAMINHO_DB
    caminho.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(caminho), timeout=15.0)
    conn.row_factory = sqlite3.Row
    try:
        with conn:
            yield conn
    finally:
        conn.close()


def inicializar_banco(db_path: Optional[Path] = None) -> None:
    with _conectar(db_path) as conn:
        conn.executescript(
            """
            PRAGMA journal_mode=WAL;

            CREATE TABLE IF NOT EXISTS lotes (
                id TEXT PRIMARY KEY,
                criado_em TEXT NOT NULL,
                modelo TEXT,
                total_arquivos INTEGER DEFAULT 0,
                total_notas INTEGER DEFAULT 0,
                excel_nome TEXT
            );

            CREATE TABLE IF NOT EXISTS notas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                lote_id TEXT NOT NULL,
                criado_em TEXT NOT NULL,
                atualizado_em TEXT NOT NULL,
                arquivo TEXT NOT NULL,
                caminho_origem TEXT,
                caminho_atual TEXT,
                pagina_inicial INTEGER,
                pagina_final INTEGER,
                paginas_ref TEXT,
                modelo_usado TEXT,
                status TEXT NOT NULL,
                tipo_documento TEXT,
                numero_nota TEXT,
                serie TEXT,
                data_emissao TEXT,
                hora_emissao TEXT,
                cpf_motorista TEXT,
                nome_motorista TEXT,
                cnpj_empresa TEXT,
                razao_social_emitente TEXT,
                municipio_empresa TEXT,
                cnpj_cpf_destinatario TEXT,
                razao_social_destinatario TEXT,
                descricao_resumida TEXT,
                valor_total REAL,
                valor_iss_icms REAL,
                chave_acesso TEXT,
                alertas_auditoria TEXT,
                FOREIGN KEY (lote_id) REFERENCES lotes(id)
            );

            CREATE INDEX IF NOT EXISTS idx_notas_lote ON notas(lote_id);
            CREATE INDEX IF NOT EXISTS idx_notas_chave ON notas(chave_acesso);
            CREATE INDEX IF NOT EXISTS idx_notas_cpf ON notas(cpf_motorista);
            CREATE INDEX IF NOT EXISTS idx_notas_cnpj ON notas(cnpj_empresa);
            """
        )


def salvar_lote_e_notas(
    lote_id: str,
    modelo: str,
    total_arquivos: int,
    excel_nome: Optional[str],
    registros: list[dict],
    db_path: Optional[Path] = None,
) -> list[dict]:
    inicializar_banco(db_path)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with _conectar(db_path) as conn:
        conn.execute(
            """
            INSERT OR REPLACE INTO lotes (id, criado_em, modelo, total_arquivos, total_notas, excel_nome)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (lote_id, agora, modelo, total_arquivos, len(registros), excel_nome),
        )

        for reg in registros:
            cur = conn.execute(
                """
                INSERT INTO notas (
                    lote_id, criado_em, atualizado_em, arquivo, caminho_origem, caminho_atual,
                    pagina_inicial, pagina_final, paginas_ref, modelo_usado, status,
                    tipo_documento, numero_nota, serie, data_emissao, hora_emissao,
                    cpf_motorista, nome_motorista, cnpj_empresa, razao_social_emitente,
                    municipio_empresa, cnpj_cpf_destinatario, razao_social_destinatario,
                    descricao_resumida, valor_total, valor_iss_icms, chave_acesso, alertas_auditoria
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    lote_id,
                    agora,
                    agora,
                    reg.get("arquivo", ""),
                    reg.get("caminho_origem"),
                    reg.get("caminho_atual"),
                    reg.get("pagina_inicial"),
                    reg.get("pagina_final"),
                    reg.get("paginas_ref"),
                    reg.get("modelo_usado"),
                    reg.get("status", "ERRO"),
                    reg.get("tipo_documento"),
                    reg.get("numero_nota"),
                    reg.get("serie"),
                    reg.get("data_emissao"),
                    reg.get("hora_emissao"),
                    reg.get("cpf_motorista"),
                    reg.get("nome_motorista"),
                    reg.get("cnpj_empresa"),
                    reg.get("razao_social_emitente"),
                    reg.get("municipio_empresa"),
                    reg.get("cnpj_cpf_destinatario"),
                    reg.get("razao_social_destinatario"),
                    reg.get("descricao_resumida"),
                    reg.get("valor_total"),
                    reg.get("valor_iss_icms"),
                    reg.get("chave_acesso"),
                    reg.get("alertas_auditoria"),
                ),
            )
            reg["db_id"] = cur.lastrowid

    return registros


def atualizar_nota_db(
    db_id: int,
    reg: dict,
    db_path: Optional[Path] = None,
) -> None:
    inicializar_banco(db_path)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _conectar(db_path) as conn:
        conn.execute(
            """
            UPDATE notas SET
                atualizado_em = ?,
                status = ?,
                tipo_documento = ?,
                numero_nota = ?,
                serie = ?,
                data_emissao = ?,
                hora_emissao = ?,
                cpf_motorista = ?,
                nome_motorista = ?,
                cnpj_empresa = ?,
                razao_social_emitente = ?,
                municipio_empresa = ?,
                cnpj_cpf_destinatario = ?,
                razao_social_destinatario = ?,
                descricao_resumida = ?,
                valor_total = ?,
                valor_iss_icms = ?,
                chave_acesso = ?,
                alertas_auditoria = ?
            WHERE id = ?
            """,
            (
                agora,
                reg.get("status", "REVISAR"),
                reg.get("tipo_documento"),
                reg.get("numero_nota"),
                reg.get("serie"),
                reg.get("data_emissao"),
                reg.get("hora_emissao"),
                reg.get("cpf_motorista"),
                reg.get("nome_motorista"),
                reg.get("cnpj_empresa"),
                reg.get("razao_social_emitente"),
                reg.get("municipio_empresa"),
                reg.get("cnpj_cpf_destinatario"),
                reg.get("razao_social_destinatario"),
                reg.get("descricao_resumida"),
                reg.get("valor_total"),
                reg.get("valor_iss_icms"),
                reg.get("chave_acesso"),
                reg.get("alertas_auditoria"),
                db_id,
            ),
        )


def _limpar_digitos(valor: Optional[str]) -> str:
    if not valor:
        return ""
    return "".join(ch for ch in str(valor) if ch.isdigit())


def _construir_where_notas(
    status: Optional[str] = None,
    busca: Optional[str] = None,
    cnpj_vendedor: Optional[str] = None,
    cnpj_comprador: Optional[str] = None,
) -> tuple[str, list[Any]]:
    sql = " WHERE 1=1"
    params: list[Any] = []

    if status and status != "TODOS":
        sql += " AND status = ?"
        params.append(status)

    if cnpj_vendedor and cnpj_vendedor.strip():
        dig = _limpar_digitos(cnpj_vendedor)
        if dig:
            sql += " AND REPLACE(REPLACE(REPLACE(IFNULL(cnpj_empresa, ''), '.', ''), '/', ''), '-', '') LIKE ?"
            params.append(f"%{dig}%")
        else:
            termo_v = f"%{cnpj_vendedor.strip()}%"
            sql += " AND (IFNULL(cnpj_empresa, '') LIKE ? OR IFNULL(razao_social_emitente, '') LIKE ?)"
            params.extend([termo_v, termo_v])

    if cnpj_comprador and cnpj_comprador.strip():
        dig_c = _limpar_digitos(cnpj_comprador)
        if dig_c:
            sql += " AND REPLACE(REPLACE(REPLACE(IFNULL(cnpj_cpf_destinatario, ''), '.', ''), '/', ''), '-', '') LIKE ?"
            params.append(f"%{dig_c}%")
        else:
            termo_c = f"%{cnpj_comprador.strip()}%"
            sql += " AND (IFNULL(cnpj_cpf_destinatario, '') LIKE ? OR IFNULL(razao_social_destinatario, '') LIKE ?)"
            params.extend([termo_c, termo_c])

    if busca and busca.strip():
        termo = f"%{busca.strip()}%"
        sql += """
            AND (
                arquivo LIKE ? OR
                IFNULL(cpf_motorista, '') LIKE ? OR
                IFNULL(nome_motorista, '') LIKE ? OR
                IFNULL(cnpj_empresa, '') LIKE ? OR
                IFNULL(razao_social_emitente, '') LIKE ? OR
                IFNULL(municipio_empresa, '') LIKE ? OR
                IFNULL(cnpj_cpf_destinatario, '') LIKE ? OR
                IFNULL(razao_social_destinatario, '') LIKE ? OR
                IFNULL(numero_nota, '') LIKE ? OR
                IFNULL(chave_acesso, '') LIKE ?
            )
        """
        params.extend([termo] * 10)

    return sql, params


def listar_notas_db(
    status: Optional[str] = None,
    busca: Optional[str] = None,
    cnpj_vendedor: Optional[str] = None,
    cnpj_comprador: Optional[str] = None,
    limite: int = 500,
    db_path: Optional[Path] = None,
) -> list[dict[str, Any]]:
    inicializar_banco(db_path)
    where_sql, params = _construir_where_notas(status, busca, cnpj_vendedor, cnpj_comprador)
    sql = f"SELECT * FROM notas{where_sql} ORDER BY id DESC LIMIT ?"
    params.append(max(1, min(int(limite), 5000)))

    with _conectar(db_path) as conn:
        rows = conn.execute(sql, params).fetchall()
        return [dict(r) for r in rows]


def listar_cnpjs_distintos_db(db_path: Optional[Path] = None) -> dict[str, list[dict[str, str]]]:
    inicializar_banco(db_path)
    with _conectar(db_path) as conn:
        vendedores = [
            {"cnpj": r["cnpj_empresa"], "nome": r["razao_social_emitente"] or ""}
            for r in conn.execute(
                """
                SELECT DISTINCT cnpj_empresa, MAX(razao_social_emitente) AS razao_social_emitente
                FROM notas
                WHERE IFNULL(cnpj_empresa, '') != ''
                GROUP BY cnpj_empresa
                ORDER BY cnpj_empresa
                """
            ).fetchall()
        ]
        compradores = [
            {"cnpj": r["cnpj_cpf_destinatario"], "nome": r["razao_social_destinatario"] or ""}
            for r in conn.execute(
                """
                SELECT DISTINCT cnpj_cpf_destinatario, MAX(razao_social_destinatario) AS razao_social_destinatario
                FROM notas
                WHERE IFNULL(cnpj_cpf_destinatario, '') != ''
                GROUP BY cnpj_cpf_destinatario
                ORDER BY cnpj_cpf_destinatario
                """
            ).fetchall()
        ]
    return {"vendedores": vendedores, "compradores": compradores}


def contar_resumo_db(
    status: Optional[str] = None,
    busca: Optional[str] = None,
    cnpj_vendedor: Optional[str] = None,
    cnpj_comprador: Optional[str] = None,
    db_path: Optional[Path] = None,
) -> dict[str, Any]:
    inicializar_banco(db_path)
    where_sql, params = _construir_where_notas(status, busca, cnpj_vendedor, cnpj_comprador)
    with _conectar(db_path) as conn:
        row = conn.execute(
            f"""
            SELECT
                COUNT(*) AS total,
                SUM(CASE WHEN status = 'OK' THEN 1 ELSE 0 END) AS ok,
                SUM(CASE WHEN status = 'REVISAR' THEN 1 ELSE 0 END) AS revisar,
                SUM(CASE WHEN status = 'ERRO' THEN 1 ELSE 0 END) AS erro,
                COALESCE(SUM(valor_total), 0.0) AS valor_total
            FROM notas{where_sql}
            """,
            params,
        ).fetchone()
        return {
            "total": row["total"] or 0,
            "ok": row["ok"] or 0,
            "revisar": row["revisar"] or 0,
            "erro": row["erro"] or 0,
            "valor_total": round(float(row["valor_total"] or 0.0), 2),
        }
