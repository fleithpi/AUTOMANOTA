import io
import os
import tempfile
import unittest
from pathlib import Path
import sys
from unittest.mock import patch

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import database as db
import processar_notas as pn

with patch.object(db, "inicializar_banco"):
    import app as web


class AuditoriaDocumentoTests(unittest.TestCase):
    def test_comissao_confere_rua_destino_com_acentos_e_abreviacao(self):
        _, alertas = pn.auditar_dados(
            {
                "categoria": "comissao",
                "local_entrega": "R. MARQUES GUIMARAES, 123",
            }
        )

        self.assertNotIn(
            "Endereço de entrega não confirmado como Rua Marques Guimarães",
            alertas,
        )

    def test_comissao_sinaliza_endereco_de_destino_ausente_ou_diferente(self):
        for endereco in (None, "Rua das Flores, 123"):
            with self.subTest(endereco=endereco):
                status, alertas = pn.auditar_dados(
                    {"categoria": "comissao", "local_entrega": endereco}
                )

                self.assertEqual(status, "REVISAR")
                self.assertIn(
                    "Endereço de entrega não confirmado como Rua Marques Guimarães",
                    alertas,
                )

    def test_endereco_alvo_nao_e_exigido_fora_de_comissao(self):
        _, alertas = pn.auditar_dados(
            {"categoria": "diarias", "local_entrega": "Rua das Flores, 123"}
        )

        self.assertNotIn(
            "Endereço de entrega não confirmado como Rua Marques Guimarães",
            alertas,
        )

    def test_comprovante_e_boleto_sao_vinculados_sem_somar_novas_despesas(self):
        nota = {"tipo_documento": "Nota fiscal", "valor_total": 125.50, "status": "OK"}
        comprovante = {
            "tipo_documento": "Comprovante de pagamento PIX",
            "valor_total": 125.50,
        }
        boleto = {"tipo_documento": "Boleto bancário", "valor_total": 125.50}

        registros = pn.consolidar_documentos_pagamento([nota, comprovante, boleto])

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["valor_total"], 125.50)
        self.assertTrue(registros[0]["comprovante_pagamento_detectado"])
        self.assertTrue(registros[0]["boleto_detectado"])
        self.assertTrue(registros[0]["comprovante_valor_compativel"])
        self.assertTrue(registros[0]["boleto_valor_compativel"])

    def test_recibo_generico_com_nota_de_mesmo_valor_nao_duplica_total(self):
        registros = pn.consolidar_documentos_pagamento(
            [
                {"tipo_documento": "Nota fiscal", "valor_total": 100.00, "status": "OK"},
                {"tipo_documento": "Recibo", "valor_total": 100.00, "status": "REVISAR"},
            ]
        )

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["valor_total"], 100.00)
        self.assertTrue(registros[0]["comprovante_pagamento_detectado"])
        self.assertTrue(registros[0]["comprovante_valor_compativel"])
        self.assertEqual(web._calcular_resumo(registros)["valor_total"], 100.00)

        with tempfile.TemporaryDirectory() as pasta:
            caminho_excel = Path(pasta) / "notas.xlsx"
            pn.gerar_excel(registros, caminho_excel)
            planilha = load_workbook(caminho_excel, data_only=True)

        self.assertEqual(planilha["Resumo"]["B6"].value, 100.00)

    def test_recibo_generico_com_valor_divergente_nao_e_somado_a_nota(self):
        registros = pn.consolidar_documentos_pagamento(
            [
                {"tipo_documento": "Nota fiscal", "valor_total": 100.00, "status": "OK"},
                {"tipo_documento": "Recibo", "valor_total": 90.00, "status": "REVISAR"},
            ]
        )

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["valor_total"], 100.00)
        self.assertEqual(registros[0]["valor_comprovante_pagamento"], 90.00)
        self.assertFalse(registros[0]["comprovante_valor_compativel"])
        self.assertEqual(registros[0]["status"], "REVISAR")

    def test_recibo_sem_nota_fiscal_continua_sendo_despesa(self):
        registros = pn.consolidar_documentos_pagamento(
            [{"tipo_documento": "Recibo", "valor_total": 100.00, "status": "OK"}]
        )

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["valor_total"], 100.00)
        self.assertFalse(registros[0]["comprovante_pagamento_detectado"])

    def test_fluxo_normal_de_arquivo_consolida_recibo_antes_de_retornar(self):
        nota = {
            "tipo_documento": "Nota fiscal",
            "numero_nota": "001",
            "cnpj_empresa": "12345678000199",
            "valor_total": 100.00,
            "pagina_inicial": 1,
            "pagina_final": 1,
        }
        recibo = {
            "tipo_documento": "Recibo",
            "valor_total": 100.00,
            "pagina_inicial": 1,
            "pagina_final": 1,
        }

        with tempfile.TemporaryDirectory() as pasta:
            caminho = Path(pasta) / "gasto.png"
            caminho.write_bytes(b"imagem de teste")
            with patch.object(pn, "_chamar_gemini_parte", return_value=([nota, recibo], "teste")):
                registros = pn.processar_arquivo(
                    client=None,
                    caminho=caminho,
                    modelo="teste",
                    categoria="diarias",
                )

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["valor_total"], 100.00)
        self.assertTrue(registros[0]["comprovante_pagamento_detectado"])

    def test_valor_divergente_do_comprovante_exige_revisao(self):
        registros = pn.consolidar_documentos_pagamento(
            [
                {"tipo_documento": "Nota fiscal", "valor_total": 125.50, "status": "OK"},
                {
                    "tipo_documento": "Comprovante de pagamento",
                    "valor_total": 120.00,
                },
            ]
        )

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["comprovante_valor_compativel"], False)
        self.assertEqual(registros[0]["status"], "REVISAR")
        self.assertIn("diverge do valor da nota", registros[0]["alertas_auditoria"])

    def test_comprovante_sem_associacao_unica_fica_inconclusivo(self):
        registros = pn.consolidar_documentos_pagamento(
            [
                {"tipo_documento": "Nota fiscal", "valor_total": 125.50, "status": "OK"},
                {"tipo_documento": "Nota fiscal", "valor_total": 125.50, "status": "OK"},
                {
                    "tipo_documento": "Comprovante de pagamento",
                    "valor_total": 125.50,
                },
            ]
        )

        self.assertEqual(len(registros), 2)
        self.assertTrue(
            all(reg["comprovante_pagamento_detectado"] is None for reg in registros)
        )
        self.assertTrue(all(reg["status"] == "REVISAR" for reg in registros))

    def test_comprovante_nao_associado_gera_alerta_mesmo_com_outro_vinculado(self):
        registros = pn.consolidar_documentos_pagamento(
            [
                {"tipo_documento": "Nota fiscal", "valor_total": 100.00, "status": "OK"},
                {"tipo_documento": "Nota fiscal", "valor_total": 200.00, "status": "OK"},
                {"tipo_documento": "Comprovante de pagamento PIX", "valor_total": 100.00},
                {"tipo_documento": "Comprovante de pagamento", "valor_total": None},
            ]
        )

        nota_compativel = next(reg for reg in registros if reg["valor_total"] == 100.00)
        self.assertTrue(nota_compativel["comprovante_pagamento_detectado"])
        self.assertTrue(nota_compativel["comprovante_valor_compativel"])
        self.assertEqual(nota_compativel["status"], "REVISAR")
        self.assertIn("não associado", nota_compativel["alertas_auditoria"])

    def test_documento_de_apoio_sem_nota_nao_e_somado_como_despesa(self):
        registros = pn.consolidar_documentos_pagamento(
            [{"tipo_documento": "Boleto bancário", "valor_total": 125.50}]
        )

        self.assertEqual(len(registros), 1)
        self.assertIsNone(registros[0]["valor_total"])
        self.assertEqual(registros[0]["valor_boleto"], 125.50)
        self.assertIn("valor não somado", registros[0]["alertas_auditoria"])

    def test_deduplicacao_nao_descarta_comprovante_ou_boleto_na_mesma_pagina(self):
        documentos = [
            {
                "tipo_documento": "Nota fiscal",
                "numero_nota": "123",
                "cnpj_empresa": "12345678000199",
                "valor_total": 125.50,
                "pagina_inicial": 1,
                "data_emissao": "01/01/2026",
                "_bloco_idx": 1,
            },
            {
                "tipo_documento": "Comprovante de pagamento",
                "numero_nota": "123",
                "cnpj_empresa": "12345678000199",
                "valor_total": 125.50,
                "pagina_inicial": 1,
                "data_emissao": "01/01/2026",
                "_bloco_idx": 1,
            },
            {
                "tipo_documento": "Boleto bancário",
                "numero_nota": "123",
                "cnpj_empresa": "12345678000199",
                "valor_total": 125.50,
                "pagina_inicial": 1,
                "data_emissao": "01/01/2026",
                "_bloco_idx": 1,
            },
        ]

        unicos = pn._deduplicar_notas_blocos(documentos)

        self.assertEqual(len(unicos), 3)

    def test_categoria_comissao_confere_cnpj_institucional_configurado(self):
        registro = {
            "categoria": "comissao",
            "cnpj_cpf_destinatario": "28.750.530/0073-36",
            "razao_social_destinatario": "Instituto Maria Schmitt",
            "carimbo_detectado": True,
            "assinatura_detectada": True,
            "status_carimbo_modelo": "MODELOS_NAO_CONFIGURADOS",
        }

        _, alertas = pn.auditar_dados(registro)

        self.assertNotIn("Destinatário não confirmado como Instituto", alertas)
        self.assertNotIn("Razão social do destinatário não confirmada", alertas)
        self.assertIn("CNPJ destinatário inválido", alertas)

    def test_comissao_sinaliza_destinatario_com_cnpj_diferente(self):
        registro = {
            "categoria": "comissao",
            "cnpj_cpf_destinatario": "28.750.530/0001-00",
        }

        _, alertas = pn.auditar_dados(registro)

        self.assertIn("Destinatário não confirmado como Instituto", alertas)

    def test_adiantamento_aceita_cnpj_destinatario_do_servidor(self):
        registro = {
            "categoria": "adiantamento",
            "cnpj_cpf_destinatario": "12345678901",
            "nome_funcionario": "Ana Souza",
            "carimbo_detectado": True,
            "assinatura_detectada": True,
        }

        _, alertas = pn.auditar_dados(registro)

        self.assertNotIn("Destinatário não confirmado como Instituto", alertas)

    def test_presenca_visual_inconclusiva_sinaliza_revisao(self):
        registro = {
            "categoria": "diarias",
            "nome_funcionario": "Ana Souza",
            "carimbo_detectado": None,
            "assinatura_detectada": None,
        }

        status, alertas = pn.auditar_dados(registro)

        self.assertEqual(status, "REVISAR")
        self.assertIn("Presença de carimbo inconclusiva", alertas)
        self.assertIn("Presença de assinatura inconclusiva", alertas)

    def test_banco_filtra_por_categoria_funcionario_entrega_e_verificacoes(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho_db = Path(pasta) / "notas.db"
            registro = {
                "arquivo": "nota.pdf",
                "categoria": "adiantamento",
                "nome_funcionario": "Ana Souza",
                "razao_social_emitente": "Hotel Central",
                "local_entrega": "Florianopolis",
                "carimbo_detectado": True,
                "assinatura_detectada": False,
                "status_carimbo_modelo": "MODELOS_NAO_CONFIGURADOS",
                "comprovante_pagamento_detectado": True,
                "valor_comprovante_pagamento": 125.50,
                "comprovante_valor_compativel": True,
                "status": "REVISAR",
            }
            db.salvar_lote_e_notas(
                lote_id="teste",
                modelo="teste",
                total_arquivos=1,
                excel_nome=None,
                registros=[registro],
                db_path=caminho_db,
            )

            encontrados = db.listar_notas_db(
                categoria="adiantamento",
                nome_funcionario="Ana",
                razao_social_emitente="Hotel",
                local_entrega="Florian",
                carimbo_detectado="SIM",
                assinatura_detectada="NAO",
                comprovante_pagamento_detectado="SIM",
                db_path=caminho_db,
            )

        self.assertEqual(len(encontrados), 1)
        self.assertEqual(encontrados[0]["nome_funcionario"], "Ana Souza")
        self.assertEqual(encontrados[0]["comprovante_pagamento_detectado"], 1)

    def test_api_nao_aceita_categoria_fora_das_tres_opcoes(self):
        cliente = web.app.test_client()
        with patch.dict(os.environ, {"GEMINI_API_KEY": "teste"}):
            resposta = cliente.post(
                "/api/processar-upload",
                data={
                    "categoria": "invalida",
                    "arquivos": (io.BytesIO(b"documento"), "nota.pdf"),
                },
                content_type="multipart/form-data",
            )

        self.assertEqual(resposta.status_code, 400)
        self.assertIn("Categoria inválida", resposta.get_json()["erro"])

    def test_pagina_inicial_exibe_categorias_filtros_e_modelos(self):
        resposta = web.app.test_client().get("/")
        html = resposta.get_data()

        self.assertEqual(resposta.status_code, 200)
        self.assertIn(b'data-category="comissao"', html)
        self.assertIn(b'id="filterEmployee"', html)
        self.assertIn(b'id="filterStamp"', html)
        self.assertIn(b'id="filterPaymentProof"', html)
        self.assertIn(b'id="stampTemplateInput"', html)

    def test_filtro_em_memoria_procura_funcionario_local_e_carimbo(self):
        registros = [
            {
                "status": "REVISAR",
                "categoria": "diarias",
                "nome_funcionario": "Ana Souza",
                "razao_social_emitente": "Hotel Central",
                "local_entrega": "Florianopolis",
                "carimbo_detectado": True,
                "assinatura_detectada": False,
                "comprovante_pagamento_detectado": True,
            },
            {
                "status": "OK",
                "categoria": "comissao",
                "nome_funcionario": "Bruno Silva",
                "razao_social_emitente": "Mercado",
                "local_entrega": "Garopaba",
                "carimbo_detectado": False,
                "assinatura_detectada": True,
                "comprovante_pagamento_detectado": False,
            },
        ]

        encontrados = web._filtrar_registros(
            registros,
            categoria="diarias",
            nome_funcionario="Ana",
            razao_social_emitente="Hotel",
            local_entrega="Florian",
            carimbo_detectado="SIM",
            assinatura_detectada="NAO",
            comprovante_pagamento_detectado="SIM",
        )

        self.assertEqual(len(encontrados), 1)
        self.assertEqual(encontrados[0]["nome_funcionario"], "Ana Souza")


if __name__ == "__main__":
    unittest.main()
