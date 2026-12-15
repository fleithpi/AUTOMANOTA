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

    def test_diarias_aceita_data_inicial_e_alerta_apenas_datas_anteriores(self):
        alerta_data = "Data da nota/cupom é anterior à data base (13/11/2026)"
        for tipo_documento in ("Nota fiscal", "Cupom fiscal"):
            for data_emissao, deve_alertar in (
                ("12/11/2026", True),
                ("13/11/2026", False),
                ("14/11/2026", False),
            ):
                with self.subTest(tipo_documento=tipo_documento, data_emissao=data_emissao):
                    _, alertas = pn.auditar_dados(
                        {
                            "categoria": "diarias",
                            "tipo_documento": tipo_documento,
                            "data_emissao": data_emissao,
                        },
                        data_base_diarias="2026-11-13",
                    )

                    if deve_alertar:
                        self.assertIn(alerta_data, alertas)
                    else:
                        self.assertNotIn(alerta_data, alertas)

    def test_data_base_diarias_nao_aplica_a_comprovantes(self):
        _, alertas = pn.auditar_dados(
            {
                "categoria": "diarias",
                "tipo_documento": "Comprovante de pagamento PIX",
                "data_emissao": "01/11/2026",
            },
            data_base_diarias="2026-11-13",
        )

        self.assertNotIn("Data da nota/cupom é anterior à data base", alertas)

    def test_parecer_diarias_considera_datas_individuais_e_numero_informado(self):
        registros = [
            {
                "categoria": "diarias",
                "tipo_documento": "Nota fiscal",
                "data_emissao": "13/11/2026",
                "arquivo": "nota_inicial.pdf",
            },
            {
                "categoria": "diarias",
                "tipo_documento": "Cupom fiscal",
                "data_emissao": "20/12/2026",
                "arquivo": "cupom_posterior.pdf",
            },
            {
                "categoria": "diarias",
                "tipo_documento": "Nota fiscal",
                "data_emissao": "21/12/2026",
                "arquivo": "nota_final.pdf",
            },
        ]

        parecer = pn.avaliar_prestacao_diarias(registros, "2026-11-13", 3)

        self.assertEqual(parecer["status"], "CONFORME")
        self.assertIn("3 diárias", parecer["mensagem"])
        self.assertIn("sem data final", parecer["mensagem"])

        registros.append(
            {
                "categoria": "diarias",
                "tipo_documento": "Cupom fiscal",
                "data_emissao": "12/11/2026",
                "arquivo": "cupom_anterior.pdf",
            }
        )
        parecer = pn.avaliar_prestacao_diarias(registros, "2026-11-13", 3)
        self.assertEqual(parecer["status"], "CONFORME")
        self.assertIn("1 documento(s) anterior(es)", parecer["mensagem"])
        self.assertEqual(parecer["notas_validas_periodo"], 3)

        registros = [r for r in registros if r["arquivo"] != "cupom_posterior.pdf"]
        parecer = pn.avaliar_prestacao_diarias(registros, "2026-11-13", 3)
        self.assertEqual(parecer["status"], "NAO_CONFORME")
        self.assertIn("apenas 2 nota(s)/cupom(ns)", parecer["mensagem"])

    def test_parecer_diarias_atinge_minimo_com_15_validas_e_ignora_anteriores(self):
        registros = [
            {
                "categoria": "diarias",
                "tipo_documento": "Nota fiscal" if indice % 2 == 0 else "Cupom fiscal",
                "data_emissao": "13/11/2026",
                "arquivo": f"valida_{indice}.pdf",
            }
            for indice in range(15)
        ]
        registros.extend(
            [
                {
                    "categoria": "diarias",
                    "tipo_documento": "Nota fiscal",
                    "data_emissao": "12/11/2026",
                    "arquivo": "anterior_1.pdf",
                },
                {
                    "categoria": "diarias",
                    "tipo_documento": "Cupom fiscal",
                    "data_emissao": "10/11/2026",
                    "arquivo": "anterior_2.pdf",
                },
            ]
        )

        parecer = pn.avaliar_prestacao_diarias(registros, "2026-11-13", 15)

        self.assertEqual(parecer["status"], "CONFORME")
        self.assertEqual(parecer["notas_validas_periodo"], 15)
        self.assertEqual(parecer["notas_anteriores"], 2)
        self.assertIn("2 documento(s) anterior(es)", parecer["mensagem"])

        registros.append(
            {
                "categoria": "diarias",
                "tipo_documento": "Nota fiscal",
                "data_emissao": "14/11/2026",
                "arquivo": "valida_extra.pdf",
            }
        )
        parecer = pn.avaliar_prestacao_diarias(registros, "2026-11-13", 15)
        self.assertEqual(parecer["status"], "CONFORME")
        self.assertEqual(parecer["notas_validas_periodo"], 16)

    def test_parecer_diarias_fica_inconclusivo_sem_data_de_emissao(self):
        parecer = pn.avaliar_prestacao_diarias(
            [
                {
                    "categoria": "diarias",
                    "tipo_documento": "Cupom fiscal",
                    "data_emissao": None,
                }
            ],
            "2026-11-13",
            1,
        )

        self.assertEqual(parecer["status"], "INCONCLUSIVO")
        self.assertIn("sem data válida", parecer["mensagem"])

    def test_parecer_diarias_ignora_nota_duplicada(self):
        parecer = pn.avaliar_prestacao_diarias(
            [
                {
                    "categoria": "diarias",
                    "tipo_documento": "Nota fiscal",
                    "data_emissao": "12/11/2026",
                    "duplicada": True,
                },
                {
                    "categoria": "diarias",
                    "tipo_documento": "Nota fiscal",
                    "data_emissao": "13/11/2026",
                    "duplicada": False,
                },
            ],
            "2026-11-13",
            1,
        )

        self.assertEqual(parecer["status"], "CONFORME")
        self.assertEqual(parecer["notas_avaliadas"], 1)

    def test_normalizacao_data_base_so_aceita_data_iso_em_diarias(self):
        self.assertEqual(
            web.normalizar_data_base_diarias("2026-11-13", "diarias"),
            ("2026-11-13", None),
        )
        self.assertEqual(
            web.normalizar_data_base_diarias("13/11/2026", "diarias"),
            (None, "Data base inválida. Informe uma data válida."),
        )
        self.assertEqual(
            web.normalizar_data_base_diarias("valor ignorado", "comissao"),
            (None, None),
        )
        self.assertEqual(
            web.normalizar_numero_diarias("3", "diarias"),
            (3, None),
        )
        self.assertEqual(
            web.normalizar_numero_diarias("2.5", "diarias"),
            (None, "Número de diárias inválido. Informe um número inteiro."),
        )
        self.assertEqual(
            web.normalizar_numero_diarias("0", "diarias"),
            (None, "O número de diárias deve ser maior que zero."),
        )

    def test_upload_diarias_encaminha_data_base_ao_job(self):
        cliente = web.app.test_client()
        with (
            patch.dict(os.environ, {"GEMINI_API_KEY": "teste"}),
            patch.object(web, "salvar_upload_unico", return_value=Path("nota.pdf")),
            patch.object(web, "_iniciar_job", return_value="job-teste") as iniciar_job,
        ):
            resposta = cliente.post(
                "/api/processar-upload",
                data={
                    "categoria": "diarias",
                    "data_base_diarias": "2026-11-13",
                    "numero_diarias": "3",
                    "arquivos": (io.BytesIO(b"documento"), "nota.pdf"),
                },
                content_type="multipart/form-data",
            )

        self.assertEqual(resposta.status_code, 200)
        self.assertEqual(iniciar_job.call_args.kwargs["data_base_diarias"], "2026-11-13")
        self.assertEqual(iniciar_job.call_args.kwargs["numero_diarias"], 3)

    def test_processar_pasta_diarias_encaminha_data_base_ao_job(self):
        cliente = web.app.test_client()
        with tempfile.TemporaryDirectory() as pasta:
            Path(pasta, "nota.pdf").write_bytes(b"documento")
            with (
                patch.dict(os.environ, {"GEMINI_API_KEY": "teste"}),
                patch.object(web.pn, "PASTA_ENTRADA", Path(pasta)),
                patch.object(web, "_iniciar_job", return_value="job-teste") as iniciar_job,
            ):
                resposta = cliente.post(
                    "/api/processar-pasta",
                    json={
                        "categoria": "diarias",
                        "data_base_diarias": "2026-11-13",
                        "numero_diarias": "3",
                    },
                )

        self.assertEqual(resposta.status_code, 200)
        self.assertEqual(iniciar_job.call_args.kwargs["data_base_diarias"], "2026-11-13")
        self.assertEqual(iniciar_job.call_args.kwargs["numero_diarias"], 3)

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

        resumo = {
            planilha["Resumo"].cell(row=row, column=1).value:
            planilha["Resumo"].cell(row=row, column=2).value
            for row in range(2, planilha["Resumo"].max_row + 1)
        }
        self.assertEqual(resumo["Soma Valor Total (R$)"], 100.00)

    def test_duplicata_fallback_exige_cnpj_numero_serie_e_dados_compativeis(self):
        base = {
            "tipo_documento": "Nota fiscal",
            "cnpj_empresa": "11222333000181",
            "numero_nota": "000123",
            "serie": "1",
            "data_emissao": "13/11/2026",
            "valor_total": "100,00",
            "status": "OK",
        }
        registros = [
            {**base, "arquivo": "incompleta.pdf"},
            {
                **base,
                "arquivo": "completa.pdf",
                "hora_emissao": "10:30",
                "descricao_resumida": "Hospedagem",
                "municipio_empresa": "Florianópolis",
            },
        ]

        pn.marcar_duplicidades(registros)

        self.assertTrue(registros[0]["duplicada"])
        self.assertFalse(registros[1]["duplicada"])
        self.assertIn("documento principal: completa.pdf", registros[0]["alertas_auditoria"])

        for campo, valor in (
            ("serie", "2"),
            ("data_emissao", "14/11/2026"),
            ("valor_total", "101,00"),
        ):
            with self.subTest(campo=campo):
                diferentes = [{**base, "arquivo": "a.pdf"}, {**base, "arquivo": "b.pdf", campo: valor}]
                pn.marcar_duplicidades(diferentes)
                self.assertFalse(any(registro["duplicada"] for registro in diferentes))

        chaves_diferentes = [
            {**base, "arquivo": "a.pdf", "chave_acesso": "0" * 44},
            {**base, "arquivo": "b.pdf", "chave_acesso": "0" * 50},
        ]
        pn.marcar_duplicidades(chaves_diferentes)
        self.assertFalse(any(registro["duplicada"] for registro in chaves_diferentes))

    def test_duplicata_por_chave_fica_visivel_mas_nao_soma_nem_conta(self):
        chave = "0" * 44
        registros = [
            {
                "tipo_documento": "Nota fiscal",
                "arquivo": "nota_original.pdf",
                "chave_acesso": chave,
                "valor_total": 100.00,
                "valor_iss_icms": 5.00,
                "status": "OK",
            },
            {
                "tipo_documento": "Nota fiscal",
                "arquivo": "nota_copia.pdf",
                "chave_acesso": chave,
                "valor_total": 100.00,
                "valor_iss_icms": 5.00,
                "status": "OK",
            },
        ]

        pn.marcar_duplicidades(registros)
        resumo = web._calcular_resumo(registros)

        self.assertEqual(sum(registro["duplicada"] for registro in registros), 1)
        self.assertEqual(resumo["total"], 1)
        self.assertEqual(resumo["duplicadas"], 1)
        self.assertEqual(resumo["valor_total"], 100.00)
        self.assertEqual(resumo["valor_impostos"], 5.00)

        with tempfile.TemporaryDirectory() as pasta:
            caminho_excel = Path(pasta) / "notas.xlsx"
            pn.gerar_excel(registros, caminho_excel)
            planilha = load_workbook(caminho_excel, data_only=False)

        ws = planilha["Notas Fiscais"]
        cabecalhos = {celula.value: celula.column for celula in ws[1]}
        self.assertEqual(ws.max_row, 4)
        self.assertEqual(ws.cell(row=2, column=cabecalhos["Duplicata"]).value, "Não")
        self.assertEqual(ws.cell(row=3, column=cabecalhos["Duplicata"]).value, "Sim")
        self.assertIn("SUMIF", ws.cell(row=4, column=cabecalhos["Valor Total (R$)"]).value)
        resumo_ws = planilha["Resumo"]
        valores_resumo = {
            resumo_ws.cell(row=row, column=1).value:
            resumo_ws.cell(row=row, column=2).value
            for row in range(2, resumo_ws.max_row + 1)
        }
        self.assertEqual(valores_resumo["Total de notas extraídas"], 1)
        self.assertEqual(valores_resumo["Duplicatas ignoradas"], 1)
        self.assertEqual(valores_resumo["Soma Valor Total (R$)"], 100.00)

    def test_documentos_de_apoio_nao_sao_marcados_como_notas_duplicadas(self):
        registros = [
            {
                "tipo_documento": "Comprovante de pagamento",
                "cnpj_empresa": "11222333000181",
                "numero_nota": "123",
                "serie": "1",
                "valor_total": 100.00,
                "status": "OK",
            },
            {
                "tipo_documento": "Comprovante de pagamento",
                "cnpj_empresa": "11222333000181",
                "numero_nota": "123",
                "serie": "1",
                "valor_total": 100.00,
                "status": "OK",
            },
        ]

        pn.marcar_duplicidades(registros)

        self.assertFalse(any(registro["duplicada"] for registro in registros))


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
            referencia_carimbo = Path(pasta) / "carimbo.png"
            caminho.write_bytes(b"imagem de teste")
            referencia_carimbo.write_bytes(b"imagem de referencia")
            with patch.object(
                pn, "_chamar_gemini_parte", return_value=([nota, recibo], "teste")
            ) as chamar_gemini:
                registros = pn.processar_arquivo(
                    client=None,
                    caminho=caminho,
                    modelo="teste",
                    categoria="diarias",
                    modelos_carimbo=[referencia_carimbo],
                )

        self.assertEqual(len(registros), 1)
        self.assertEqual(registros[0]["valor_total"], 100.00)
        self.assertTrue(registros[0]["comprovante_pagamento_detectado"])
        kwargs = chamar_gemini.call_args.kwargs
        self.assertIn("cpf_motorista", kwargs["prompt"])
        self.assertIn("nome_motorista", kwargs["prompt"])
        self.assertNotIn("carimbo", kwargs["prompt"].casefold())
        self.assertNotIn("assinatura", kwargs["prompt"].casefold())
        self.assertEqual(kwargs["modelos_carimbo"], [])

    def test_pdf_longo_gera_blocos_maiores_sob_demanda_e_atualiza_progresso(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho = Path(pasta) / "longo.pdf"
            writer = pn.PdfWriter()
            for _ in range(25):
                writer.add_blank_page(width=72, height=72)
            with caminho.open("wb") as arquivo_pdf:
                writer.write(arquivo_pdf)

            blocos, total_blocos = pn._gerar_blocos_pdf(caminho)
            dados_blocos = list(blocos)

            self.assertEqual(total_blocos, 3)
            self.assertEqual([bloco[2] for bloco in dados_blocos], [1, 10, 19])
            self.assertEqual(
                [
                    len(pn.PdfReader(io.BytesIO(bloco[0] or b"")).pages)
                    for bloco in dados_blocos
                ],
                [10, 10, 7],
            )

            progresso = []
            with patch.object(pn, "_chamar_gemini_parte", return_value=([], "teste")):
                pn.processar_arquivo(
                    client=None,
                    caminho=caminho,
                    modelo="teste",
                    block_progress_cb=lambda arquivo, bloco, total: progresso.append(
                        (arquivo, bloco, total)
                    ),
                )

        self.assertEqual(
            progresso,
            [("longo.pdf", 1, 3), ("longo.pdf", 2, 3), ("longo.pdf", 3, 3)],
        )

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

    def test_deduplicacao_de_blocos_remove_apenas_releitura_da_mesma_pagina(self):
        chave = "0" * 44
        documentos = [
            {
                "tipo_documento": "Nota fiscal",
                "chave_acesso": chave,
                "pagina_inicial": 10,
                "_bloco_idx": 1,
            },
            {
                "tipo_documento": "Nota fiscal",
                "chave_acesso": chave,
                "pagina_inicial": 10,
                "_bloco_idx": 2,
            },
            {
                "tipo_documento": "Nota fiscal",
                "chave_acesso": chave,
                "pagina_inicial": 11,
                "_bloco_idx": 2,
            },
        ]

        unicos = pn._deduplicar_notas_blocos(documentos)

        self.assertEqual(len(unicos), 2)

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

    def test_diarias_nao_exige_motorista_nem_verifica_carimbo_ou_assinatura(self):
        registro = {
            "categoria": "diarias",
            "numero_nota": "001",
            "data_emissao": "15/12/2026",
            "valor_total": 100.0,
            "cnpj_empresa": "11.222.333/0001-81",
            "nome_funcionario": "Ana Souza",
            "carimbo_detectado": None,
            "assinatura_detectada": None,
            "status_carimbo_modelo": "INCONCLUSIVO",
        }

        status, alertas = pn.auditar_dados(registro)

        self.assertEqual(status, "OK")
        self.assertEqual(alertas, "")

    def test_outras_categorias_continuam_verificando_carimbo_e_assinatura(self):
        registro = {
            "categoria": "adiantamento",
            "carimbo_detectado": None,
            "assinatura_detectada": None,
            "status_carimbo_modelo": "INCONCLUSIVO",
        }

        _, alertas = pn.auditar_dados(registro)

        self.assertIn("Presença de carimbo inconclusiva", alertas)
        self.assertIn("Presença de assinatura inconclusiva", alertas)
        self.assertIn("Correspondência do carimbo com os modelos inconclusiva", alertas)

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

    def test_banco_mantem_duplicatas_visiveis_e_exclui_dos_totais(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho_db = Path(pasta) / "notas.db"
            db.salvar_lote_e_notas(
                lote_id="duplicatas",
                modelo="teste",
                total_arquivos=2,
                excel_nome=None,
                registros=[
                    {
                        "arquivo": "original.pdf",
                        "status": "OK",
                        "valor_total": 100.00,
                        "duplicada": False,
                    },
                    {
                        "arquivo": "copia.pdf",
                        "status": "OK",
                        "valor_total": 100.00,
                        "duplicada": True,
                    },
                ],
                db_path=caminho_db,
            )

            listados = db.listar_notas_db(db_path=caminho_db)
            resumo = db.contar_resumo_db(db_path=caminho_db)
            original = next(registro for registro in listados if not registro["duplicada"])
            copia = next(registro for registro in listados if registro["duplicada"])
            duplicatas_iniciais = sum(registro["duplicada"] for registro in listados)
            db.atualizar_nota_db(original["id"], original, caminho_db)
            copia["duplicada"] = False
            db.atualizar_marcacao_duplicidade_db(copia["id"], copia, caminho_db)
            resumo_apos_edicao = db.contar_resumo_db(db_path=caminho_db)

        self.assertEqual(len(listados), 2)
        self.assertEqual(duplicatas_iniciais, 1)
        self.assertEqual(resumo["total"], 1)
        self.assertEqual(resumo["valor_total"], 100.00)
        self.assertEqual(resumo_apos_edicao["total"], 2)
        self.assertEqual(resumo_apos_edicao["valor_total"], 200.00)

    def test_banco_migra_esquema_existente_para_marcar_duplicatas(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho_db = Path(pasta) / "notas.db"
            db.inicializar_banco(caminho_db)
            with db._conectar(caminho_db) as conn:
                conn.execute("ALTER TABLE notas DROP COLUMN duplicada")

            db.inicializar_banco(caminho_db)
            with db._conectar(caminho_db) as conn:
                colunas = {
                    registro["name"]
                    for registro in conn.execute("PRAGMA table_info(notas)").fetchall()
                }

        self.assertIn("duplicada", colunas)

    def test_memoria_aprende_cpf_cnpj_validos_e_suspende_conflitos(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho_db = Path(pasta) / "notas.db"
            db.salvar_lote_e_notas(
                lote_id="aprendizado-1",
                modelo="teste",
                total_arquivos=1,
                excel_nome=None,
                registros=[
                    {
                        "arquivo": "nota.pdf",
                        "status": "OK",
                        "cpf_motorista": "529.982.247-25",
                        "nome_motorista": "João da Silva",
                        "cnpj_empresa": "11.222.333/0001-81",
                        "razao_social_emitente": "Transportes Exemplo Ltda.",
                    }
                ],
                db_path=caminho_db,
            )

            self.assertEqual(
                db.buscar_associacao_aprendida("cpf", "52998224725", caminho_db),
                "João da Silva",
            )
            self.assertEqual(
                db.buscar_associacao_aprendida("CNPJ", "11222333000181", caminho_db),
                "Transportes Exemplo Ltda.",
            )

            db.salvar_lote_e_notas(
                lote_id="aprendizado-2",
                modelo="teste",
                total_arquivos=1,
                excel_nome=None,
                registros=[
                    {
                        "arquivo": "outra.pdf",
                        "status": "OK",
                        "cpf_motorista": "52998224725",
                        "nome_motorista": "Outra Pessoa",
                        "cnpj_empresa": "11111111111111",
                        "razao_social_emitente": "CNPJ inválido",
                    }
                ],
                db_path=caminho_db,
            )

            self.assertIsNone(
                db.buscar_associacao_aprendida("CPF", "52998224725", caminho_db)
            )
            self.assertIsNone(
                db.buscar_associacao_aprendida("CNPJ", "11111111111111", caminho_db)
            )

    def test_memoria_completa_apenas_campos_ausentes(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho_db = Path(pasta) / "notas.db"
            db.salvar_lote_e_notas(
                lote_id="aprendizado",
                modelo="teste",
                total_arquivos=1,
                excel_nome=None,
                registros=[
                    {
                        "arquivo": "nota.pdf",
                        "status": "OK",
                        "cpf_motorista": "52998224725",
                        "nome_motorista": "João da Silva",
                        "cnpj_empresa": "11222333000181",
                        "razao_social_emitente": "Transportes Exemplo Ltda.",
                    }
                ],
                db_path=caminho_db,
            )

            with patch.object(db, "CAMINHO_DB", caminho_db):
                registro = {
                    "cpf_motorista": "52998224725",
                    "nome_motorista": None,
                    "cnpj_empresa": "11222333000181",
                    "razao_social_emitente": "Nome extraído pela IA",
                }
                pn._aplicar_associacoes_aprendidas(registro)

        self.assertEqual(registro["nome_motorista"], "João da Silva")
        self.assertEqual(registro["razao_social_emitente"], "Nome extraído pela IA")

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
        self.assertIn(b'id="dailyDateBase"', html)
        self.assertIn(b'id="dailyNumber"', html)
        self.assertIn(b'id="dailyAssessment"', html)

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
