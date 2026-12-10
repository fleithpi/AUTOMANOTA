# Guia de Testes — AutomaNota Web

Este guia mostra passo a passo como testar a interface web do **AutomaNota** com segurança antes de processar todo o lote real.

---

## Pré-requisitos rápidos

1. Confirme que o arquivo `.env` na pasta do projeto contém a chave `GEMINI_API_KEY=...`.
2. (Opcional) Caso queira instalar ou conferir dependências no terminal:
   ```powershell
   pip install -r requirements.txt
   ```

---

## Passo 1: Iniciar o App Web

Você tem duas formas de abrir:

- **Forma simples**: dê um **duplo clique** no arquivo `iniciar_app.bat`.
- **Pelo terminal (PowerShell)**:
  ```powershell
  python app.py
  ```

O servidor iniciará em `http://127.0.0.1:5000` e abrirá o navegador automaticamente.

### O que verificar ao abrir a página:
- No canto superior direito, o indicador deve mostrar **verde**: `API pronta (gemini-3.5-flash-lite)`.
- Ao lado do título **1. Enviar ou selecionar notas fiscais**, deve aparecer o seletor de lote (`Testar 5 notas`, `Processar 15 notas`, etc.) e o botão **`Processar pasta entrada_notas (67)`**.

---

## Passo 2: Teste Controlado (Recomendado — sem mexer nos 66 arquivos reais)

Para testar rapidamente gastando poucos créditos de API e **sem tirar seus arquivos originais do lugar**:

1. **Desmarque** a opção:
   `[ ] Mover notas para processadas/ e erros_revisao/ após gerar Excel`
   *(Assim, se quiser repetir o teste, nenhuma nota sai de `entrada_notas/`.)*
2. Na caixa **"Jogue suas notas fiscais aqui"**, arraste **2 ou 3 arquivos** de teste (ou escolha **`Testar 5 notas`** no seletor ao lado do botão da pasta `entrada_notas`).
3. Mantenha marcado **`Fallback automático entre modelos`** e **`1 (Free Tier - Seguro)`** em Leituras simultâneas para evitar bloqueio por limite de requisições por minuto (`429`).
4. Clique em **`Processar Notas com IA`** (ou no botão da pasta).

### O que verificar durante o processamento:
- O painel de progresso aparece mostrando barra de progresso, contador (`0 / N` até `N / N`) e o log em tempo real com o status de cada arquivo (`[OK]`, `[REVISAR]` ou `[ERRO]`).

---

## Passo 3: Conferir Resultados, Revisão e Edição Manual

Quando o processamento terminar, aparecerá a seção **2. Resultado da Auditoria e Exportação**:

1. **Indicadores (KPIs)**: confira `Total`, `Status OK`, `Para Revisão`, `Com Erro`, `Soma Total` e `ISS / ICMS`.
2. **Filtros por CNPJ Vendedor, CNPJ Comprador e Busca**:
   - Clique nos botões **`Todas`**, **`OK`**, **`Revisar`**, **`Erro`** para filtrar por status.
   - Use **`Filtrar CNPJ Vendedor...`** (emitente) e **`Filtrar CNPJ/CPF Comprador...`** (destinatário), digitando com ou sem pontuação ou escolhendo uma das sugestões da lista.
   - Use a busca geral para procurar por CPF/nome do motorista, município da empresa, chave ou arquivo.
   - Quando algum filtro estiver ativo, aparece o botão **`Baixar Filtradas (.xlsx)`** para exportar somente as notas filtradas.
3. **Banco Local (`saida/notas.db`)**:
   - Todas as notas extraídas (incluindo múltiplas notas de um mesmo PDF) são gravadas automaticamente em `saida/notas.db`.
   - Clique em **`Banco Local`** no topo para consultar, filtrar por CNPJ Vendedor/Comprador e exportar o histórico acumulado.
4. **Reprocessar falhas**: se alguma nota ainda falhar por oscilação da API (`ERRO`), clique no botão **`Reprocessar somente ERRO`** no topo dos resultados para tentar novamente apenas as que falharam, sem gastar cota nas que já deram `OK`.
5. **Inspeção e Correção Lado a Lado**:
   - Clique em qualquer linha da tabela (de preferência uma com status `REVISAR`).
   - Será aberta uma janela com o **PDF (já na página daquela nota) ou imagem original à esquerda** e os **campos extraídos à direita** (`CPF Motorista`, `Nome do Motorista`, `CNPJ Empresa`, `Município Empresa`, `Data`, `Hora`, `Valor`, `Chave`, etc.).
   - Corrija algum campo (ex.: `Número da Nota` ou `Data Emissão`) e clique em **`Salvar e Reauditar`**.
   - Verifique se o status da nota é recalculado (ex.: mudando de `REVISAR` para `OK`) e se a tabela/totais atualizam automaticamente.

---

## Passo 4: Conferir a Planilha Excel Gerada

1. Clique no botão verde **`Baixar Planilha Excel (.xlsx)`**.
2. Abra o arquivo baixado no Excel (ou LibreOffice) e verifique:
   - **Aba `Notas Fiscais`**: cabeçalho formatado, filtro ativo, colunas ajustadas sem `###`, datas ordenáveis (`DD/MM/AAAA`), valores numéricos formatados e linha **`TOTAL GERAL:`** com fórmulas `=SUM(...)`.
   - **Aba `Resumo`**: totais de arquivos por status + **Soma Valor Total (R$)** e **Soma ISS / ICMS (R$)**.
   - Se você editou alguma nota no Passo 3, confirme que a correção já aparece na planilha baixada.
3. Na página web, clique em **`Histórico de Planilhas`** no topo direito e confirme que os arquivos `.xlsx` da pasta `saida/` aparecem listados para download.

---

## Passo 5: Teste em Lote com Movimentação (Quando aprovar os passos anteriores)

Quando quiser processar os arquivos da pasta `entrada_notas/`:

1. **Marque novamente** a opção `[x] Mover notas para processadas/ e erros_revisao/ após gerar Excel`.
2. Deixe `Leituras simultâneas` em **`4 (Padrão)`**.
3. Clique em **`Processar pasta entrada_notas (66)`**.
4. Ao final, verifique:
   - Notas `OK` movidas para `processadas/`.
   - Notas `REVISAR` ou `ERRO` movidas para `erros_revisao/`.
   - Planilha completa salva em `saida/notas_fiscais_AAAAMMDD_HHMMSS.xlsx`.
   - Log detalhado em `saida/execucao.log`.

---

## Como encerrar o App

Feche a janela preta do terminal aberta pelo `iniciar_app.bat` (ou pressione `Ctrl + C` no PowerShell).
