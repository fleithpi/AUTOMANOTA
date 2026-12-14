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
- Ao lado do título **1. Escolha o tipo de prestação de contas**, deve aparecer o seletor de lote (`Testar 5 notas`, `Processar 15 notas`, etc.) e o botão **`Processar pasta entrada_notas (67)`**.
- Antes do envio, selecione **Comissão**, **Adiantamento** ou **Diárias**. A categoria é salva com cada registro.
- Em **Diárias**, preencha **`A PARTIR DE`** e **`Número de diárias`** para receber um parecer temporal. Cada nota/cupom fiscal deve ter data igual ou posterior à data inicial; comprovantes e boletos não entram nessa checagem. Nota/cupom sem data válida deixa o parecer inconclusivo. O número de diárias é informado no parecer, sem estabelecer uma data final.
- Para comparar carimbos, envie imagens de referência (PNG/JPG/JPEG/WEBP) em **Modelos de carimbo**. A IA também identifica assinatura visível; resultados inconclusivos permanecem para revisão humana.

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
- PDFs extensos mostram também o bloco em processamento. Eles são enviados em blocos de até 10 páginas com uma página de sobreposição para reduzir chamadas repetidas sem perder notas que atravessam a divisão.
- Para evitar sobrecarregar o computador ou atingir limites da API, comece com `1` leitura simultânea e aumente somente se o equipamento e a cota permitirem.

---

## Passo 3: Conferir Resultados, Revisão e Edição Manual

Quando o processamento terminar, aparecerá a seção **2. Resultado da Auditoria e Exportação**:

1. **Indicadores (KPIs)**: confira `Total`, `Status OK`, `Para Revisão`, `Com Erro`, `Soma Total` e `ISS / ICMS`.
2. **Filtros fiscais e de prestação de contas**:
   - Clique nos botões **`Todas`**, **`OK`**, **`Revisar`**, **`Erro`** para filtrar por status.
   - Use **`Filtrar CNPJ Vendedor...`** (emitente) e **`Filtrar CNPJ/CPF Comprador...`** (destinatário), digitando com ou sem pontuação ou escolhendo uma das sugestões da lista.
   - Também é possível filtrar por categoria, razão social do emissor, nome do funcionário/servidor, local de entrega e presença de carimbo/assinatura.
   - Use **`Comprovante: sim/não/inconclusivo`** para localizar notas com comprovante de pagamento. A tabela mostra também o valor do comprovante e do boleto e informa se cada valor confere com a nota.
   - Em PDFs com nota, boleto e comprovante, confira se a planilha mantém uma única linha/valor de despesa. Se o valor divergir ou a associação não for única, o registro deve ficar para revisão.
   - No fluxo **Comissão**, o destinatário é comparado com `28.750.530/0073-36` e o endereço de entrega deve conter **Rua Marques Guimarães** (aceita abreviação `R.` e variações de acento/maiúsculas). Endereço ausente ou diferente gera `REVISAR`. O CNPJ foi confirmado, mas não passa na validação padrão dos dígitos verificadores e continuará gerando alerta de revisão.
   - Use a busca geral para procurar por CPF/nome do motorista, funcionário, município da empresa, chave ou arquivo.
   - Quando algum filtro estiver ativo, aparece o botão **`Baixar Filtradas (.xlsx)`** para exportar somente as notas filtradas.
3. **Banco Local (`saida/notas.db`)**:
   - As notas extraídas (incluindo múltiplas notas de um mesmo PDF) são gravadas automaticamente em `saida/notas.db`; boletos e comprovantes são vinculados às notas e não somados como despesas adicionais.
   - A memória local aprende associações entre CPF completo e motorista e entre CNPJ válido e empresa, inclusive destinatários. Quando uma associação única já conhecida surgir em uma nota, ela completa somente o nome ausente; nomes extraídos não são sobrescritos. Se o mesmo documento aparecer associado a nomes diferentes, o preenchimento automático fica suspenso para aquele documento; confirme manualmente.
   - Clique em **`Banco Local`** no topo para consultar, filtrar por categoria, CNPJ/razão social do emissor, funcionário, local de entrega, carimbo ou assinatura e exportar o histórico acumulado.
4. **Reprocessar falhas**: se alguma nota ainda falhar por oscilação da API (`ERRO`), clique no botão **`Reprocessar somente ERRO`** no topo dos resultados para tentar novamente apenas as que falharam, sem gastar cota nas que já deram `OK`.
5. **Inspeção e Correção Lado a Lado**:
   - Clique em qualquer linha da tabela (de preferência uma com status `REVISAR`).
   - Será aberta uma janela com o **PDF (já na página daquela nota) ou imagem original à esquerda** e os **campos extraídos à direita** (`Nome do Funcionário`, `Local da Entrega`, `Carimbo`, `Assinatura`, além dos campos fiscais).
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

---

## Ideia para disponibilizar pela internet

Para uso real com domínio, hospede o Flask em um serviço Linux/VPS, aponte o DNS do domínio para o servidor e coloque Nginx ou Caddy na frente para HTTPS. Antes de abrir o acesso público, adapte a persistência: PostgreSQL gerenciado para notas e associações aprendidas, armazenamento privado persistente para arquivos e Redis com uma fila de tarefas para processamentos longos. Hoje o app usa SQLite em `saida/`, mantém tarefas em memória e inicia um servidor de desenvolvimento local, portanto não deve ser publicado diretamente dessa forma.

Como CPF é dado pessoal, proteja o sistema com login e permissões, mantenha a chave Gemini somente em variável de ambiente, use HTTPS, limite quem pode consultar/exportar documentos, configure backups criptografados e defina retenção e exclusão de dados de acordo com a LGPD. Uma implantação inicial pode usar um VPS com domínio próprio; para crescer, separar aplicação, banco e armazenamento facilita escalar e recuperar os dados.
