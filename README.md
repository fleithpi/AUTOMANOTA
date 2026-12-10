# Automação de Verificação de Modelos de Notas Fiscais e Pagamentos de Alto Valor

Sistema desenvolvido para otimizar a **gestão contábil e a auditoria financeira**, utilizando Inteligência Artificial (Google Gemini) para ler documentos em PDF, identificar automaticamente os modelos de notas fiscais e sinalizar lançamentos de valores elevados — como folhas de pagamento de funcionários, contratos e faturas de fornecedores.

---

## O que esta automação faz

* **Identificação de Modelos Fiscais:** Classifica automaticamente o padrão de cada documento analisado (NF-e, NFS-e, fatura, recibo ou comprovante bancário).
* **Auditoria de Valores Altos:** Destaca pagamentos críticos que exigem dupla conferência contábil, como folha salarial de funcionários e repasses de alto valor a fornecedores.
* **Extração Estruturada de Dados:** Lê CNPJ/CPF, data de emissão, competência, descrição e valor total diretamente de PDFs digitais ou digitalizados (fotos/scanner).
* **Agilidade no Fechamento:** Reduz o tempo de triagem manual de lotes de documentos e minimiza erros de digitação na conciliação com balancetes.

---

## Pré-requisitos

Antes de iniciar, certifique-se de ter:

* **Python 3.10 ou superior** instalado no computador.
* **Git** instalado (ou a opção de baixar o projeto em `.zip` pelo GitHub).
* **Chave de API do Google Gemini**, que pode ser gerada gratuitamente no [Google AI Studio](https://aistudio.google.com/apikey).

---

## Passo a Passo de Instalação e Configuração

### 1. Baixar o projeto do GitHub
Abra o terminal (**PowerShell**) na pasta onde deseja salvar o sistema e execute:

```powershell
git clone [https://github.com/seu-usuario/seu-repositorio.git](https://github.com/seu-usuario/seu-repositorio.git)
cd seu-repositorio
```

*(Caso prefira, clique no botão verde **Code > Download ZIP** aqui no GitHub, extraia a pasta e abra o PowerShell dentro dela.)*

### 2. Instalar as bibliotecas necessárias
Ainda no PowerShell, dentro da pasta do projeto, instale as dependências:

```powershell
pip install -r requirements.txt
```

### 3. Configurar a Chave de API (Criação do arquivo `.env`)
Para que o sistema se conecte à IA com segurança, siga estes passos simples para gerar o arquivo de configuração:

1. Clique com o botão direito na sua Área de Trabalho (ou dentro da pasta) e crie um **Novo Documento de Texto** (Bloco de Notas).
2. Cole o comando abaixo dentro desse documento de texto:

```powershell
Set-Content -Path ".env" -Value "GEMINI_API_KEY=COLE_SUA_CHAVE_AQUI" -Encoding utf8
```

3. Apague apenas o texto `COLE_SUA_CHAVE_AQUI` e cole a sua chave real da API do Google Gemini no lugar (mantenha as aspas e o prefixo `GEMINI_API_KEY=`).
4. Copie a linha inteira já editada do documento de texto, cole no terminal (**PowerShell**) dentro da pasta do projeto e pressione **Enter**.
5. Pronto: o arquivo **`.env`** será criado automaticamente na pasta raiz do projeto com a codificação **UTF-8** correta. *(Após executar o comando, você já pode excluir o documento de texto temporário.)*

---

## Como Usar

1. Coloque os arquivos `.pdf` das notas fiscais, folhas de pagamento e comprovantes de fornecedores na pasta de entrada do sistema (ex.: `notas/`).
2. No PowerShell, inicie a execução do programa:

```powershell
python app.py
```

3. Aguarde a leitura do lote e confira o resultado com a separação por modelo fiscal e o destaque para os documentos de alto valor.

---

## Segurança no GitHub

O arquivo **`.env`** criado no passo 3 guarda a sua chave privada da API e **nunca deve ser compartilhado publicamente**. Este repositório possui um arquivo `.gitignore` configurado para bloquear o envio automático do `.env` ao GitHub, mantendo suas credenciais protegidas sempre que você atualizar o código.
