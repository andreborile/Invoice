# Gerador de Orçamentos

Este projeto é um script em Python que gera orçamentos automaticamente a partir de dados em uma planilha Excel, utilizando um template em Word (.docx).

## Descrição

O script lê uma lista de itens pedidos de um arquivo Excel, calcula os totais com desconto opcional, e preenche um template de documento Word com as informações do cliente, itens e valores finais.

## Requisitos

- Python 3.6 ou superior
- Bibliotecas listadas em `requirements.txt`

## Instalação

1. Clone ou baixe o repositório.
2. Instale as dependências:
   ```
   pip install -r requirements.txt
   ```

## Uso

1. Prepare os arquivos necessários:
   - `Modelo.docx`: Template do documento Word com placeholders Jinja2 (ex: {{ nome_cliente }}, {{ lista_itens }}, etc.)
   - `tabela.xlsx`: Planilha Excel com colunas 'cod', 'descritivo', 'vl_unit'

2. Configure as variáveis no início do `main.py`:
   - `NOME_TEMPLATE`: Caminho para o template
   - `NOME_SAIDA`: Nome do arquivo de saída
   - `NOME_ARQUIVO_EXCEL`: Caminho para a planilha Excel
   - `NOME_ABA`: Nome da aba na planilha
   - `DESCONTO_PERCENTUAL`: Percentual de desconto (ex: 0.10 para 10%)
   - Dados fixos no `contexto_base`
   - Lista de pedidos em `LISTA_DE_PEDIDOS`

3. Execute o script:
   ```
   python main.py
   ```

O script gerará o documento final com o nome especificado em `NOME_SAIDA`.

## Estrutura do Projeto

- `main.py`: Script principal
- `requirements.txt`: Dependências Python
- `Modelo.docx`: Template do documento (deve ser criado pelo usuário)
- `tabela.xlsx`: Planilha com dados dos itens (deve ser criada pelo usuário)

## Licença

Este projeto é de código aberto. Use por sua conta e risco.