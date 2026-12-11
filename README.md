# Automação do beneficiamento (SAP + Risk)

Automação em Python que fiz durante meu estágio no PCP da área de Extrusão, para o processo de beneficiamento dos perfis de alumínio.

Antes, cada carga que chegava precisava ser lançada à mão: copiar o romaneio para a planilha de acompanhamento, consultar estoque e carteira no SAP, fazer a transferência de estoque lote por lote, corrigir o fator de conversão de cada lote, abrir as ordens de produção uma a uma e depois apontar tudo de novo no Risk. Era repetitivo e fácil de errar.

Com a automação, eu só informo a carga e os scripts fazem o resto.

## O que cada script faz

**`beneficiamento_sap.py`**

1. Lê o romaneio da carga e adiciona as linhas novas na planilha de acompanhamento, mantendo fórmulas e formatação.
2. Exporta o estoque (MB52) e a carteira do SAP e preenche a planilha com esses dados.
3. Faz a transferência de estoque de cada lote na MIGO (movimento 311).
4. Calcula o fator de conversão (peso / peças) e corrige a característica do lote na MSC2N.
5. Converte as ordens planejadas em ordens de produção na CO40, ajustando o roteiro conforme o acabamento (anodizado, polido, pintado ou natural), e grava o número da OP na planilha.
6. Roda a POIT para enviar as ordens ao sistema seguinte.

**`beneficiamento_risk.py`**

Conecta no Risk por Telnet, entra no gerenciador da Extrusão e, para cada OP da carga, confere OP, peças e peso na tela antes de informar a cesta e o lote e confirmar o apontamento.

**`calculo_data_op.py`**

Script de apoio que calcula a data final das ordens de produção.

## Tecnologias

- Python (pandas, openpyxl, asyncio)
- SAP GUI Scripting (pywin32)
- Telnet (telnetlib3) para o Risk
- Excel como base de controle

## Como rodar

1. Instale as dependências: `pip install -r requirements.txt`
2. Copie `config.example.py` para `config.py` e preencha com os dados reais (IP do servidor, caminhos, códigos do SAP, nome da carga).
3. Com o SAP já logado, rode `python beneficiamento_sap.py`.
4. Depois rode `python beneficiamento_risk.py`. O usuário e a senha do Risk são pedidos na hora e não ficam salvos.

O `config.py` e as planilhas estão no `.gitignore`, então nenhum dado interno da empresa fica no repositório.

## Vídeo

Demonstração da automação rodando: [demo/automacao-beneficiamento.mp4](demo/automacao-beneficiamento.mp4)

Usuário, nomes de servidores e outras informações internas foram borrados no vídeo.

---

Feito por Douglas Lopes, estudante de Engenharia da Computação na Facens.
