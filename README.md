# Fechamento de Caixa

Programa simples para Windows que confere se o que entrou no caixa bate com o total vendido no sistema.

## Baixar e usar

1. Baixe o `Fechamento.de.Caixa.exe` na página de [versões](../../releases/latest).
2. Dê dois cliques. Não precisa instalar nada.

O programa não tem assinatura digital, então o Windows pode mostrar um aviso na primeira vez. Clique em "Mais informações" e depois em "Executar assim mesmo".

## A conta

```
  dinheiro contado − troco inicial + retiradas
+ cartão + Pix fora da maquininha + vendas a prazo
− recebimentos de fiado
= total apurado
```

O total apurado é comparado com o total vendido no sistema, e o resultado aparece na hora: **BATEU**, **SOBROU** ou **FALTOU**.

- **Retiradas:** dinheiro que saiu da gaveta durante o dia (sangria, pagamento de fornecedor).
- **Pix fora da maquininha:** o Pix feito na maquininha entra junto com o cartão.
- **Recebimentos de fiado:** dívida antiga paga hoje. O dinheiro entrou, mas não é venda de hoje, por isso é descontado.

Há também uma calculadora: Enter faz a conta e a barra de espaço envia o resultado para o campo indicado em "Usar em".

## Dois caixas na mesma planilha

1. Em cada computador, escolha **Caixa 1** ou **Caixa 2** no alto da janela.
2. Clique em **Escolher pasta da planilha** e selecione a mesma pasta compartilhada da rede.

As duas escolhas ficam guardadas em cada computador. Os fechamentos vão para `historico_fechamentos.csv`, que abre no Excel e tem uma coluna dizendo de qual caixa é cada linha. Se a planilha estiver aberta no Excel, feche antes de salvar.

Use a mesma versão do programa nos dois computadores. Prefira uma pasta compartilhada da rede: em pastas sincronizadas pela nuvem, como OneDrive e Google Drive, dois salvamentos próximos podem gerar cópias em conflito.

## Rodar pelo código

Precisa de Python 3.12 ou mais novo no Windows, sem outras dependências:

```
python fechamento_caixa.pyw
```

Para gerar o `.exe`:

```
pip install pyinstaller
pyinstaller --onefile --windowed --name "Fechamento de Caixa" --icon icone.ico --add-data "icone.ico;." fechamento_caixa.pyw
```
