# Rateio Senior

Automacao simples para lancar rateios no Senior a partir de uma planilha ou de um texto colado no programa.

## O que o programa faz

O programa le centros de custo e valores, confere o total e automatiza a digitacao no Senior.

Ele aceita rateios neste formato:

```text
10102 = 163,63 / 10802 = 293,30 / 20402 = 350,18
```

Tambem aceita valores com `R$`:

```text
10102 = R$ 172,05 / 20402 = R$ 1139,9
```

Quando o valor vem com uma casa decimal, o programa completa automaticamente:

```text
1139,9 -> 1139,90
```

## Opcoes do menu

```text
1 - Executar planilha existente
2 - Inserir rateio no programa e executar
3 - Colar rateio e apenas salvar planilha
4 - Sair
```

### 1 - Executar planilha existente

Usa o arquivo `centros_custo.xlsx` que esta na pasta.

O programa le a planilha, mostra os lancamentos encontrados, mostra o total e depois executa o lancamento no Senior.

### 2 - Inserir rateio no programa e executar

Permite colar o rateio direto no programa.

O programa separa os centros de custo, calcula o total, salva a planilha `centros_custo.xlsx` e executa o lancamento no Senior.

### 3 - Colar rateio e apenas salvar planilha

Permite colar o rateio direto no programa, mas sem executar no Senior.

Essa opcao apenas gera/atualiza a planilha `centros_custo.xlsx`.

### 4 - Sair

Fecha o programa.

## Como usar

1. Abra o Senior na tela de lancamento.
2. Abra o `main.exe`.
3. Escolha a opcao desejada.
4. Confira os centros de custo e o total.
5. Confirme para iniciar.
6. Nao mexa no mouse/teclado durante a automacao.

Para cancelar a automacao durante a execucao, mova o mouse para o canto superior esquerdo da tela.

## Arquivos principais

```text
app.py              Codigo-fonte do programa
centros_custo.xlsx  Planilha usada pelo programa
dist/main.exe       Executavel gerado
```

## Como gerar o executavel

Com as dependencias instaladas, rode:

```powershell
python -m PyInstaller --onefile --name main app.py
```

O executavel sera criado em:

```text
dist/main.exe
```

## Dependencias

```text
pyautogui
openpyxl
pyinstaller
```

## Melhor forma de subir no Git

Suba no Git apenas os arquivos de codigo e documentacao:

```text
app.py
README.md
.gitignore
centros_custo.xlsx
```

Evite subir pastas geradas automaticamente, como:

```text
build
dist
__pycache__
```

Se quiser compartilhar o `.exe`, o ideal e anexar o `dist/main.exe` em uma release do GitHub.
