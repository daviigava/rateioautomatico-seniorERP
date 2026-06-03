import re
import os
import time
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

import pyautogui
from openpyxl import Workbook, load_workbook


# ====== CONFIGURACOES ======
ARQUIVO = "centros_custo.xlsx"
CAMPO_CC = (239, 579)  # ajuste para sua tela

pyautogui.PAUSE = 0.4
pyautogui.FAILSAFE = True


def limpar_tela():
    os.system("cls" if os.name == "nt" else "clear")


def aguardar_enter():
    print()
    input("Pressione ENTER para voltar ao menu...")


def formatar_valor(valor):
    if valor is None:
        return None

    if isinstance(valor, str):
        valor = valor.strip().replace(".", "").replace(",", ".")

    try:
        numero = Decimal(str(valor))
    except InvalidOperation:
        return None

    numero = numero.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{numero:.2f}".replace(".", ",")


def valor_decimal(valor):
    return Decimal(valor.replace(",", "."))


def formatar_moeda(valor):
    return f"{valor:.2f}".replace(".", ",")


def ler_rateio_do_excel(caminho=ARQUIVO):
    wb = load_workbook(caminho, data_only=True)
    ws = wb.active

    dados = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        cc, valor, *_ = row

        if cc is None or valor is None:
            continue

        cc = str(cc).strip()
        valor = formatar_valor(valor)

        if cc and valor:
            dados.append((cc, valor))

    return dados


def ler_texto_colado():
    print()
    print("Cole o texto do rateio abaixo.")
    print("Depois aperte ENTER em uma linha vazia para continuar.")
    print()

    linhas = []
    while True:
        linha = input()
        if not linha.strip():
            break
        linhas.append(linha)

    return "\n".join(linhas)


def extrair_rateio_do_texto(texto):
    padrao = re.compile(r"\b(\d{5})\s*=\s*(?:R\$\s*)?(\d+,\d{1,2})\b")
    dados = []

    for cc, valor in padrao.findall(texto):
        valor = formatar_valor(valor)
        if valor:
            dados.append((cc, valor))

    return dados


def calcular_total(dados):
    total = Decimal("0.00")
    for _, valor in dados:
        total += valor_decimal(valor)
    return total


def salvar_excel(dados, caminho=ARQUIVO):
    wb = Workbook()
    ws = wb.active
    ws.title = "Centros de Custo"
    ws.append(["Centro de custo", "Valor"])

    for cc, valor in dados:
        ws.append([cc, Decimal(valor.replace(",", "."))])

    wb.save(caminho)


def mostrar_resumo(dados):
    if not dados:
        print("Nenhum centro de custo foi encontrado.")
        return False

    print()
    print(f"Foram encontrados {len(dados)} lancamentos:")
    for cc, valor in dados:
        print(f"  {cc} = {valor}")

    print()
    print(f"Total do rateio: {formatar_moeda(calcular_total(dados))}")
    return True


def confirmar_dados(dados):
    if not mostrar_resumo(dados):
        return False

    print()
    resposta = input("Continuar? (S/N): ").strip().lower()
    return resposta in ("s", "sim")


def executar_lancamento(dados, ja_confirmado=False):
    if not ja_confirmado and not confirmar_dados(dados):
        return

    print()
    print("Abra a tela do Senior. A automacao comeca em 5 segundos.")
    print("Para abortar, mova o mouse para o canto superior esquerdo.")
    time.sleep(5)

    pyautogui.click(*CAMPO_CC)

    for cc, valor in dados:
        pyautogui.write(cc)
        pyautogui.press("tab")
        pyautogui.write(valor, interval=0.05)
        pyautogui.press("down")

    limpar_tela()
    print("Lancamento finalizado.")
    print(f"Total lancado: {formatar_moeda(calcular_total(dados))}")
    print(f"Quantidade: {len(dados)} centros de custo")
    aguardar_enter()


def menu():
    while True:
        limpar_tela()
        print()
        print("====== RATEIO ======")
        print("1 - Executar planilha existente")
        print("2 - Inserir rateio no programa e executar")
        print("3 - Colar rateio e apenas salvar planilha")
        print("4 - Sair")
        print()

        opcao = input("Escolha uma opcao: ").strip()

        if opcao == "1":
            dados = ler_rateio_do_excel()
            executar_lancamento(dados)
        elif opcao == "2":
            texto = ler_texto_colado()
            dados = extrair_rateio_do_texto(texto)

            if confirmar_dados(dados):
                salvar_excel(dados)
                print(f"Arquivo {ARQUIVO} salvo com sucesso.")
                executar_lancamento(dados, ja_confirmado=True)
        elif opcao == "3":
            texto = ler_texto_colado()
            dados = extrair_rateio_do_texto(texto)

            if confirmar_dados(dados):
                salvar_excel(dados)
                limpar_tela()
                print(f"Arquivo {ARQUIVO} salvo com sucesso.")
                print(f"Total salvo: {formatar_moeda(calcular_total(dados))}")
                print(f"Quantidade: {len(dados)} centros de custo")
                aguardar_enter()
        elif opcao == "4":
            break
        else:
            print("Opcao invalida.")


if __name__ == "__main__":
    menu()
