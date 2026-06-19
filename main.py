from openpyxl import Workbook, load_workbook
from datetime import datetime
import os

datetime.now


def listar_arquivos():
    arquivos = [f for f in os.listdir() if f.endswith(".xlsx")]
    if len(arquivos) == 0:
        print ("\nNão á arquivos existentes agora")
        return []
    
    print(f"\n{arquivos}")
    return arquivos

def criação():
    nome = input("Digite o nome da planilha: ") + ".xlsx"
    
    wb = Workbook()
    wb.save(nome)

    print(f"\nArquivo '{nome}' criado com sucesso!")

def remover():
    arquivos = listar_arquivos() + ".xlsx"
    remover = input("Digite o nome do arquivo: ")
    if remover in arquivos:
        os.remove(remover)
        print(f"\nArquivo {remover} removido com sucesso")
    else:
        print("\nMe desculpe, mas parece que o arquivo digitado, não existe ou foi digitado incorretamente")

def renomear_arquivo():
    arquivos = listar_arquivos()
    if len(arquivos) == 0:
        print ("\nNão á arquivos existentes agora")
        return []
    
    nome = input("\nDigite o nome do arquivo que deseja renomear: ") + ".xlsx"
    if nome in arquivos:
        novo_nome = input("\nDigite o novo nome do arquivo: ") + ".xlsx"
        os.rename(nome, novo_nome)
        print (f"\nArquivo {novo_nome}, foi renomeado com sucesso!")
    else:
        print(f"\nInfelizmente o arquivo não existe ou foi escrito de forma incorreta")

def escrever():
    arquivos = listar_arquivos()
    if len(arquivos) == 0:
        print ("\nNão á arquivos existentes agora")
        return []
    
    nome = input("\nDigite o nome do arquivo que deseja escrever: ") + ".xlsx"
    if nome in arquivos:
        escrita = input("\nPode começar a escrever: ")
        wb = load_workbook(nome)
        ws = wb.active
        ws.append([datetime.now().strftime("%Y-%m-%d %H:%M:%S"), escrita])
        wb.save(nome)
        print(f"\nTexto salvo em '{nome}' com sucesso!")
    else:
        print("\nMe desculpe, mas parece que o arquivo digitado, não existe ou foi digitado incorretamente")
        




while True:
    try:
        opções = int(input("\nOque deseja fazer agora?\n1.Listar arquivos\n2.Criar arquivos\n3.Remover arquivos\n4.Renomear arquivos\n5.Escrever no arquivo\n6.Sair\n"))
        match opções:
            case 1:
                listar_arquivos()
            case 2:
                criação()
            case 3:
                remover()
            case 4:
                renomear_arquivo()
            case 5:
                escrever()
            case 6:
                break
            case _:
                print("Comando não reconhecido")
    except ValueError:
        print ("Você deve usar apenas números")

