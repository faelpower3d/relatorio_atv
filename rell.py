from datetime import date, datetime
import pandas as pd
import os

# Lista para armazenar as atividades na sessão atual
atividades = []


def adicionar_atividade():
    data = date.today().strftime("%d/%m/%Y")    
    local = input("Digite o local: ")
    setor = input("Digite o setor: ")
    atividade = input("Digite a atividade: ")
    os = input("Digite o número da OS: ")
    
    # Adiciona os dados à lista
    atividades.append({
        "Data": data,
        "Local": local,
        "Setor": setor,
        "Atividade": atividade,
        "OS": os
    })
    print()
    print("\033[32mAtividade adicionada com sucesso!\033[0m \n")
    
    # Salva automaticamente no Excel
    salvar_excel()

def visualizar_atividade_dia():    
    data_dia = date.today().strftime("%d/%m/%Y")  
    print(f"\nAtividades do dia {data_dia}:")
    encontrado = False
    # Carrega atividades do arquivo Excel, se existir
    df_existente = carregar_atividades_existentes()
    for atividade in atividades + (df_existente.to_dict('records') if not df_existente.empty else []):
        if atividade["Data"] == data_dia:
            print(f"\n \033[33mLocal: {atividade['Local']} \n Setor: {atividade['Setor']} \n Atividade: {atividade['Atividade']} \n OS: {atividade['OS']}\033[0m")
            encontrado = True
        print()            
            
    if not encontrado:
        print("Nenhuma atividade encontrada para esta data.\n")

def visualizar_atividade_total():
    # Carrega atividades do arquivo Excel, se existir
    df_existente = carregar_atividades_existentes()
    todas_atividades = atividades + (df_existente.to_dict('records') if not df_existente.empty else [])
    
    if not todas_atividades:
        print("Nenhuma atividade registrada.\n")
        return
    print("\nTodas as atividades:")
    for atividade in todas_atividades:
        print(f"\n \033[33mData: {atividade['Data']} \n Local: {atividade['Local']} \n Setor: {atividade['Setor']} \n Atividade: {atividade['Atividade']} \n OS: {atividade['OS']}\033[0m")
    print()

def carregar_atividades_existentes():
    """Carrega atividades de um arquivo Excel existente, se houver."""
    try:
        if os.path.exists("relatorio_atividades.xlsx"):
            df = pd.read_excel("relatorio_atividades.xlsx")
            # Garante que as datas no DataFrame sejam strings no formato DD/MM/AAAA
            if 'Data' in df.columns and not df.empty:
                # Usa dayfirst=True para interpretar datas no formato DD/MM/AAAA
                df['Data'] = pd.to_datetime(df['Data'], errors='coerce', dayfirst=True).dt.strftime("%d/%m/%Y")
            return df
        return pd.DataFrame(columns=["Data", "Local", "Setor", "Atividade", "OS"])
    except Exception as e:
        print(f"Erro ao carregar o arquivo Excel existente: {e}\n")
        return pd.DataFrame(columns=["Data", "Local", "Setor", "Atividade", "OS"])

def salvar_excel():
    if not atividades:
        print("Nenhuma atividade para salvar.\n")
        return
    try:
        import openpyxl  # Verifica se o openpyxl está instalado
        # Carrega atividades existentes do arquivo Excel, se houver
        df_existente = carregar_atividades_existentes()
        # Cria DataFrame com as atividades da sessão atual
        df_novo = pd.DataFrame(atividades)
        # Combina atividades existentes com as novas
        df_final = pd.concat([df_existente, df_novo], ignore_index=True)
        # Salva no arquivo Excel
        df_final.to_excel("relatorio_atividades.xlsx", index=False)
        
    except ModuleNotFoundError:
        print("Erro: O módulo 'openpyxl' não está instalado. Instale com 'pip install openpyxl'.\n")
    except Exception as e:
        print(f"Erro ao salvar o arquivo Excel: {e}\n")

def main():
    while True:
        try:
            resp = int(input("""\033[36m[1] Adicionar Atividade
[2] Visualizar Atividade do Dia
[3] Visualizar Atividade Total
[0] Sair\033[0m
Escolha uma opção: """))
            
            if resp == 1:
                adicionar_atividade()
            elif resp == 2:
                visualizar_atividade_dia()
            elif resp == 3:
                visualizar_atividade_total()
            elif resp == 0:
                print("Saindo do programa...")
                break
            else:
                print("Opção inválida! Tente novamente.\n")
        except ValueError:
            print("Por favor, digite um número válido.\n")

if __name__ == "__main__":
    main()
