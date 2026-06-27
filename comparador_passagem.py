# Importar bibliotecas
import pandas as pd
import requests
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows

import os
from dotenv import load_dotenv

load_dotenv()  # Carrega o arquivo .env

# Configurar as rotas
# origem = "SAO"
# destino = "NYC"
# data_voo = "2026-12-15"

# Buscar as informações via API
api_key = os.getenv("AVIATIONSTACK_API_KEY")


def extrair_dados_voos(origem_icao, destino_icao):
    print('Extraindo dados de voos...')

    url = "http://api.aviationstack.com/v1/flights"

    # Parâmetros de busca
    params = {
        'access_key': api_key,
        'dep_iata': origem_icao,  # Permite escolher o aeroporto de partida
        'limit': 20  # Traz os últimos 20 voos agendados
    }

    try:
        response = requests.get(url, params=params)
        # Garante que erros de conexão quebrem o script de forma limpa
        response.raise_for_status()
        dados_json = response.json()

        # A API retorna os voos dentro de uma lista chamada 'data'
        voos_brutos = dados_json.get('data', [])

        dados_formatados = []
        for voo in voos_brutos:
            # Filtrando por destino desejado
            if voo['arrival']['iata'] == destino_icao:
                dados_formatados.append({
                    "companhia": voo['airline']['name'],
                    "voo": voo['flight']['number'],
                    "status": voo['flight_status'],
                    "horario_partida": voo['departure']['scheduled'],
                    "aeroporto_chegada": voo['arrival']['airport']
                })

        if not dados_formatados:
            print(
                f'Nenhum voo direto recente encontrado de {origem_icao} para {destino_icao} nos dados retornados.')
            # para evitar erros, vamos pegar os primeiros destinos da lista
            for voo in voos_brutos[:5]:
                dados_formatados.append({
                    "companhia": voo['airline']['name'],
                    "voo": voo['flight']['number'],
                    "status": voo['flight_status'],
                    "horario_partida": voo['departure']['scheduled'],
                    "aeroporto_chegada": voo['arrival']['airport']
                })

        return dados_formatados

    except requests.exceptions.RequestException as e:
        print(f"Erro ao conectar na API: {e}")
        return []

    # Simulação de dados
 #   dados_api = [
 #       {"companhia": "Latam", "voo": "LA123",
  #          "preco": 4500, "escalas": 1, "horario": "08:00"},
   #     {"companhia": "Azul", "voo": "AD456", "preco": 5200,
  #          "escalas": 0, "horario": "10:30"},
  #      {"companhia": "Gol", "voo": "G3789", "preco": 4200,
  #          "escalas": 2, "horario": "23:15"},
  #      {"companhia": "American Airlines", "voo": "AA901",
 #           "preco": 3990, "escalas": 1, "horario": "21:00"},
 #       {"companhia": "United", "voo": "UA234",
 #           "preco": 6100, "escalas": 0, "horario": "14:00"},
 #       {"companhia": "Tap", "voo": "TP567", "preco": 4150,
 #           "escalas": 1, "horario": "16:45"},
 #   ]
 #   return dados_api

# Processo ETL


def tratar_e_filtrar_dados(dados_brutos):
    print("Tratando e filtrando os dados com Pandas...")

    if not dados_brutos:
        print("Sem dados para tratar.")
        return pd.DataFrame()

    print("Higienizando os dados reais com Pandas...")
    df = pd.DataFrame(dados_brutos)

    # Tratamento em tempo real
    df['horario_partida'] = pd.to_datetime(
        df['horario_partida']).dt.strftime('%d/%m/%Y %H:%M')

    # Extraindo os 3 primeiros voos
    df_top3 = df.head(3).copy()
    df_top3['data_consulta'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    return df_top3

# Registrar as informações em uma planilha


def exportar_para_excel(df_final, nome_arquivo="monitoramento_voos.xlsx"):
    if df_final.empty:
        print("DataFrame vazio. Exportação cancelada.")
        return

    print(f"Criando relatório executivo formatado em {nome_arquivo}")

    # 1- Iniciar o workbook do openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Status de Voos"

    # Garntir que as linhas de grade nativas do excel fiquem visiveis
    ws.views.sheetView[0].showGridLines = True

    # 2- Definir a paleta de cores e estilos
    header_fill = PatternFill(start_color='1F497D',
                              end_color='1F497D', fill_type='solid')
    header_font = Font(name='Arial', size=12, bold=True, color="FFFFFF")
    data_font = Font(name='Arial', size=11, bold=False, color='000000')
    zebra_fill = PatternFill(start_color="F2F5F8",
                             end_color='F2F5F8', fill_type='solid')

    # Configurar bordas
    border_side = Side(border_style='thin', color='D3D3D3')
    border_all = Border(left=border_side, right=border_side,
                        top=border_side, bottom=border_side)

    align_center = Alignment(horizontal='center', vertical='center')
    align_left = Alignment(horizontal='left', vertical='center')

    # 3- Escrever o cabeçalho traduzido e aplicar estilos
    colunas_formatadas = ['Companhia Aérea', 'Número de voo', 'Status',
                          'Horário de Partida', 'Aeroporto de Chegada', 'Data da Consulta']
    ws.append(colunas_formatadas)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = align_center
        cell.border = border_all
    ws.row_dimensions[1].height = 26  # Dá mais espaço vertical ao cabeçalho

    # 4- Inserir as linhas do pandas df e aplicar estilos dinamicamente
    # dataframe_to_row converte o df para uma estrutura que o openpyxl consegue ler linha a linha
    for r_idx, row in enumerate(dataframe_to_rows(df_final, index=False, header=False), start=2):
        ws.append(row)
        ws.row_dimensions[r_idx].height = 20  # Altura boa para leitura

        # Efeito zebra
        is_zebra = (r_idx % 2 == 1)

        for c_idx, cell in enumerate(ws[r_idx], start=1):
            cell.font = data_font
            cell.border = border_all
            if is_zebra:
                cell.fill = zebra_fill

            # Alinhamento cirúrgico por tipo de dado
            if c_idx in [2, 3, 4, 6]:  # Voo, Status, Horários e Datas
                cell.alignment = align_center
            else:                      # Nomes de Companhias e Aeroportos
                cell.alignment = align_left

    # 5. Algoritmo de Autoajuste de Colunas (Evita o texto cortado '###')
    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        # Define a largura com uma margem de segurança de 4 caracteres
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

    # 6. Gravar o ficheiro final
    wb.save(nome_arquivo)
    print("✨ Relatório gerado com sucesso com padrão visual de mercado!")


# Execução da pipeline
if __name__ == "__main__":
    # Exemplo: Buscando um voo que saí de Guarulhos e vai para Santiago
    # Inserir código IATA válidos de aeroportos
    dados = extrair_dados_voos(origem_icao="GRU", destino_icao="VCP")
    df_resultado = tratar_e_filtrar_dados(dados)

    print("\n--- DETECÇÃO DE VOOS EM TEMPO REAL ---")
    print(df_resultado)
    print("---------------------------------------\n")

# Exportando carga
exportar_para_excel(df_resultado)

# Enviar por e-mail/whatsapp um relatório/mensagem contendo a planilha ou o pdf da planilha
