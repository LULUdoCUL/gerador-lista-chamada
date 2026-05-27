import pandas as pd
import glob
import os
import re
import shutil
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from copy import copy
from datetime import datetime, timedelta

"""
PROJETO: Automação de Listas de Chamada
DESCRIÇÃO: Transforma exportações brutas de sistemas de gestão em listas de presença 
           formatadas em Excel, com lógica de datas dinâmica e estilo visual.
AUTOR: [Seu Nome/GitHub]
"""

# --- CONFIGURAÇÕES ---
ARQUIVO_MODELO = 'MODELO_CHAMADA.xlsx'
PADRAO_SISTEMA = "export_dados_*.xls" # Nome genérico para os arquivos de entrada
PASTA_HISTORICO = "Processados_Historico"
COR_ZEBRA = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

def get_dates(year, month, text):
    """Calcula as datas das aulas baseadas no dia da semana escrito no texto."""
    text = str(text).upper()
    days_map = {
        '2ª': 0, '3ª': 1, '4ª': 2, '5ª': 3, '6ª': 4, 'SÁBADO': 5, 'DOMINGO': 6,
        '2A': 0, '3A': 1, '4A': 2, '5A': 3, 'SEGUNDA': 0, 'TERÇA': 1, 'QUARTA': 2
    }
    target_day = next((v for k, v in days_map.items() if k in text), None)
    if target_day is None: return []
    
    dates = []
    d = datetime(year, month, 1)
    while d.month == month:
        if d.weekday() == target_day: 
            dates.append(d)
        d += timedelta(days=1)
    return dates

def aplicar_estilo(origem, destino):
    """Copia o estilo visual de uma célula para outra."""
    if origem.has_style:
        destino.font = copy(origem.font)
        destino.border = copy(origem.border)
        destino.fill = copy(origem.fill)
        destino.number_format = copy(origem.number_format)
        destino.alignment = copy(origem.alignment)

def processar_listas():
    hoje = datetime.now()
    print("--- INICIANDO PROCESSAMENTO DE CHAMADAS ---")
    mes_input = input(f"Digite o número do MÊS desejado (Enter para {hoje.month}): ")
    mes_ref = int(mes_input) if mes_input.strip() else hoje.month
    ano_ref = hoje.year
    
    meses_nome = ["", "JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", 
                  "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"]

    arquivos = glob.glob(PADRAO_SISTEMA)
    
    if not arquivos:
        print(f"⚠️ Nenhum arquivo seguindo o padrão '{PADRAO_SISTEMA}' foi encontrado.")
        return

    if not os.path.exists(PASTA_HISTORICO): 
        os.makedirs(PASTA_HISTORICO)

    for arquivo_xls in arquivos:
        try:
            print(f"Lendo: {arquivo_xls}...")
            # 1. LEITURA E LIMPEZA
            df_bruto = pd.read_excel(arquivo_xls)
            # Selecionando colunas por índice para garantir compatibilidade
            df = df_bruto.iloc[:, [2, 3, 13]].copy()
            df.columns = ['ID_Socio', 'Nome_Aluno', 'Descricao_Turma']
            
            # Limpeza de strings
            for col in df.columns:
                df[col] = df[col].astype(str).str.strip()

            # Filtra apenas linhas válidas (onde ID tem número e nome não é lixo)
            df = df[df['ID_Socio'].str.contains(r'\d', na=False)] 
            df = df[~df['Nome_Aluno'].isin(['nan', '', 'None', 'NOME'])]

            if df.empty:
                continue

            # Nome da Atividade (Ex: Natação, Futebol)
            exemplo_turma = df['Descricao_Turma'].iloc[0].split('-')[0].strip()
            atividade_nome = re.sub(r'[^a-zA-ZáàâãéèêíïóôõöúçÁÀÂÃÉÈÊÍÏÓÔÕÖÚÇ ]', '', exemplo_turma)

            # Carrega o Template Excel
            if not os.path.exists(ARQUIVO_MODELO):
                print(f"❌ Erro: Arquivo {ARQUIVO_MODELO} não encontrado.")
                continue
                
            wb = load_workbook(ARQUIVO_MODELO)
            ws_template = wb.active 
            merged_template = [str(m) for m in ws_template.merged_cells.ranges if m.min_row <= 4]

            # Define o dia da semana para agrupar as abas
            def extrair_dia(txt):
                match = re.search(r'(.*?\d.[\s]*FEIRA|.*?SÁBADO|.*?DOMINGO)', str(txt).upper())
                return match.group(1).strip() if match else "GERAL"

            df['Aba_Nome'] = df['Descricao_Turma'].apply(extrair_dia)

            # 2. PROCESSAMENTO DAS ABAS POR DIA
            for nome_aba, grupo in df.groupby('Aba_Nome'):
                ws = wb.copy_worksheet(ws_template)
                ws.title = re.sub(r'[\\/*?:$$$$]', '', nome_aba)[:30]
                
                # Limpa a aba para escrita
                for row in ws.iter_rows():
                    for cell in row: cell.value = None

                linha_atual = 1
                
                # Subagrupamento por Turma/Horário
                for horario, alunos in grupo.groupby('Descricao_Turma'):
                    alunos_ordenados = alunos.sort_values(by='Nome_Aluno')

                    # Escreve Cabeçalho da Turma
                    for r in range(1, 5):
                        ws.row_dimensions[linha_atual + r - 1].height = ws_template.row_dimensions[r].height
                        for c in range(1, 15):
                            origem = ws_template.cell(row=r, column=c)
                            destino = ws.cell(row=linha_atual + r - 1, column=c)
                            destino.value = origem.value
                            aplicar_estilo(origem, destino)
                    
                    # Ajusta células mescladas no novo local
                    for m_range in merged_template:
                        m = re.search(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', m_range)
                        if m:
                            col_ini, row_ini, col_fim, row_fim = m.groups()
                            nova_m = f"{col_ini}{int(row_ini) + linha_atual - 1}:{col_fim}{int(row_fim) + linha_atual - 1}"
                            ws.merge_cells(nova_m)

                    # Preenche informações dinâmicas
                    ws.cell(row=linha_atual, column=1).value = f"{meses_nome[mes_ref]} {ano_ref}"
                    ws.cell(row=linha_atual + 2, column=1).value = horario
                    
                    # Preenche as datas no topo das colunas
                    datas_aula = get_dates(ano_ref, mes_ref, horario)
                    for col_idx, dt in enumerate(datas_aula, start=4):
                        c = ws.cell(row=linha_atual + 3, column=col_idx)
                        c.value = dt
                        c.number_format = 'dd/mm'

                    # Insere os Alunos com efeito Zebra
                    inicio_alunos = linha_atual + 4
                    for idx, (_, row_data) in enumerate(alunos_ordenados.iterrows(), start=1):
                        r_idx = inicio_alunos + idx - 1
                        
                        ws.cell(row=r_idx, column=1).value = idx
                        ws.cell(row=r_idx, column=2).value = row_data['ID_Socio']
                        ws.cell(row=r_idx, column=3).value = row_data['Nome_Aluno']
                        
                        for c in range(1, 15):
                            destino_cel = ws.cell(row=r_idx, column=c)
                            aplicar_estilo(ws_template.cell(row=5, column=c), destino_cel)
                            if idx % 2 == 0:
                                destino_cel.fill = COR_ZEBRA
                            if c >= 4 + len(datas_aula): 
                                destino_cel.value = None
                    
                    linha_atual += len(alunos_ordenados) + 8

            if len(wb.sheetnames) > 1: 
                wb.remove(ws_template)
            
            # Salva o arquivo final
            nome_saida = f"CHAMADA_{atividade_nome}_{meses_nome[mes_ref]}.xlsx"
            wb.save(nome_saida)
            
            # Move o original para o histórico (limpeza de pasta)
            shutil.move(arquivo_xls, os.path.join(PASTA_HISTORICO, os.path.basename(arquivo_xls)))
            print(f"✅ Arquivo gerado com sucesso: {nome_saida}")

        except Exception as e:
            print(f"❌ Erro ao processar o arquivo {arquivo_xls}: {e}")

if __name__ == "__main__":
    processar_listas()