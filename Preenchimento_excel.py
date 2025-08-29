import os
import pandas as pd
from openpyxl import load_workbook

# Caminho base onde estão as subpastas
base_path = r'C:\Users\matheus.augusto\OneDrive - Grupo Fleury\Documentos\Operação\Gestão de Ativos\Reunião\Arquivos'

# Caminho do arquivo de saída
output_path = r'C:\Users\matheus.augusto\OneDrive - Grupo Fleury\Documentos\Operação\Gestão de Ativos\Reunião\Arquivos.xlsx'

# Lista para coletar todos os dados
all_data = []

# Percorre todas as subpastas no diretório base
for subdir in os.listdir(base_path):
    full_subdir = os.path.join(base_path, subdir)
    if os.path.isdir(full_subdir):
        # Percorre os arquivos na subpasta
        for file in os.listdir(full_subdir):
            if file.lower().endswith('.xlsm'):  # Ignora maiúsculas/minúsculas
                full_file = os.path.join(full_subdir, file)
                print(f"Processando arquivo: {full_file}")
                
                try:
                    wb = load_workbook(full_file, data_only=True)
                    ws = wb['Declaração']
                    
                    unidade = ws.cell(row=31, column=3).value
                    
                    row = 37
                    while True:
                        # Verifica se "TOTAL VOLUMES" aparece em B, C ou D
                        cell_b = ws.cell(row, 2).value
                        cell_c = ws.cell(row, 3).value
                        cell_d = ws.cell(row, 4).value
                        if any(cell and "TOTAL VOLUMES" in str(cell).upper() for cell in [cell_b, cell_c, cell_d]):
                            break
                            
                        tag = ws.cell(row, 2).value
                        chamado = ws.cell(row, 3).value
                        marca = ws.cell(row, 4).value
                        equipamento = ws.cell(row, 5).value
                        qtd = ws.cell(row, 8).value
                        modelo = ws.cell(row, 9).value
                        
                        if all(v is None or str(v).strip() == "" for v in [tag, chamado, marca, equipamento, qtd, modelo]):
                            row += 1
                            continue

                        all_data.append({
                            'Unidade': unidade,
                            'TAG': tag,
                            'Chamado': chamado,
                            'Marca': marca,
                            'Equipamento': equipamento,
                            'QTD': qtd,
                            'Modelo': modelo,
                            'Pasta': subdir
                        })
                        
                        row += 1
                except Exception as e:
                    print(f"Erro ao processar {full_file}: {e}")

# Cria o DataFrame e salva
df = pd.DataFrame(all_data)
df.to_excel(output_path, index=False, engine='openpyxl')

print(f"Processo concluído! Arquivo salvo em: {output_path}")