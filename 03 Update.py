import os
import json
from datetime import datetime
import pandas as pd
from openpyxl import load_workbook

# Colunas para verificar alterações
CHANGE_COLUMNS = ["OS", "Nome", "User", "Monitor", "outlook"]

def load_existing_data(output_file):
    """Carrega dados existentes do arquivo XLSX se ele existir"""
    if os.path.exists(output_file):
        try:
            existing_data = pd.read_excel(output_file, sheet_name='Dados')
            try:
                existing_changes = pd.read_excel(output_file, sheet_name='Mudanças')
                return existing_data.to_dict('records'), existing_data.columns.tolist(), existing_changes.to_dict('records')
            except:
                return existing_data.to_dict('records'), existing_data.columns.tolist(), []
        except Exception as e:
            print(f"Erro ao carregar arquivo existente: {str(e)}")
    return [], [], []

def build_mac_index(data):
    """Cria um índice de MAC para localização rápida"""
    return {str(row['MAC']): idx for idx, row in enumerate(data) if 'MAC' in row}

def process_json_file(filepath, all_data, columns_order, mac_index):
    """Processa um único arquivo JSON e atualiza as estruturas de dados"""
    try:
        with open(filepath, 'r', encoding='utf-8-sig') as f:  # Alterado para utf-8-sig
            data = json.load(f)
            data = normalize_data(data)
            
            mac = data.get('MAC', '')
            changes = []
            
            if mac in mac_index:
                changes = check_for_changes(all_data[mac_index[mac]], data)
                all_data[mac_index[mac]].update(data)
            else:
                all_data.append(data)
                if mac:
                    mac_index[mac] = len(all_data) - 1
            
            update_columns_order(columns_order, data.keys())
            return changes
            
    except Exception as e:
        print(f"Erro ao processar {os.path.basename(filepath)}: {str(e)}")
        return []

def normalize_data(data):
    """Normaliza os dados convertendo listas para strings e garantindo consistência"""
    normalized = {}
    for key, value in data.items():
        if isinstance(value, list):
            normalized[key] = ', '.join(map(str, value))
        else:
            normalized[key] = value
    return normalized

def check_for_changes(old_row, new_row):
    """Verifica mudanças nas colunas monitoradas"""
    changes = []
    for col in CHANGE_COLUMNS:
        if col in old_row and col in new_row and old_row[col] != new_row[col]:
            changes.append({
                'Data Mudança': datetime.now().strftime('%Y/%m/%d %H:%M'),
                'MAC': old_row.get('MAC', ''),
                'Campo': col,
                'Valor Antigo': old_row.get(col, ''),
                'Valor Novo': new_row.get(col, ''),
            })
    return changes

def update_columns_order(columns_order, new_keys):
    """Atualiza a ordem das colunas com novas chaves se necessário"""
    for key in new_keys:
        if key not in columns_order:
            columns_order.append(key)

def save_to_excel(output_file, data, changes, columns_order):
    """Salva os dados e mudanças em um arquivo XLSX"""
    df_data = pd.DataFrame(data)
    
    # Reordenar colunas conforme a ordem estabelecida
    if columns_order:
        existing_columns = [col for col in columns_order if col in df_data.columns]
        df_data = df_data[existing_columns + [col for col in df_data.columns if col not in existing_columns]]
    
    df_changes = pd.DataFrame(changes)
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        df_data.to_excel(writer, sheet_name='Dados', index=False)
        df_changes.to_excel(writer, sheet_name='Mudanças', index=False)
        adjust_column_widths(writer)

def adjust_column_widths(excel_writer):
    """Ajusta automaticamente a largura das colunas"""
    workbook = excel_writer.book
    for sheetname in excel_writer.sheets:
        worksheet = workbook[sheetname]
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = (max_length + 2)
            worksheet.column_dimensions[column_letter].width = adjusted_width

def main():

    # Lembre de trocar as barras \ por /
    input_folder = "C:/Users/User/Desktop/00 Testing"
    output_file = "C:/Users/User/Desktop/00 Testing/RELATORIO.xlsx"
    
    # Inicializar estruturas de dados
    all_data, columns_order, all_changes = load_existing_data(output_file)
    mac_index = build_mac_index(all_data)
    
    # Processar cada arquivo JSON no input folder
    for filename in os.listdir(input_folder):
        if filename.endswith('.json'):
            print(filename)
            filepath = os.path.join(input_folder, filename)
            changes = process_json_file(filepath, all_data, columns_order, mac_index)
            all_changes.extend(changes)
    
    # Salvar resultados
    save_to_excel(output_file, all_data, all_changes, columns_order)
    print(f"Processamento concluído. Arquivo salvo em {output_file}")

if __name__ == "__main__":
    main()