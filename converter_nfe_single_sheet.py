import xml.etree.ElementTree as ET
from pathlib import Path
import glob
import os
import sys
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles.numbers import FORMAT_CURRENCY_USD_SIMPLE
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter

# Namespace padrão da NFe
ns = {'nfe': 'http://www.portalfiscal.inf.br/nfe'}

# --- CONFIGURE AQUI as tags que você quer como colunas ---
# Exemplo: misturar campos do documento e campos por item (prod/..., imposto/...)
TAGS_SELECIONADAS = [
    'ide/nNF',  # Coluna A - será renomeada para 'NF'
    '_OS_from_infCpl',  # Coluna B - extrai número após "PI" de infCpl
    'total/ICMSTot/vNF',  # Coluna C - TOTAL DA NF-E
    'total/ICMSTot/vProd',  # Coluna D - VALOR TOTAL DOS PRODUTOS
    'transp/vol/pesoL',  # Coluna E - PESO LÍQUIDO
    'transp/vol/pesoB',  # Coluna F - PESO BRUTO
    '_nItem',  # Coluna G - ITEM (número do item da nota)
    'prod/uTrib',  # Coluna H - UN (Unidade Tributável) - REPOSICIONADA
    'prod/qCom',  # Coluna I - QUANTIDADE (Quantidade Comercial) - REPOSICIONADA
    '_vProd_com_IPI',  # Coluna J - VALOR DO ITEM (prod/vProd + IPI se existir) - MOVIDA DE H PARA J
    'prod/vProd',  # Coluna K - VALOR DO ITEM SEM IPI (vProd por item) - MOVIDA DE I PARA K
    '_vBC_menos_PIS_COFINS',  # Coluna L - vBC - vPIS - vCOFINS (por item) - MOVIDA DE J PARA L
    'imposto/ICMS/ICMS00/vICMS',  # Coluna M - ICMS / ISS (por item) - MOVIDA DE K PARA M
    'imposto/ICMS/ICMS00/pICMS',  # Coluna N - ICMS ALÍQUOTA - MOVIDA DE L PARA N
    'prod/CFOP',  # Coluna O - OPERAÇÃO - MOVIDA DE M PARA O
    'dest/xNome',  # Coluna P - EMPRESA (nível documento) - MOVIDA DE N PARA P
    'imposto/IPI/IPITrib/vIPI',  # Coluna Q - IPI (por item) - MOVIDA DE O PARA Q
    'imposto/IPI/IPITrib/pIPI',  # Coluna R - IPI ALÍQUOTA (por item) - MOVIDA DE P PARA R
    'imposto/PIS/PISAliq/vPIS',  # Coluna S - PIS (por item) - MOVIDA DE Q PARA S
    'imposto/PIS/PISAliq/pPIS',  # Coluna T - ALÍQUOTA PIS (por item) - MOVIDA DE R PARA T
    'imposto/COFINS/COFINSAliq/vCOFINS',  # Coluna U - COFINS (por item) - MOVIDA DE S PARA U
    'imposto/COFINS/COFINSAliq/pCOFINS',  # Coluna V - Alíquota COFINS (por item) - MOVIDA DE T PARA V
    '_dhEmi_data',  # Coluna W - DATA DE EMISSÃO (somente data de ide/dhEmi) - MOVIDA DE U PARA W
]

# Mapa de renomeação de colunas (tag -> nome exibido)
RENOMEACAO_COLUNAS = {
    'ide/nNF': 'NF',
    '_OS_from_infCpl': 'OS',
    'total/ICMSTot/vProd': 'VALOR TOTAL DOS PRODUTOS',
    'transp/vol/pesoL': 'PESO LÍQUIDO',
    'transp/vol/pesoB': 'PESO BRUTO',
    '_nItem': 'ITEM',
    '_vProd_com_IPI': 'VALOR DO ITEM',
    'prod/vProd': 'VALOR DO ITEM SEM IPI',
    '_vBC_menos_PIS_COFINS': 'VALOR DO ITEM LÍQUIDO',  # NOVA COLUNA J
    'total/ICMSTot/vNF': 'TOTAL DA NF-E',
    'imposto/ICMS/ICMS00/vICMS': 'ICMS / ISS',
    'imposto/ICMS/ICMS00/pICMS': 'ICMS ALÍQUOTA',
    'prod/CFOP': 'OPERAÇÃO',
    'dest/xNome': 'EMPRESA',
    'imposto/IPI/IPITrib/vIPI': 'IPI',
    'imposto/IPI/IPITrib/pIPI': 'IPI ALÍQUOTA',
    'imposto/PIS/PISAliq/vPIS': 'PIS',
    'imposto/PIS/PISAliq/pPIS': 'ALÍQUOTA PIS',
    'imposto/COFINS/COFINSAliq/vCOFINS': 'COFINS',
    'imposto/COFINS/COFINSAliq/pCOFINS': 'ALÍQUOTA COFINS',
    '_dhEmi_data': 'DATA DE EMISSÃO',
    'prod/uTrib': 'UN',  # NOVA COLUNA W
    'prod/qCom': 'QUANTIDADE',  # NOVA COLUNA X
    '_arquivo': 'ARQUIVO'
}

# --------------------------------------------------------

def extrair_valor_por_caminho(base_elem, caminho):
    """Extrai valor a partir de um elemento base, seguindo um caminho sem namespace (ex: 'ide/nNF')."""
    partes = caminho.strip('/').split('/')
    elem = base_elem
    for parte in partes:
        if elem is None:
            return ''
        # tenta com namespace
        encontrado = elem.find(f'nfe:{parte}', ns)
        if encontrado is None:
            encontrado = elem.find(parte)
        elem = encontrado
    return elem.text.strip() if (elem is not None and elem.text is not None) else ''


def obter_valor_tag_para_item(infNFe, det, tag):
    """Retorna o valor da tag considerando se é tag por item (prod/ ou imposto/) ou doc-level."""
    # tag especial: extrair nItem (número do item) do atributo do elemento det
    if tag == '_nItem':
        return det.get('nItem', '') if det is not None else ''
    
    # tag especial: calcular vProd + vIPI (se existir)
    if tag == '_vProd_com_IPI':
        if det is None:
            return ''
        # Obter vProd
        prod = det.find('nfe:prod', ns)
        vProd_str = ''
        if prod is not None:
            vProd_elem = prod.find('nfe:vProd', ns)
            if vProd_elem is not None and vProd_elem.text:
                vProd_str = vProd_elem.text.strip()
        
        # Obter vIPI
        imposto = det.find('nfe:imposto', ns)
        vIPI_str = ''
        if imposto is not None:
            ipi = imposto.find('nfe:IPI', ns)
            if ipi is not None:
                ipiTrib = ipi.find('nfe:IPITrib', ns)
                if ipiTrib is not None:
                    vIPI_elem = ipiTrib.find('nfe:vIPI', ns)
                    if vIPI_elem is not None and vIPI_elem.text:
                        vIPI_str = vIPI_elem.text.strip()
        
        # Calcular soma
        try:
            vProd = float(vProd_str) if vProd_str else 0.0
            vIPI = float(vIPI_str) if vIPI_str else 0.0
            total = vProd + vIPI
            return f"{total:.2f}"
        except ValueError:
            return vProd_str  # Retorna vProd original se não conseguir converter
    
    # tag especial: calcular vBC - vPIS - vCOFINS (base de cálculo líquida)
    if tag == '_vBC_menos_PIS_COFINS':
        if det is None:
            return ''
        
        imposto = det.find('nfe:imposto', ns)
        if imposto is None:
            return ''
        
        # Obter vBC do PIS
        vBC_str = ''
        pis = imposto.find('nfe:PIS', ns)
        if pis is not None:
            pisAliq = pis.find('nfe:PISAliq', ns)
            if pisAliq is not None:
                vBC_elem = pisAliq.find('nfe:vBC', ns)
                if vBC_elem is not None and vBC_elem.text:
                    vBC_str = vBC_elem.text.strip()
        
        # Obter vPIS
        vPIS_str = ''
        if pis is not None:
            pisAliq = pis.find('nfe:PISAliq', ns)
            if pisAliq is not None:
                vPIS_elem = pisAliq.find('nfe:vPIS', ns)
                if vPIS_elem is not None and vPIS_elem.text:
                    vPIS_str = vPIS_elem.text.strip()
        
        # Obter vCOFINS
        vCOFINS_str = ''
        cofins = imposto.find('nfe:COFINS', ns)
        if cofins is not None:
            cofinsAliq = cofins.find('nfe:COFINSAliq', ns)
            if cofinsAliq is not None:
                vCOFINS_elem = cofinsAliq.find('nfe:vCOFINS', ns)
                if vCOFINS_elem is not None and vCOFINS_elem.text:
                    vCOFINS_str = vCOFINS_elem.text.strip()
        
        # Calcular vBC - vPIS - vCOFINS
        try:
            vBC = float(vBC_str) if vBC_str else 0.0
            vPIS = float(vPIS_str) if vPIS_str else 0.0
            vCOFINS = float(vCOFINS_str) if vCOFINS_str else 0.0
            resultado = vBC - vPIS - vCOFINS
            return f"{resultado:.2f}"
        except ValueError:
            return ''
    
    # tag especial: extrair data de emissão (somente data, sem hora)
    if tag == '_dhEmi_data':
        dhEmi = extrair_valor_por_caminho(infNFe, 'ide/dhEmi')
        if dhEmi:
            # Formato: 2025-11-25T10:30:00-03:00 -> extrair somente a data
            data_parte = dhEmi.split('T')[0] if 'T' in dhEmi else dhEmi[:10]
            # Converter de YYYY-MM-DD para DD/MM/YYYY
            try:
                partes = data_parte.split('-')
                if len(partes) == 3:
                    return f"{partes[2]}/{partes[1]}/{partes[0]}"
            except:
                pass
            return data_parte
        return ''
    
    # tag especial: extrair OS (número após "PI") de infCpl
    if tag == '_OS_from_infCpl':
        infAdic = infNFe.find('nfe:infAdic', ns)
        if infAdic is None:
            return ''
        infCpl = infAdic.find('nfe:infCpl', ns)
        if infCpl is None or infCpl.text is None:
            return ''
        # procurar "PI " (com espaço) e extrair número após
        text = infCpl.text
        idx = text.find('PI ')
        if idx == -1:
            return ''
        # buscar o número após "PI " (incluindo ponto decimal)
        inicio = idx + 3  # tamanho de "PI "
        fim = inicio
        while fim < len(text) and (text[fim].isdigit() or text[fim] == '.'):
            fim += 1
        return text[inicio:fim] if fim > inicio else ''
    
    # se for tag de produto
    if tag.startswith('prod/'):
        prod = det.find('nfe:prod', ns)
        if prod is None:
            return ''
        return extrair_valor_por_caminho(prod, tag[len('prod/'):])

    # se for tag de imposto
    if tag.startswith('imposto/'):
        imposto = det.find('nfe:imposto', ns)
        if imposto is None:
            return ''
        # caminho dentro de <imposto> sem o prefixo 'imposto/'
        return extrair_valor_por_caminho(imposto, tag[len('imposto/'):])

    # tags de nível do documento: buscar em infNFe
    return extrair_valor_por_caminho(infNFe, tag)


def gerar_linhas(arquivos_xml, tags):
    """Gera linhas (lista de dicts) onde cada linha corresponde a um item (det) ou uma nota sem itens."""
    linhas = []

    for arquivo in arquivos_xml:
        try:
            tree = ET.parse(arquivo)
            root = tree.getroot()
            infNFe = root.find('.//nfe:infNFe', ns)
            if infNFe is None:
                continue

            dets = infNFe.findall('nfe:det', ns)
            if dets:
                for det in dets:
                    linha = {}
                    for tag in tags:
                        linha[tag] = obter_valor_tag_para_item(infNFe, det, tag)
                    # incluir caminho/arquivo se quiser rastrear origem
                    linha['_arquivo'] = Path(arquivo).name
                    linhas.append(linha)
            else:
                # nota sem itens: criar uma linha com valores de documento
                linha = {}
                for tag in tags:
                    linha[tag] = extrair_valor_por_caminho(infNFe, tag)
                linha['_arquivo'] = Path(arquivo).name
                linhas.append(linha)
        except Exception as e:
            print(f"Erro ao processar {arquivo}: {e}")
    return linhas


def criar_excel_una_sheets(arquivos_xml, tags, arquivo_saida):
    """Cria um arquivo Excel com uma aba 'DADOS' usando tags como colunas, ou adiciona linhas se já existe."""
    linhas = gerar_linhas(arquivos_xml, tags)
    if not linhas:
        print('Nenhum dado encontrado para gerar a planilha.')
        return

    arquivo_path = Path(arquivo_saida)
    headers = list(tags) + ['_arquivo']
    
    # Verificar se o arquivo já existe
    if arquivo_path.exists():
        # Abrir arquivo existente
        wb = load_workbook(arquivo_path)
        ws = wb.active
        
        # Coletar arquivos XML já importados (coluna _arquivo)
        arquivos_importados = set()
        col_arquivo_idx = None
        
        # Encontrar índice da coluna ARQUIVO no cabeçalho
        for col_idx in range(1, ws.max_column + 1):
            header_val = ws.cell(row=1, column=col_idx).value
            if header_val == 'ARQUIVO' or header_val == '_arquivo':
                col_arquivo_idx = col_idx
                break
        
        # Se encontrou a coluna, coletar arquivos já importados
        if col_arquivo_idx:
            for row_idx in range(2, ws.max_row + 1):
                arquivo_nome = ws.cell(row=row_idx, column=col_arquivo_idx).value
                if arquivo_nome:
                    arquivos_importados.add(arquivo_nome)
        
        # Filtrar linhas que já foram importadas
        linhas_novas = [linha for linha in linhas if linha.get('_arquivo') not in arquivos_importados]
        
        if not linhas_novas:
            print('Todos os XMLs já foram importados anteriormente. Nenhuma linha nova adicionada.')
            return
        
        print(f"Arquivo existente encontrado. {len(arquivos_importados)} XML(s) já importados.")
        print(f"Adicionando {len(linhas_novas)} linha(s) nova(s)...")
        
        # Encontrar a próxima linha vazia
        proxima_linha = ws.max_row + 1
        linhas = linhas_novas
    else:
        # Criar novo arquivo
        wb = Workbook()
        ws = wb.active
        ws.title = 'DADOS'
        proxima_linha = 1
        
        # Criar lista de nomes de colunas exibidos (aplicar renomeação)
        header_display = [RENOMEACAO_COLUNAS.get(h, h) for h in headers]

        # escrever cabeçalho
        fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
        for col_idx, header_display_name in enumerate(header_display, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header_display_name)
            cell.font = Font(bold=True, color='FFFFFF')
            cell.fill = fill
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        proxima_linha = 2

    # Estilo de alinhamento centralizado para todas as células de dados
    alinhamento_centro = Alignment(horizontal='center', vertical='center')
    
    # Escrever linhas de dados
    for linha in linhas:
        for col_idx, header in enumerate(headers, start=1):
            valor = linha.get(header, '')
            cell = ws.cell(row=proxima_linha, column=col_idx)
            cell.alignment = alinhamento_centro
            
            # Colunas A (NF), G (ITEM), O (OPERAÇÃO) - formato número inteiro (índices 1, 7, 15)
            colunas_numero = [1, 7, 15]
            # Coluna B (OS) - formato numérico com separador de milhar (ex: 24.712)
            colunas_numero_decimal = [2]
            # Colunas E (PESO LÍQUIDO), F (PESO BRUTO) - formato numérico com 3 casas decimais
            colunas_peso = [5, 6]
            # Coluna I (QUANTIDADE) - formato numérico com 4 casas decimais
            colunas_quantidade = [9]
            # Colunas com formato contábil brasileiro: C (TOTAL), D (VALOR TOTAL PROD), J (VALOR ITEM), K (VALOR ITEM SEM IPI), L (BASE CALC LÍQUIDA), M (ICMS), Q (IPI), S (PIS), U (COFINS)
            colunas_contabeis = [3, 4, 10, 11, 12, 13, 17, 19, 21]
            # Colunas com formato porcentagem: N (ICMS ALIQ), R (IPI ALIQ), T (PIS ALIQ), V (COFINS ALIQ)
            colunas_porcentagem = [14, 18, 20, 22]
            # Coluna W (DATA DE EMISSÃO) - formato data
            colunas_data = [23]
            # Coluna H (UN) - formato texto (sem formatação especial)
            
            if col_idx in colunas_data and valor:
                # Converter string DD/MM/YYYY para data do Excel
                try:
                    from datetime import datetime
                    data_obj = datetime.strptime(valor, '%d/%m/%Y')
                    cell.value = data_obj
                    cell.number_format = 'DD/MM/YYYY'
                except ValueError:
                    cell.value = valor
            elif col_idx in colunas_numero_decimal and valor:
                # Converter para número inteiro (ponto é separador de milhar, não decimal)
                # Ex: "24.712" -> 24712
                try:
                    valor_sem_ponto = valor.replace('.', '')
                    valor_num = int(valor_sem_ponto)
                    cell.value = valor_num
                    # Formato com ponto como separador de milhar (padrão americano)
                    cell.number_format = '#,##0'
                except ValueError:
                    cell.value = valor
            elif col_idx in colunas_peso and valor:
                # Colunas de peso - formato numérico com 3 casas decimais
                try:
                    valor_num = float(valor)
                    cell.value = valor_num
                    cell.number_format = '#,##0.000'
                except ValueError:
                    cell.value = valor
            elif col_idx in colunas_numero and valor:
                try:
                    valor_num = int(float(valor))
                    cell.value = valor_num
                    cell.number_format = '0'
                except ValueError:
                    cell.value = valor
            elif col_idx in colunas_contabeis and valor:
                try:
                    valor_num = round(float(valor), 2)
                    cell.value = valor_num
                    # Formato contábil nativo do Excel para Real brasileiro
                    cell.number_format = '_("R$"* #,##0.00_);_("R$"* (#,##0.00);_("R$"* "-"??_);_(@_)'
                except ValueError:
                    cell.value = valor
            elif col_idx in colunas_porcentagem and valor:
                try:
                    valor_num = float(valor)
                    # Se for inteiro, mostrar sem casas decimais, senão com 2 casas
                    if valor_num == int(valor_num):
                        cell.value = int(valor_num)
                        cell.number_format = '0"%"'
                    else:
                        cell.value = round(valor_num, 2)
                        cell.number_format = '0.00"%"'
                except ValueError:
                    cell.value = valor
            elif col_idx in colunas_quantidade and valor:
                # Coluna QUANTIDADE - formato numérico com 4 casas decimais
                try:
                    valor_num = float(valor)
                    cell.value = valor_num
                    cell.number_format = '#,##0.0000'
                except ValueError:
                    cell.value = valor
            else:
                cell.value = valor
        proxima_linha += 1

    # Ajustar largura das colunas (apenas uma vez no final)
    header_display = [RENOMEACAO_COLUNAS.get(h, h) for h in headers]
    for col_idx, header_display_name in enumerate(header_display, start=1):
        col_letter = ws.cell(row=1, column=col_idx).column_letter
        max_len = len(str(header_display_name))
        for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
            val = row[0].value
            if val is None:
                continue
            l = len(str(val))
            if l > max_len:
                max_len = l
        ws.column_dimensions[col_letter].width = max(min(max_len + 2, 70), 11)

    # Criar tabela formatada do Excel
    # Remover tabela existente se houver
    if ws.tables:
        for table_name in list(ws.tables.keys()):
            del ws.tables[table_name]
    
    # Definir intervalo da tabela
    ultima_coluna = get_column_letter(len(headers))
    ultima_linha = ws.max_row
    ref_tabela = f"A1:{ultima_coluna}{ultima_linha}"
    
    # Criar tabela com estilo
    tabela = Table(displayName="TabelaNFe", ref=ref_tabela)
    estilo_tabela = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    tabela.tableStyleInfo = estilo_tabela
    ws.add_table(tabela)

    wb.save(arquivo_saida)
    print(f'Arquivo salvo: {arquivo_saida} (linhas: {len(linhas)})')


def selecionar_diretorio():
    """Permite ao usuário selecionar o diretório onde estão os arquivos XML."""
    print("============================================================")
    print("    CONVERSOR DE NF-e XML PARA EXCEL")
    print("============================================================")
    print()
    
    while True:
        print("Escolha uma opção:")
        print("1. Usar diretório atual")
        print("2. Digitar caminho personalizado")
        print("3. Sair")
        print()
        
        opcao = input("Digite sua opção (1, 2 ou 3): ").strip()
        
        if opcao == "1":
            diretorio = Path.cwd()
            print(f"Usando diretório atual: {diretorio}")
            return diretorio
            
        elif opcao == "2":
            while True:
                caminho = input("\nDigite o caminho completo do diretório: ").strip()
                
                # Remover aspas se o usuário colocou
                caminho = caminho.strip('"').strip("'")
                
                try:
                    diretorio = Path(caminho)
                    if diretorio.exists() and diretorio.is_dir():
                        print(f"Diretório selecionado: {diretorio}")
                        return diretorio
                    else:
                        print("❌ Erro: Diretório não existe ou não é válido.")
                        print("Tente novamente ou digite 'voltar' para voltar ao menu.")
                        if input().lower() == 'voltar':
                            break
                except Exception as e:
                    print(f"❌ Erro: Caminho inválido - {e}")
                    print("Tente novamente ou digite 'voltar' para voltar ao menu.")
                    if input().lower() == 'voltar':
                        break
                        
        elif opcao == "3":
            print("Saindo...")
            sys.exit(0)
            
        else:
            print("❌ Opção inválida. Digite 1, 2 ou 3.")
            print()


if __name__ == '__main__':
    try:
        # Selecionar diretório
        diretorio = selecionar_diretorio()
        
        print()
        print("============================================================")
        print("    PROCESSANDO ARQUIVOS XML")
        print("============================================================")
        
        # Buscar arquivos XML no diretório selecionado
        arquivos_xml = sorted(glob.glob(str(diretorio / "*-nfe.xml")))
        
        if not arquivos_xml:
            print(f'❌ Nenhum arquivo NF-e (*-nfe.xml) encontrado no diretório:')
            print(f'   {diretorio}')
            print()
            print('Certifique-se de que os arquivos XML terminam com "-nfe.xml"')
            try:
                input('\nPressione Enter para sair...')
            except EOFError:
                pass
        else:
            print(f'✅ Encontrados {len(arquivos_xml)} arquivo(s) XML:')
            for i, arquivo in enumerate(arquivos_xml, 1):
                nome_arquivo = Path(arquivo).name
                print(f'   {i}. {nome_arquivo}')
            
            print()
            print('Gerando planilha Excel...')
            
            # Definir arquivo de saída no mesmo diretório dos XMLs
            arquivo_saida = diretorio / 'NFe_Import.xlsx'
            
            # Processar arquivos
            criar_excel_una_sheets(arquivos_xml, TAGS_SELECIONADAS, str(arquivo_saida))
            
            print()
            print("============================================================")
            print("    PROCESSAMENTO CONCLUÍDO!")
            print("============================================================")
            print(f'✅ Arquivo salvo em: {arquivo_saida}')
            print()
            print('Abra o arquivo "NFe_Import.xlsx" no Excel para visualizar os dados.')
            try:
                input('\nPressione Enter para sair...')
            except EOFError:
                pass
            
    except KeyboardInterrupt:
        print("\n\nProcesso interrompido pelo usuário.")
        sys.exit(0)
    except Exception as e:
        print(f"\n❌ Erro inesperado: {e}")
        try:
            input('\nPressione Enter para sair...')
        except EOFError:
            pass
        sys.exit(1)
