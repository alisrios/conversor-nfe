#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import sys
import json
import glob
import threading
import webbrowser
from pathlib import Path
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs
import urllib.parse

# Importar o módulo do conversor
from converter_nfe_single_sheet import criar_excel_una_sheets, TAGS_SELECIONADAS

class ConversorHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        """Manipula requisições GET"""
        parsed_path = urlparse(self.path)
        
        if parsed_path.path == '/' or parsed_path.path == '/index.html':
            self.servir_arquivo_html()
        elif parsed_path.path == '/teste' or parsed_path.path == '/testar_selecao_pasta.html':
            self.servir_arquivo_teste()
        elif parsed_path.path == '/correcoes' or parsed_path.path == '/testar_correcoes.html':
            self.servir_arquivo_correcoes()
        elif parsed_path.path == '/fluxo' or parsed_path.path == '/testar_fluxo_completo.html':
            self.servir_arquivo_fluxo()
        elif parsed_path.path == '/api/listar_xmls':
            self.listar_xmls()
        elif parsed_path.path == '/api/diretorio_atual':
            self.obter_diretorio_atual()
        elif parsed_path.path == '/api/abrir_pasta':
            self.abrir_pasta_explorer()
        elif (parsed_path.path.startswith('/logo/') or 
              parsed_path.path.endswith('.png') or 
              parsed_path.path.endswith('.jpg') or 
              parsed_path.path.endswith('.jpeg') or 
              parsed_path.path.endswith('.gif') or 
              parsed_path.path.endswith('.svg')):
            self.servir_logo()
        else:
            self.send_error(404)
    
    def do_POST(self):
        """Manipula requisições POST"""
        parsed_path = urlparse(self.path)
        
        if parsed_path.path == '/api/processar':
            self.processar_xmls()
        elif parsed_path.path == '/api/processar_conteudo':
            self.processar_conteudo_xmls()
        elif parsed_path.path == '/api/ler_xmls_diretorio':
            self.ler_xmls_diretorio()
        else:
            self.send_error(404)
    
    def servir_arquivo_html(self):
        """Serve o arquivo HTML principal"""
        try:
            with open('conversor_nfe_web.html', 'r', encoding='utf-8') as f:
                content = f.read()
            
            self.send_response(200)
            self.send_header('Content-type', 'text/html; charset=utf-8')
            self.end_headers()
            self.wfile.write(content.encode('utf-8'))
        except FileNotFoundError:
            self.send_error(404, "Arquivo HTML não encontrado")
    
    def servir_arquivo_teste(self):
        """Serve o arquivo HTML de teste"""
        try:
            with open('testar_selecao_pasta.html', 'r', encoding='utf-8') as f:
                content = f.read()
            
            self.send_response(200)
            self.send_header('Content-type', 'text/html; charset=utf-8')
            self.end_headers()
            self.wfile.write(content.encode('utf-8'))
        except FileNotFoundError:
            self.send_error(404, "Arquivo de teste não encontrado")
    
    def servir_arquivo_correcoes(self):
        """Serve o arquivo HTML de teste das correções"""
        try:
            with open('testar_correcoes.html', 'r', encoding='utf-8') as f:
                content = f.read()
            
            self.send_response(200)
            self.send_header('Content-type', 'text/html; charset=utf-8')
            self.end_headers()
            self.wfile.write(content.encode('utf-8'))
        except FileNotFoundError:
            self.send_error(404, "Arquivo de teste das correções não encontrado")
    
    def servir_arquivo_fluxo(self):
        """Serve o arquivo HTML de teste do fluxo completo"""
        try:
            with open('testar_fluxo_completo.html', 'r', encoding='utf-8') as f:
                content = f.read()
            
            self.send_response(200)
            self.send_header('Content-type', 'text/html; charset=utf-8')
            self.end_headers()
            self.wfile.write(content.encode('utf-8'))
        except FileNotFoundError:
            self.send_error(404, "Arquivo de teste do fluxo não encontrado")
    
    def servir_logo(self):
        """Serve arquivos de logo e outros arquivos estáticos"""
        try:
            # Remover a barra inicial e decodificar URL
            arquivo_path = urllib.parse.unquote(self.path[1:])
            
            print(f"Tentando servir arquivo: {arquivo_path}")
            
            if os.path.exists(arquivo_path):
                # Determinar tipo de conteúdo baseado na extensão
                if arquivo_path.lower().endswith('.png'):
                    content_type = 'image/png'
                elif arquivo_path.lower().endswith('.jpg') or arquivo_path.lower().endswith('.jpeg'):
                    content_type = 'image/jpeg'
                elif arquivo_path.lower().endswith('.gif'):
                    content_type = 'image/gif'
                elif arquivo_path.lower().endswith('.svg'):
                    content_type = 'image/svg+xml'
                else:
                    content_type = 'application/octet-stream'
                
                with open(arquivo_path, 'rb') as f:
                    content = f.read()
                
                self.send_response(200)
                self.send_header('Content-type', content_type)
                self.send_header('Content-Length', str(len(content)))
                self.end_headers()
                self.wfile.write(content)
                
                print(f"Arquivo servido com sucesso: {arquivo_path}")
            else:
                print(f"Arquivo não encontrado: {arquivo_path}")
                # Listar arquivos no diretório para debug
                diretorio = os.path.dirname(arquivo_path) or '.'
                if os.path.exists(diretorio):
                    arquivos = os.listdir(diretorio)
                    print(f"Arquivos no diretório '{diretorio}': {arquivos}")
                
                self.send_error(404, f"Arquivo não encontrado: {arquivo_path}")
        except Exception as e:
            print(f"Erro ao servir arquivo: {e}")
            self.send_error(500, f"Erro ao servir arquivo: {str(e)}")
    
    def obter_diretorio_atual(self):
        """Retorna o diretório atual do servidor"""
        try:
            diretorio_atual = os.getcwd()
            
            # Converter caminho WSL para Windows se necessário
            diretorio_windows = diretorio_atual
            if diretorio_atual.startswith('/mnt/'):
                # Converter /mnt/c/... para C:\...
                partes = diretorio_atual.split('/')
                if len(partes) >= 3:
                    letra_drive = partes[2].upper()
                    resto_caminho = '/'.join(partes[3:])
                    diretorio_windows = f"{letra_drive}:\\{resto_caminho.replace('/', '\\')}"
            elif '/' in diretorio_atual:
                # Apenas converter barras
                diretorio_windows = diretorio_atual.replace('/', '\\')
            
            response = {
                'sucesso': True,
                'diretorio': diretorio_atual,
                'diretorio_windows': diretorio_windows
            }
            
            self.enviar_json_response(response)
            
        except Exception as e:
            self.enviar_json_response({'erro': f'Erro ao obter diretório: {str(e)}'}, 500)
    
    def abrir_pasta_explorer(self):
        """Abre o Windows Explorer na pasta C:\\XML"""
        try:
            import subprocess
            import platform
            
            pasta = 'C:\\XML'
            
            # Verificar se a pasta existe
            if not os.path.exists(pasta):
                self.enviar_json_response({
                    'sucesso': False,
                    'erro': f'Pasta {pasta} não existe'
                }, 404)
                return
            
            # Abrir Explorer no Windows
            sistema = platform.system()
            if sistema == 'Windows':
                # Windows nativo
                subprocess.Popen(['explorer', pasta])
            else:
                # WSL - usar explorer.exe
                subprocess.Popen(['explorer.exe', pasta.replace('\\', '/')])
            
            self.enviar_json_response({
                'sucesso': True,
                'mensagem': f'Explorer aberto na pasta {pasta}'
            })
            
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.enviar_json_response({
                'sucesso': False,
                'erro': f'Erro ao abrir Explorer: {str(e)}'
            }, 500)
    
    def listar_xmls(self):
        """Lista arquivos XML no diretório especificado"""
        try:
            query_params = parse_qs(urlparse(self.path).query)
            diretorio = query_params.get('diretorio', [''])[0]
            
            if not diretorio:
                self.enviar_json_response({'erro': 'Diretório não especificado'}, 400)
                return
            
            # Decodificar URL
            diretorio = urllib.parse.unquote(diretorio)
            diretorio_path = Path(diretorio)
            
            if not diretorio_path.exists():
                self.enviar_json_response({'erro': 'Diretório não existe'}, 400)
                return
            
            # Buscar arquivos XML
            arquivos_xml = sorted(glob.glob(str(diretorio_path / "*-nfe.xml")))
            arquivos_nomes = [Path(arquivo).name for arquivo in arquivos_xml]
            
            response = {
                'sucesso': True,
                'diretorio': str(diretorio_path),
                'arquivos': arquivos_nomes,
                'total': len(arquivos_nomes)
            }
            
            self.enviar_json_response(response)
            
        except Exception as e:
            self.enviar_json_response({'erro': f'Erro ao listar XMLs: {str(e)}'}, 500)
    
    def ler_xmls_diretorio(self):
        """Lê o conteúdo dos arquivos XML do diretório especificado"""
        try:
            # Ler dados do POST
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            diretorio = data.get('diretorio', '')
            if not diretorio:
                self.enviar_json_response({'erro': 'Diretório não especificado'}, 400)
                return
            
            diretorio_path = Path(diretorio)
            if not diretorio_path.exists():
                self.enviar_json_response({'erro': 'Diretório não existe'}, 400)
                return
            
            # Buscar arquivos XML
            arquivos_xml = sorted(glob.glob(str(diretorio_path / "*-nfe.xml")))
            
            if not arquivos_xml:
                self.enviar_json_response({'erro': 'Nenhum arquivo XML encontrado'}, 400)
                return
            
            # Ler conteúdo de cada arquivo
            arquivos_com_conteudo = []
            for arquivo_path in arquivos_xml:
                try:
                    with open(arquivo_path, 'r', encoding='utf-8') as f:
                        conteudo = f.read()
                    
                    nome_arquivo = Path(arquivo_path).name
                    arquivos_com_conteudo.append({
                        'nome': nome_arquivo,
                        'conteudo': conteudo
                    })
                except Exception as e:
                    print(f"Erro ao ler arquivo {arquivo_path}: {e}")
            
            # Extrair nome da pasta
            nome_pasta = diretorio_path.name
            
            response = {
                'sucesso': True,
                'arquivos': arquivos_com_conteudo,
                'nome_pasta': nome_pasta,
                'total': len(arquivos_com_conteudo)
            }
            
            self.enviar_json_response(response)
            
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.enviar_json_response({'erro': f'Erro ao ler XMLs: {str(e)}'}, 500)
    
    def processar_xmls(self):
        """Processa os arquivos XML e gera a planilha Excel"""
        try:
            # Ler dados do POST
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            diretorio = data.get('diretorio', '')
            if not diretorio:
                self.enviar_json_response({'erro': 'Diretório não especificado'}, 400)
                return
            
            diretorio_path = Path(diretorio)
            if not diretorio_path.exists():
                self.enviar_json_response({'erro': 'Diretório não existe'}, 400)
                return
            
            # Buscar arquivos XML
            arquivos_xml = sorted(glob.glob(str(diretorio_path / "*-nfe.xml")))
            
            if not arquivos_xml:
                self.enviar_json_response({'erro': 'Nenhum arquivo XML encontrado'}, 400)
                return
            
            # Processar arquivos
            arquivo_saida = diretorio_path / 'NFe_Import.xlsx'
            
            # Chamar a função do conversor
            criar_excel_una_sheets(arquivos_xml, TAGS_SELECIONADAS, str(arquivo_saida))
            
            response = {
                'sucesso': True,
                'arquivo_saida': str(arquivo_saida),
                'arquivos_processados': len(arquivos_xml),
                'mensagem': f'Planilha gerada com sucesso! {len(arquivos_xml)} arquivo(s) processado(s).'
            }
            
            self.enviar_json_response(response)
            
        except Exception as e:
            self.enviar_json_response({'erro': f'Erro ao processar XMLs: {str(e)}'}, 500)
    
    def processar_conteudo_xmls(self):
        """Processa o conteúdo dos arquivos XML enviados pelo navegador"""
        try:
            import tempfile
            import shutil
            
            # Ler dados do POST
            content_length = int(self.headers['Content-Length'])
            post_data = self.rfile.read(content_length)
            data = json.loads(post_data.decode('utf-8'))
            
            arquivos = data.get('arquivos', [])
            nome_pasta = data.get('nome_pasta', 'XML')
            
            if not arquivos:
                self.enviar_json_response({'erro': 'Nenhum arquivo enviado'}, 400)
                return
            
            # Criar diretório temporário para XMLs
            temp_dir = tempfile.mkdtemp(prefix='nfe_')
            
            try:
                # Salvar arquivos XML no diretório temporário
                arquivos_salvos = []
                for arquivo in arquivos:
                    nome = arquivo['nome']
                    conteudo = arquivo['conteudo']
                    
                    caminho_arquivo = Path(temp_dir) / nome
                    with open(caminho_arquivo, 'w', encoding='utf-8') as f:
                        f.write(conteudo)
                    
                    arquivos_salvos.append(str(caminho_arquivo))
                
                # Diretório de saída FIXO: C:\XML
                diretorio_saida = Path('C:/XML')
                
                # Criar diretório se não existir
                diretorio_saida.mkdir(parents=True, exist_ok=True)
                
                # Arquivo de saída em C:\XML\NFe_Import.xlsx
                arquivo_saida = diretorio_saida / 'NFe_Import.xlsx'
                
                # Verificar se arquivo já existe e coletar XMLs já importados
                arquivo_existia = arquivo_saida.exists()
                arquivos_ja_importados = set()
                
                if arquivo_existia:
                    try:
                        from openpyxl import load_workbook
                        wb = load_workbook(arquivo_saida)
                        ws = wb.active
                        
                        # Encontrar coluna ARQUIVO
                        col_arquivo_idx = None
                        for col_idx in range(1, ws.max_column + 1):
                            header_val = ws.cell(row=1, column=col_idx).value
                            if header_val == 'ARQUIVO' or header_val == '_arquivo':
                                col_arquivo_idx = col_idx
                                break
                        
                        # Coletar nomes de arquivos já importados
                        if col_arquivo_idx:
                            for row_idx in range(2, ws.max_row + 1):
                                arquivo_nome = ws.cell(row=row_idx, column=col_arquivo_idx).value
                                if arquivo_nome:
                                    arquivos_ja_importados.add(arquivo_nome)
                        
                        wb.close()
                    except Exception as e:
                        print(f"Erro ao ler planilha existente: {e}")
                
                # Contar XMLs novos vs já existentes
                nomes_arquivos_enviados = [arquivo['nome'] for arquivo in arquivos]
                xmls_novos = [nome for nome in nomes_arquivos_enviados if nome not in arquivos_ja_importados]
                xmls_ja_existentes = [nome for nome in nomes_arquivos_enviados if nome in arquivos_ja_importados]
                
                # Chamar a função do conversor (que já faz importação incremental)
                criar_excel_una_sheets(arquivos_salvos, TAGS_SELECIONADAS, str(arquivo_saida))
                
                # Mensagem diferente se foi incremental ou novo
                if len(xmls_novos) > 0 and len(xmls_ja_existentes) > 0:
                    mensagem = f'Planilha atualizada! {len(xmls_novos)} novo(s) XML(s) importado(s), {len(xmls_ja_existentes)} já existente(s).'
                elif len(xmls_novos) > 0:
                    mensagem = f'Planilha gerada com sucesso! {len(xmls_novos)} novo(s) XML(s) importado(s).'
                else:
                    mensagem = f'Todos os {len(xmls_ja_existentes)} XML(s) já estavam importados. Nenhuma alteração feita.'
                
                response = {
                    'sucesso': True,
                    'arquivo_saida': str(arquivo_saida),
                    'arquivos_processados': len(arquivos),
                    'arquivo_existia': arquivo_existia,
                    'xmls_novos': len(xmls_novos),
                    'xmls_ja_existentes': len(xmls_ja_existentes),
                    'mensagem': mensagem
                }
                
                self.enviar_json_response(response)
                
            finally:
                # Limpar apenas diretório temporário dos XMLs
                shutil.rmtree(temp_dir, ignore_errors=True)
            
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.enviar_json_response({'erro': f'Erro ao processar XMLs: {str(e)}'}, 500)
    
    def enviar_json_response(self, data, status_code=200):
        """Envia resposta JSON"""
        self.send_response(status_code)
        self.send_header('Content-type', 'application/json; charset=utf-8')
        self.send_header('Access-Control-Allow-Origin', '*')
        self.end_headers()
        
        json_data = json.dumps(data, ensure_ascii=False, indent=2)
        self.wfile.write(json_data.encode('utf-8'))
    
    def log_message(self, format, *args):
        """Customiza as mensagens de log"""
        print(f"[{self.date_time_string()}] {format % args}")


def iniciar_servidor(porta=8080):
    """Inicia o servidor web"""
    try:
        server_address = ('localhost', porta)
        httpd = HTTPServer(server_address, ConversorHandler)
        
        print("=" * 60)
        print("🚀 SERVIDOR CONVERSOR NF-e INICIADO")
        print("=" * 60)
        print(f"📍 Endereço: http://localhost:{porta}")
        print(f"📁 Diretório: {os.getcwd()}")
        print("=" * 60)
        print("💡 Dicas:")
        print("   • O navegador será aberto automaticamente")
        print("   • Pressione Ctrl+C para parar o servidor")
        print("   • Certifique-se de que o arquivo conversor_nfe_web.html existe")
        print("=" * 60)
        
        # Abrir navegador automaticamente após um pequeno delay
        def abrir_navegador():
            import time
            time.sleep(1)
            webbrowser.open(f'http://localhost:{porta}')
        
        threading.Thread(target=abrir_navegador, daemon=True).start()
        
        # Iniciar servidor
        httpd.serve_forever()
        
    except KeyboardInterrupt:
        print("\n\n🛑 Servidor interrompido pelo usuário")
        httpd.shutdown()
    except OSError as e:
        if "Address already in use" in str(e):
            print(f"❌ Erro: Porta {porta} já está em uso.")
            print(f"💡 Tente usar uma porta diferente ou feche o programa que está usando a porta {porta}")
        else:
            print(f"❌ Erro ao iniciar servidor: {e}")
    except Exception as e:
        print(f"❌ Erro inesperado: {e}")


if __name__ == '__main__':
    # Verificar se os arquivos necessários existem
    arquivos_necessarios = ['conversor_nfe_web.html', 'converter_nfe_single_sheet.py']
    arquivos_faltando = []
    
    for arquivo in arquivos_necessarios:
        if not os.path.exists(arquivo):
            arquivos_faltando.append(arquivo)
    
    if arquivos_faltando:
        print("❌ Arquivos necessários não encontrados:")
        for arquivo in arquivos_faltando:
            print(f"   • {arquivo}")
        print("\n💡 Certifique-se de que todos os arquivos estão no mesmo diretório.")
        input("Pressione Enter para sair...")
        sys.exit(1)
    
    # Verificar se as dependências estão instaladas
    try:
        import openpyxl
    except ImportError:
        print("❌ Dependência 'openpyxl' não encontrada.")
        print("💡 Execute: pip install openpyxl")
        input("Pressione Enter para sair...")
        sys.exit(1)
    
    # Iniciar servidor
    porta = 8080
    if len(sys.argv) > 1:
        try:
            porta = int(sys.argv[1])
        except ValueError:
            print("❌ Porta inválida. Usando porta padrão 8080.")
    
    iniciar_servidor(porta)