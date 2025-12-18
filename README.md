# 📊 Conversor NF-e XML para Excel

Sistema completo para conversão de arquivos XML de Notas Fiscais Eletrônicas (NF-e) em planilhas Excel formatadas, com interface web moderna e importação incremental inteligente.

![Versão](https://img.shields.io/badge/versão-2.0-blue)
![Python](https://img.shields.io/badge/python-3.10+-green)
![Licença](https://img.shields.io/badge/licença-MIT-orange)

---

## 📋 Índice

- [Características](#-características)
- [Requisitos](#-requisitos)
- [Instalação](#-instalação)
- [Modos de Uso](#-modos-de-uso)
  - [Interface Web (Recomendado)](#1-interface-web-recomendado)
  - [Linha de Comando](#2-linha-de-comando)
- [Estrutura da Planilha](#-estrutura-da-planilha)
- [Funcionalidades Avançadas](#-funcionalidades-avançadas)
- [Arquitetura do Sistema](#-arquitetura-do-sistema)
- [Solução de Problemas](#-solução-de-problemas)
- [Contribuindo](#-contribuindo)

---

## ✨ Características

### 🎯 Principais Funcionalidades

- **Interface Web Moderna**: Design responsivo com visual profissional INBRACEL
- **Importação Incremental**: Adiciona apenas XMLs novos, evitando duplicação de dados
- **Seleção Visual de Arquivos**: Suporte a File System Access API (Chrome/Edge)
- **Processamento em Lote**: Converte múltiplos XMLs de uma só vez
- **Formatação Profissional**: Planilha Excel com formatação contábil brasileira
- **Cálculos Automáticos**: Coluna especial com valor líquido (vBC - PIS - COFINS)
- **Rastreamento de Origem**: Coluna ARQUIVO para identificar fonte dos dados
- **Destino Fixo**: Salva automaticamente em `C:\XML\NFe_Import.xlsx`

### 📊 Dados Extraídos (23 Colunas)

| Coluna | Campo | Descrição |
|--------|-------|-----------|
| A | NF | Número da Nota Fiscal |
| B | OS | Ordem de Serviço (extraído de infCpl) |
| C | TOTAL DA NF-E | Valor total da nota |
| D | VALOR TOTAL DOS PRODUTOS | Soma dos produtos |
| E | PESO LÍQUIDO | Peso líquido da carga |
| F | PESO BRUTO | Peso bruto da carga |
| G | ITEM | Número do item na nota |
| H | UN | Unidade Tributável (por item) |
| I | QUANTIDADE | Quantidade Comercial (por item) |
| J | VALOR DO ITEM | Valor do produto + IPI |
| K | VALOR DO ITEM SEM IPI | Valor do produto sem IPI |
| L | VALOR DO ITEM LÍQUIDO | vBC - vPIS - vCOFINS |
| M | ICMS / ISS | Valor do ICMS |
| N | ICMS ALÍQUOTA | Alíquota do ICMS (%) |
| O | OPERAÇÃO | Código CFOP |
| P | EMPRESA | Nome do destinatário |
| Q | IPI | Valor do IPI |
| R | IPI ALÍQUOTA | Alíquota do IPI (%) |
| S | PIS | Valor do PIS |
| T | ALÍQUOTA PIS | Alíquota do PIS (%) |
| U | COFINS | Valor do COFINS |
| V | ALÍQUOTA COFINS | Alíquota do COFINS (%) |
| W | DATA DE EMISSÃO | Data de emissão da NF-e |
| X | ARQUIVO | Nome do arquivo XML de origem |

---

## 🔧 Requisitos

### Sistema Operacional
- Windows 10 ou superior
- Windows Server 2016 ou superior

### Software Necessário
- **Python 3.10 ou superior**
  - Download: https://www.python.org/downloads/
  - ⚠️ **IMPORTANTE**: Durante a instalação, marque a opção "Add Python to PATH"

### Dependências Python
- `openpyxl` - Manipulação de arquivos Excel (instalado automaticamente)

### Navegadores Recomendados (para Interface Web)
- Google Chrome (recomendado)
- Microsoft Edge (recomendado)
- Firefox (funcional, mas sem seleção visual de pasta)

---

## 📥 Instalação

### Opção 1: Instalação Automática (Recomendado)

1. **Baixe todos os arquivos do projeto** para uma pasta de sua escolha

2. **Execute o instalador**:
   ```
   Duplo clique em: executar_instalar_e_converter.bat
   ```

   O script irá:
   - ✅ Verificar se o Python está instalado
   - ✅ Instalar/atualizar o pip
   - ✅ Instalar a biblioteca openpyxl
   - ✅ Executar o conversor

### Opção 2: Instalação Manual

1. **Instale o Python**:
   - Baixe em: https://www.python.org/downloads/
   - Execute o instalador
   - ✅ Marque "Add Python to PATH"
   - Clique em "Install Now"

2. **Instale as dependências**:
   ```bash
   pip install openpyxl
   ```

3. **Verifique a instalação**:
   ```bash
   python --version
   pip list
   ```

---

## 🚀 Modos de Uso

### 1. Interface Web (Recomendado)

#### Iniciar o Servidor

**Método 1: Duplo clique**
```
Duplo clique em: iniciar_conversor_web.bat
```

**Método 2: Linha de comando**
```bash
python servidor_web.py
```

O navegador abrirá automaticamente em `http://localhost:8080`

#### Como Usar a Interface Web

1. **Selecionar Arquivos XML**
   
   **Opção A: Seleção Visual (Chrome/Edge)**
   - Clique no botão "📁 Selecionar Pasta"
   - Navegue até a pasta com os XMLs
   - Selecione a pasta
   - Os arquivos serão listados automaticamente

   **Opção B: Caminho Manual**
   - Digite o caminho completo no campo (ex: `D:\XML`)
   - Pressione Enter ou clique fora do campo
   - Os arquivos serão listados automaticamente

2. **Processar XMLs**
   - Clique no botão "🔄 Processar XMLs"
   - Aguarde o processamento (barra de progresso)
   - Veja o resultado com estatísticas de importação

3. **Acessar a Planilha**
   - Clique em "📂 Abrir Pasta C:\XML"
   - O Windows Explorer abrirá na pasta
   - Abra o arquivo `NFe_Import.xlsx`

4. **Nova Importação**
   - Clique em "🔄 Nova Importação"
   - Repita o processo com novos XMLs

#### Recursos da Interface Web

- ✅ **Importação Incremental**: XMLs já importados são ignorados automaticamente
- ✅ **Contador Inteligente**: Mostra quantos XMLs são novos vs já existentes
- ✅ **Destino Fixo**: Sempre salva em `C:\XML\NFe_Import.xlsx`
- ✅ **Sem Duplicação**: Verifica coluna ARQUIVO antes de importar
- ✅ **Feedback Visual**: Barra de progresso e mensagens claras

---

### 2. Linha de Comando

#### Execução Direta

```bash
python converter_nfe_single_sheet.py
```

#### Menu Interativo

Ao executar, você verá:

```
============================================================
    CONVERSOR DE NF-e XML PARA EXCEL
============================================================

Escolha uma opção:
1. Usar diretório atual
2. Digitar caminho personalizado
3. Sair

Digite sua opção (1, 2 ou 3):
```

#### Opções do Menu

**Opção 1: Diretório Atual**
- Processa XMLs na pasta onde o script está
- Salva `NFe_Import.xlsx` na mesma pasta

**Opção 2: Caminho Personalizado**
- Digite o caminho completo (ex: `C:\Users\Usuario\Documents\XMLs`)
- Aceita caminhos relativos (ex: `.\XML` ou `..\Notas`)
- Salva `NFe_Import.xlsx` na pasta especificada

**Opção 3: Sair**
- Encerra o programa

---

## 📊 Estrutura da Planilha

### Formatação Aplicada

#### Cabeçalho
- **Cor de fundo**: Azul INBRACEL (#366092)
- **Fonte**: Branca, negrito
- **Alinhamento**: Centralizado

#### Dados
- **Alinhamento**: Centralizado em todas as células
- **Formatação numérica**:
  - Valores monetários: Formato contábil brasileiro (R$ #.##0,00)
  - Porcentagens: Formato percentual (0% ou 0,00%)
  - Pesos: 3 casas decimais (#.##0,000)
  - Quantidade: 4 casas decimais (#.##0,0000)
  - Datas: Formato brasileiro (DD/MM/YYYY)
  - Unidade (UN): Formato texto

#### Tabela Excel
- **Estilo**: TableStyleMedium2
- **Recursos**: Filtros automáticos, linhas zebradas
- **Nome**: TabelaNFe

### Largura das Colunas
- Ajuste automático baseado no conteúdo
- Mínimo: 11 caracteres
- Máximo: 70 caracteres

---

## 🎯 Funcionalidades Avançadas

### 1. Importação Incremental

O sistema verifica automaticamente se um XML já foi importado:

```python
# Verifica coluna ARQUIVO
arquivos_importados = set()
for row in planilha:
    if row['ARQUIVO']:
        arquivos_importados.add(row['ARQUIVO'])

# Filtra apenas XMLs novos
xmls_novos = [xml for xml in xmls if xml not in arquivos_importados]
```

**Benefícios**:
- ✅ Nunca duplica dados
- ✅ Permite múltiplas importações
- ✅ Mantém histórico completo
- ✅ Economiza tempo de processamento

### 2. Cálculos Especiais

#### Coluna J: Valor do Item Líquido
```
VALOR DO ITEM LÍQUIDO = vBC - vPIS - vCOFINS
```

Representa o valor base de cálculo menos os impostos PIS e COFINS.

#### Coluna H: Valor do Item com IPI
```
VALOR DO ITEM = vProd + vIPI
```

Soma o valor do produto com o IPI, quando aplicável.

#### Coluna B: Ordem de Serviço
Extrai automaticamente o número após "PI " no campo `infCpl`:
```
Texto: "Referente ao PI 24.712 - Serviço XYZ"
Resultado: 24712
```

### 3. Tratamento de Dados

- **Valores vazios**: Células em branco quando o campo não existe no XML
- **Conversão de tipos**: Automática para números, datas e porcentagens
- **Encoding**: UTF-8 para suporte a caracteres especiais
- **Namespace**: Tratamento correto do namespace NFe

---

## 🏗️ Arquitetura do Sistema

### Estrutura de Arquivos

```
projeto/
│
├── 📄 converter_nfe_single_sheet.py    # Motor de conversão
├── 🌐 servidor_web.py                  # Servidor HTTP + API REST
├── 🎨 conversor_nfe_web.html           # Interface web
├── 🚀 iniciar_conversor_web.bat        # Launcher da interface web
├── ⚙️ executar_instalar_e_converter.bat # Instalador + conversor CLI
├── 📖 README.md                        # Esta documentação
│
├── 📁 logo/
│   └── logo-inbracel-stacked.png       # Logo da empresa
│
├── 📁 backup/                          # Versões anteriores
├── 📁 backup html/                     # Versões anteriores da interface
└── 📁 XML/                             # Pasta de exemplo (opcional)
```

### Componentes do Sistema

#### 1. Motor de Conversão (`converter_nfe_single_sheet.py`)

**Responsabilidades**:
- Parsing de arquivos XML
- Extração de dados conforme tags configuradas
- Geração de planilha Excel formatada
- Importação incremental

**Principais Funções**:
```python
criar_excel_una_sheets(arquivos_xml, tags, arquivo_saida)
gerar_linhas(arquivos_xml, tags)
obter_valor_tag_para_item(infNFe, det, tag)
extrair_valor_por_caminho(base_elem, caminho)
```

#### 2. Servidor Web (`servidor_web.py`)

**Responsabilidades**:
- Servir interface HTML
- Processar requisições HTTP
- Gerenciar APIs REST
- Abrir navegador automaticamente

**APIs Disponíveis**:

| Endpoint | Método | Descrição |
|----------|--------|-----------|
| `/` | GET | Serve a interface HTML |
| `/api/listar_xmls` | GET | Lista XMLs em um diretório |
| `/api/ler_xmls_diretorio` | POST | Lê conteúdo dos XMLs |
| `/api/processar_conteudo` | POST | Processa XMLs e salva em C:\XML |
| `/api/abrir_pasta` | GET | Abre Windows Explorer |
| `/logo/*` | GET | Serve arquivos estáticos |

#### 3. Interface Web (`conversor_nfe_web.html`)

**Tecnologias**:
- HTML5
- CSS3 (design responsivo)
- JavaScript (ES6+)
- File System Access API
- Fetch API

**Principais Funções JavaScript**:
```javascript
selecionarPasta()                    // Seleção visual de pasta
processarArquivosLocalmente()        // Processa XMLs do navegador
processarXMLsDoServidor()            // Processa XMLs do servidor
mostrarResultadosReais(data)         // Exibe resultados
abrirPastaExplorer()                 // Abre pasta no Explorer
```

### Fluxo de Dados

#### Fluxo 1: Seleção Visual (Chrome/Edge)
```
Usuário clica "Selecionar Pasta"
    ↓
File System Access API abre explorador
    ↓
Usuário seleciona pasta
    ↓
JavaScript lê arquivos XML
    ↓
Envia conteúdo para /api/processar_conteudo
    ↓
Servidor salva temporariamente
    ↓
Chama converter_nfe_single_sheet.py
    ↓
Salva em C:\XML\NFe_Import.xlsx
    ↓
Retorna estatísticas para interface
```

#### Fluxo 2: Caminho Manual
```
Usuário digita caminho (ex: D:\XML)
    ↓
JavaScript chama /api/listar_xmls
    ↓
Servidor lista arquivos
    ↓
Usuário clica "Processar XMLs"
    ↓
JavaScript chama /api/ler_xmls_diretorio
    ↓
Servidor lê conteúdo dos XMLs
    ↓
Envia para /api/processar_conteudo
    ↓
Servidor salva temporariamente
    ↓
Chama converter_nfe_single_sheet.py
    ↓
Salva em C:\XML\NFe_Import.xlsx
    ↓
Retorna estatísticas para interface
```

---

## 🔍 Solução de Problemas

### Problema: Python não encontrado

**Sintomas**:
```
'python' não é reconhecido como um comando interno ou externo
```

**Solução**:
1. Reinstale o Python
2. ✅ Marque "Add Python to PATH" durante instalação
3. Reinicie o computador
4. Teste: `python --version`

---

### Problema: Erro ao instalar openpyxl

**Sintomas**:
```
ERROR: Could not install packages due to an OSError
```

**Solução**:
```bash
# Atualizar pip
python -m pip install --upgrade pip

# Instalar com permissões de usuário
pip install --user openpyxl

# Ou usar py launcher
py -3 -m pip install openpyxl
```

---

### Problema: Porta 8080 já em uso

**Sintomas**:
```
OSError: [WinError 10048] Apenas uma utilização de cada endereço de soquete
```

**Solução**:
```bash
# Usar porta diferente
python servidor_web.py 8081

# Ou encontrar processo usando porta 8080
netstat -ano | findstr :8080
taskkill /PID <número_do_processo> /F
```

---

### Problema: XMLs não encontrados

**Sintomas**:
```
❌ Nenhum arquivo XML de NF-e (*-nfe.xml) encontrado
```

**Verificações**:
1. ✅ Arquivos terminam com `-nfe.xml`
2. ✅ Caminho do diretório está correto
3. ✅ Arquivos não estão em subpastas

**Exemplo de nome correto**:
```
✅ 35251100971248000108550010000260791468729771-nfe.xml
❌ nota_fiscal.xml
❌ 35251100971248000108550010000260791468729771.xml
```

---

### Problema: Planilha não abre no Excel

**Sintomas**:
- Arquivo corrompido
- Erro ao abrir

**Solução**:
1. Verifique se o Excel está instalado
2. Tente abrir com LibreOffice Calc
3. Verifique permissões da pasta `C:\XML`
4. Execute como administrador

---

### Problema: Dados duplicados na planilha

**Causa**: Importação incremental não funcionou

**Solução**:
1. Verifique se a coluna ARQUIVO existe
2. Delete a planilha e reimporte
3. Verifique se os nomes dos XMLs são únicos

---

### Problema: Interface web não abre

**Sintomas**:
- Navegador não abre automaticamente
- Página não carrega

**Solução**:
1. Abra manualmente: `http://localhost:8080`
2. Verifique firewall do Windows
3. Teste em outro navegador
4. Verifique se o servidor iniciou corretamente

---

## 🤝 Contribuindo

Contribuições são bem-vindas! Para contribuir:

1. Fork o projeto
2. Crie uma branch para sua feature (`git checkout -b feature/MinhaFeature`)
3. Commit suas mudanças (`git commit -m 'Adiciona MinhaFeature'`)
4. Push para a branch (`git push origin feature/MinhaFeature`)
5. Abra um Pull Request

---

## 📝 Notas de Versão

### Versão 2.1 (Atual)
- ✨ Novas colunas: UN (Coluna H) e QUANTIDADE (Coluna I)
- ✨ Total de 23 colunas extraídas
- ✨ Formatação especial para quantidade (4 casas decimais)
- 🔄 Reorganização: Colunas H-U deslocadas para J-W para acomodar UN e QUANTIDADE

### Versão 2.0
- ✨ Interface web moderna
- ✨ Importação incremental inteligente
- ✨ Seleção visual de pasta (File System Access API)
- ✨ Destino fixo em C:\XML
- ✨ Contador de XMLs novos vs existentes
- ✨ Botão para abrir pasta no Explorer
- ✨ Suporte a caminho manual e seleção visual
- 🐛 Correção: Ambos métodos salvam em C:\XML

### Versão 1.0
- ✅ Conversão básica XML para Excel
- ✅ Linha de comando
- ✅ Formatação profissional
- ✅ 21 colunas de dados

---

## 📄 Licença

Este projeto está sob a licença MIT. Veja o arquivo `LICENSE` para mais detalhes.

---

## 👥 Autores

- **Equipe INBRACEL** - Desenvolvimento e manutenção

---

## 📞 Suporte

Para suporte e dúvidas:
- 📧 Email: suporte@inbracel.com.br
- 📱 Telefone: (XX) XXXX-XXXX
- 🌐 Website: www.inbracel.com.br

---

## 🙏 Agradecimentos

- Biblioteca openpyxl pela manipulação de arquivos Excel
- Comunidade Python pelo suporte
- Usuários pelos feedbacks e sugestões

---

**Desenvolvido com ❤️ pela equipe INBRACEL**
