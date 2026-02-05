import os
import xmltodict
import pandas as pd
import datetime as dt
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

class CTe:
  def __init__(self, caminho):
    with open(caminho,"rb") as file:
      self.dic_file = xmltodict.parse(file)
    self.base = self.dic_file['cteProc']['CTe']['infCte']

    self.codFornecedores = {
      "LOGSERVICE CONTAGEM": 535219,
      "LOGSERVICE GUARULHOS": 535505,
      "LOGSERVICE PARAUAPEBAS": 556542,
      "MULTISERVICE CONTAGEM": 526960,
      "MULTISERVICE GUARULHOS": 534543,
      "MULTISERVICE PARAUAPEBAS": 551461,
      "RYCIM CONTAGEM" : 603603,
    }
    self.plantasCNPJ = {
      "02336124001492" : 810,
      "02336124001069" : 806,
      "02336124000925" : 807,
      "02336124001301" : 812,
      "02336124002030" : 813,
      "02336124002111" : 814,
      "02336124001140" : 808,
      "02336124001816" : 809,
      "02336124000844" : 804,
      "02336124001573" : 811,
      "02336124002200" : 815,
    }
    self.domiciliosFiscais = {
      804 : ['MG 3137601', "84D211", "84D223"],
      806 : ['PA 1505536', "84G211", "84G223"],
      807 : ['PA 1505536', "84G211", "84G223"],
      808 : ['MG 3117504', "84D211", "84D223"],
      809 : ['MG 3118304', "84D211", "84D223"],
      810 : ['MG 3106200', "84D211", "84J223"],
      811 : ['SE 2806107', "84G211", "84G223"],
      812 : ['PA 1505536', "84G211", "84G223"],
      813 : ['PA 1505536', "84G211", "84G223"],
      814 : ['PA 1505536', "84G211", "84G223"],
      815 : ['PA 1505536', "84G211", "84G223"],
    }
    self.tipos = {
      "LOGSERVICE" : "Transferência",
      "LINAVE" : "Transferência",
      "SALOBO" : "Cliente",
      "VALE" : "Cliente",
      "ANGLO" : "Cliente",
      "U" : "Cliente",
      "CSN" : "Cliente",
      "CIA.VALE" : "Cliente",
    }
    self.percentICMS = {
      "0.00" : [110002857, 110002871],
      "7.00" : [110002858, 110002845],
      "12.00" : [110002859, 110002846],
      "19.00" : [110002860, 110002847],
    }

    self.extrairFornecedor()
    self.extrairChave()
    self.extrairNumeroSerie()
    self.extrairRota()
    self.extrairExpedidor()
    self.extrairRecebedor()
    self.extrairTomador()
    self.extrairDatas()
    self.extrairValores()
    self.extrairAliquota()
    self.observacoes()
    self.definirTipo()
    self.extrairDenominacao()
    self.extrairMaterial()
    self.extrairContaRazao()
    self.extrairDomFiscal()
    self.extrairCentroCusto()
    self.extrairCFOP()

  def extrairChave(self):
    self.chaveCompleta = self.dic_file['cteProc']['protCTe']['infProt']['chCTe']
    self.chave = self.chaveCompleta[-9:-1]
    self.verificador = int(self.chaveCompleta[-1])

  def extrairFornecedor(self):
    self.fornecedorNome = self.base['emit']['xNome'].split()[0]
    self.fornecedorMunicipio = self.base['emit']['enderEmit']['xMun']
    self.fornecedorUF = self.base['emit']['enderEmit']['UF']
    self.fornecedorCNPJ = self.base['emit']['CNPJ']

    if self.fornecedorNome == "MULTI":
      self.fornecedorNome = "MULTISERVICE"

    self.fornecedorCod = self.codFornecedores[f'{self.fornecedorNome} {self.fornecedorMunicipio}']

  def extrairNumeroSerie(self):
    self.numero = int(self.base['ide']['nCT'])
    self.serie = int(self.base['ide']['serie'])

  def extrairRota(self):
    self.origem = self.base['ide']['xMunIni']
    self.destino = self.base['ide']['xMunFim']
    self.origemUF = self.base['ide']['UFIni']
    self.destinoUF = self.base['ide']['UFFim']

    if self.origemUF == self.destinoUF:
      self.rotaTipo = "Intraestadual"
    else:
      self.rotaTipo = "Interestadual"

  def extrairTomador(self):
    try:
      self.codTomador = int(self.base['ide']['toma3']['toma'])
      if self.codTomador == 0:
        tomador = 'rem'
        Tomador = 'Reme'
      elif self.codTomador == 3:
        tomador = 'dest'
        Tomador = 'Dest'
      self.tomadorNome = self.base[f'{tomador}']['xNome']
      self.tomadorMunicipio = self.base[f'{tomador}'][f"ender{Tomador}"]['xMun']
      self.tomadorUF = self.base[f'{tomador}'][f"ender{Tomador}"]['UF']
      self.tomadorCNPJ = self.base[f'{tomador}']['CNPJ']
      self.planta = self.plantasCNPJ[self.tomadorCNPJ]

    except:
      self.codTomador = int(self.base['ide']['toma4']['toma'])
      self.tomadorNome = self.base['ide']['toma4']['xNome']
      self.tomadorMunicipio = self.base['ide']['toma4']['enderToma']['xMun']
      self.tomadorUF = self.base['ide']['toma4']['enderToma']['UF']
      self.tomadorCNPJ = self.base['ide']['toma4']['CNPJ']
      self.planta = self.plantasCNPJ[self.tomadorCNPJ]

  def extrairExpedidor(self):
    try:
      self.expedidorNome = self.base['exped']['xNome']
      self.expedidorPriNome = self.expedidorNome.split()[0]
      self.expedidorMunicipio = self.base['exped']['enderExped']['xMun']
    except:
      self.expedidorNome = self.base['rem']['xNome']
      self.expedidorPriNome = self.expedidorNome.split()[0]
      self.expedidorMunicipio = self.base['rem']['enderReme']['xMun']

  def extrairRecebedor(self):
    try:
      self.recebedorNome = self.base['receb']['xNome']
      self.recebedorPriNome = self.recebedorNome.split()[0]
      self.recebedorMunicipio = self.base['receb']['enderReceb']['xMun']
    except:
      self.recebedorNome = self.base['dest']['xNome']
      self.recebedorPriNome = self.recebedorNome.split()[0]
      self.recebedorMunicipio = self.base['dest']['enderDest']['xMun']

  def extrairDatas(self):
    emissao = dt.datetime(int(self.base['ide']['dhEmi'][0:4]),
                        int(self.base['ide']['dhEmi'][5:7]),
                        int(self.base['ide']['dhEmi'][8:10]))
    vencimento = emissao + dt.timedelta(days=45)
    self.dias_vencimento = 45
    self.data = emissao
    self.emissao = emissao.strftime("%d.%m.%Y")
    self.vencimento = vencimento.strftime("%d/%m/%Y")

  def extrairValores(self):
    self.valorTotal = float(self.base['vPrest']['vTPrest'])
    self.valorReceber = float(self.base['vPrest']['vRec'])
    self.valorICMS = float(self.base['imp']['vTotTrib'])
    self.valorLiquido = round(self.valorTotal - self.valorICMS,2)

  def extrairAliquota(self):
    if self.valorICMS == 0:
      self.pICMS = '0.00'
    else:
      try:
        self.pICMS = self.base['imp']['ICMS']['ICMS00']['pICMS']
      except:
        self.pICMS = self.base['imp']['ICMS']['ICMSOutraUF']['pICMSOutraUF']

    if self.valorICMS == 0:
      self.codigoICMS = 'C0'
    else:
      self.codigoICMS = 'RE'

  def definirTipo(self):
    if self.importacao == True:
      self.tipo = f"Importação"
    elif self.origem == "PARAUAPEBAS" and self.destino == "CONSELHEIRO LAFAIETE":
      self.tipo = "PA-LFT"
    elif self.expedidorPriNome == "KOMATSU" and "DO" in self.expedidorNome or self.recebedorPriNome == "KOMATSU" and "DO" in self.recebedorNome:
      self.tipo = "KDB"
    elif self.origem == "LAGOA SANTA" and self.destino == "CONCEICAO DO MATO DENTRO":
      self.tipo = "Cliente"
    elif "KOMATSU" in self.expedidorNome and "KOMATSU" in self.recebedorNome:
      self.tipo = "Transferência"
    elif self.expedidorPriNome in self.tipos.keys():
      self.tipo = self.tipos[self.expedidorPriNome]
    elif self.recebedorPriNome in self.tipos.keys():
      self.tipo = self.tipos[self.recebedorPriNome]
    elif self.expedidorPriNome in self.tipos.keys() and self.tipos[self.expedidorPriNome] == "Cliente" and self.recebedorPriNome in self.tipos.keys() and self.tipos[self.recebedorPriNome] == "Cliente":
      self.tipo = "Cliente-Cliente"
    else:
      self.tipo = "Fornecedor"

  def extrairDenominacao(self):
    if self.tipo == "Cliente":
      if self.expedidorPriNome == "SALOBO":
        self.expedidorPriNome = "VALE"
      if self.recebedorPriNome == "SALOBO":
        self.recebedorPriNome = "VALE"
      if self.expedidorPriNome == "CIA.VALE":
        self.expedidorPriNome = "VALE"
      if self.recebedorPriNome == "CIA.VALE":
        self.recebedorPriNome = "VALE"
      if self.expedidorPriNome in self.tipos.keys():
        self.denominacao = f'FRETE {self.expedidorPriNome}'
      elif self.origem == "LAGOA SANTA" and self.destino == "CONCEICAO DO MATO DENTRO":
        self.denominacao = "FRETE ANGLO"
      elif self.recebedorPriNome in self.tipos.keys():
        self.denominacao = f'FRETE {self.recebedorPriNome}'
      else:
        self.denominacao = "Consultar"
    elif self.tipo == "Transferência":
      self.denominacao = 'FRETE'
    else:
      self.denominacao = "Consultar"

  def extrairMaterial(self):
    if self.pICMS in self.percentICMS.keys() and self.tipo == "Cliente":
      self.material = self.percentICMS[self.pICMS][0]
    elif self.pICMS in self.percentICMS.keys() and self.tipo == "Transferência":
      self.material = self.percentICMS[self.pICMS][1]
    else:
      self.material = "Consultar"

  def extrairContaRazao(self):
    if self.tipo == "Cliente":
      self.contaRazao = 900825
    elif self.tipo == "Transferência":
      self.contaRazao = 900563
    else:
      self.contaRazao = "Consultar"

  def extrairDomFiscal(self):
    self.domicilioFiscal = self.domiciliosFiscais[self.planta][0]

  def extrairCentroCusto(self):
    if self.tipo == "Cliente":
      self.centroCusto = self.domiciliosFiscais[self.planta][1]
    elif self.tipo == "Transferência":
      self.centroCusto = self.domiciliosFiscais[self.planta][2]
    else:
      self.centroCusto = "Consultar"

  def extrairCFOP(self):
    if self.valorICMS == 0:
      self.CFOP = "1352/AA"
    elif self.rotaTipo == "Intraestadual":
      self.CFOP = "1352/AA"
    else:
      self.CFOP = "2352/AA"

  def observacoes(self):
    self.obs = self.base['compl']['xObs'].split()
    for i, w in enumerate(self.obs):
      if w == "CHAMADO":
        if not "-" in self.obs[i + 1]:
          self.chamado = f'{self.obs[i + 1]}{self.obs[i + 2]}{self.obs[i + 3]}'
        else:
          self.chamado = self.obs[i + 1]
        break
      else:
        self.chamado = ""

    for i, w in enumerate(self.obs):
      if "ISLS" in w:
        self.importacao = True
        break
      else:
        self.importacao = False

  def extrairDados(self, layout):
    if layout == "Lançamento":
      dadosLancamento = {
        "EMISSÃO" : self.emissao,
        "DACTE/NF" :  f'{self.numero}-{self.serie}',
        "VALOR RECEBER" : self.valorReceber,
        "IVA" : "BRL",
        "CÓD. IMPOSTO" : self.codigoICMS,
        "PLANTA" : self.planta,
        "CÓD. FORN" : self.fornecedorCod,
        "DIVISÃO" : 840,
        "CTG" : "ZH",
        "CONTA RAZÃO" : self.contaRazao,
        "VALOR LÍQUIDO" : self.valorLiquido,
        "DOMICÍLIO FISCAL" : self.domicilioFiscal,
        "CENTRO DE CUSTO" : self.centroCusto,
        "QTD" : 1,
        "UNIDADE MEDIDA BÁSICA" : "UN",
        "MATERIAL" : self.material,
        "CENTRO (FILIAL)" : self.planta,
        "DENOMINAÇÃO" : self.denominacao,
        "CFOP" : self.CFOP,
        "UTILIZ. MATERIAL" : "Revenda",
        "CODE CONTROLE" : "0000.00.00",
        "CHAVE" : self.chave,
        "VENCIMENTO" : self.dias_vencimento,
        "TIPO" : self.tipo,
        "LANÇAMENTO" : "",
        "DATA" : self.data,
        "CHAVE COMPLETA" : self.chaveCompleta,
        "VERIFICADOR" : self.verificador,
        "CHAMADO" : self.chamado,
        }
      return dadosLancamento

    else:
      dadosCTe = {
        "Número" : self.numero,
        "Série" : self.serie,
        "Chave Completa" : self.chaveCompleta,
        "Chave" : self.chave,
        "Verificador" : self.verificador,
        "Origem" : self.origem,
        "Destino" : self.destino,
        "Expedidor" : self.expedidorNome,
        "Recebedor" : self.recebedorNome,
        "Fornecedor Nome" : self.fornecedorNome,
        "Fornecedor Município" : self.fornecedorMunicipio,
        "Fornecedor UF" : self.fornecedorUF,
        "Fornecedor CNPJ" : self.fornecedorCNPJ,
        "Fornecedor Cód" : self.fornecedorCod,
        "Cód Tomador" : self.codTomador,
        "Tomador Nome" : self.tomadorNome,
        "Tomador Município" : self.tomadorMunicipio,
        "Tomador UF" : self.tomadorUF,
        "Tomador CNPJ" : self.tomadorCNPJ,
        "Planta" : self.planta,
        "Data" : self.data,
        "Emissão" : self.emissao,
        "Vencimento" : self.vencimento,
        "Valor Total" : self.valorTotal,
        "Valor Receber" : self.valorReceber,
        "Valor ICMS" : self.valorICMS,
        "Valor Liquido" : self.valorLiquido,
        "% ICMS" : self.pICMS,
        "Código ICMS" : self.codigoICMS,
        "TIPO" : self.tipo,
        "Conta Razão" : self.contaRazao,
        "Domicílio Fiscal" : self.domicilioFiscal,
        "Centro Custo" : self.centroCusto,
        "Material" : self.material,
        "Denominação" : self.denominacao,
        "Rota Tipo" : self.rotaTipo,
        "CFOP" : self.CFOP,
        "Chamado" : self.chamado,
        }
      return dadosCTe
    
class RelatorioCTe:
  def __init__(self, diretorio, layout):
    data = dt.datetime.today().strftime("%d.%m.%Y")
    self.diretorios = []
    self.arquivos = os.listdir(diretorio)
    self.diretorio = diretorio
    self.nome_arquivo = f"Relatório DACTES {data}.xlsx"
    self.layout = layout

  def selecionarArquivos(self):
    for arquivo in self.arquivos:
      if not arquivo.endswith(".xml"):
        continue
      caminho_completo = os.path.join(self.diretorio, arquivo)
      self.diretorios.append(caminho_completo)
    return self.diretorios

  def exportar(self):
    normalCTE = pd.DataFrame()
    especialCTE = pd.DataFrame()
    dactesImportacao = []
    erros = []
    for i, caminho in enumerate(self.selecionarArquivos()):
      try:
        df = CTe(caminho).extrairDados(self.layout)
        if df['TIPO'] == "Transferência" or df['TIPO'] == "Cliente":
          normalCTE = pd.concat([normalCTE, pd.DataFrame(df, index=[i])])
        elif df['TIPO'] == "Fornecedor" or df['TIPO'] == "KDB" or df['TIPO'] == "PA-LFT":
          especialCTE = pd.concat([especialCTE, pd.DataFrame(df, index=[i])])
        else:
          dactesImportacao.append(f"{df['TIPO']}: {caminho}")

      except Exception as e:
        erros.append(f"{e}: {caminho} - Erro no arquivo")
        pass

    print(f'Erro no XML: {len(erros)}\n')
    for i in erros:
      print(i,"\n")
    print("\n")

    print(f'CTE Importação: {len(dactesImportacao)}\n')
    for i in dactesImportacao:
      print(i,"\n")

    with pd.ExcelWriter(self.nome_arquivo) as writer:
      normalCTE.to_excel(writer, sheet_name='Automático', index=False)
      especialCTE.to_excel(writer, sheet_name='Manual', index=False)

  def exportarEstilizado(self):
    self.exportar()
    wb = load_workbook(self.nome_arquivo)
    abas = ['Automático','Manual']

    fundo = PatternFill(start_color="0E1271", end_color="0E1271", fill_type="solid")
    fonte = Font(name='Calibri', size=11, bold=True, color='FFFFFF')
    alinhamento = Alignment(horizontal='center', vertical='center')
    borda = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
        )
    for aba in abas:
      ws = wb[aba]
      for column in ws.iter_cols(min_row=1, max_row=1):
        for cell in column:
          cell.fill = fundo
          cell.font = fonte
          cell.border = borda
          cell.alignment = alinhamento

      for row in ws.iter_rows(min_row=2):
        for cell in row:
          cell.border = borda
    wb.save(self.nome_arquivo)

diretorio = "/XML/"
relatorio = RelatorioCTe(diretorio, "Lançamento")
relatorio.exportarEstilizado()