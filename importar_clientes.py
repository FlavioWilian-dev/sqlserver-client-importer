import pandas as pd
import pyodbc
from datetime import datetime
from tkinter import Tk, filedialog
from tqdm import tqdm
import logging
import os

logging.basicConfig(
    filename="importacao_clientes.log",
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)


def tratar_texto(valor):
    if pd.isna(valor):
        return ''
    return str(valor).strip()


def numero_seguro(valor):

    if pd.isna(valor):
        return None

    valor = ''.join(filter(str.isdigit, str(valor)))

    if valor == "":
        return None

    return int(valor)


conn = pyodbc.connect(
    "DRIVER={SQL Server};"
    "SERVER=OG1_DEV_04\MSSQLSERVER2017;"
    "DATABASE=Veracci;"
    "UID=gestor;"
    "PWD=inform"
)

cursor = conn.cursor()

cursor.execute("""
SELECT COLUMN_NAME, CHARACTER_MAXIMUM_LENGTH
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'CADPARCEIRO'
""")

tamanho_colunas = {
    row[0].lower(): row[1]
    for row in cursor.fetchall()
    if row[1] is not None
}


cursor.execute("SELECT cpfcgc FROM CADPARCEIRO")
cpfs_existentes = {row[0] for row in cursor.fetchall()}

print("Carregando municípios...")

cursor.execute("""
SELECT A.CODIGOIBGE, UPPER(A.DESCRICAO), B.ESTADO
FROM CADMUNICIPIO A
INNER JOIN CADESTADOTRIBUTACAO B ON A.ESTADO = B.ESTADO
""")

municipios = {}
estados_validos = set()

for row in cursor.fetchall():

    codigo = row[0]
    cidade = row[1]
    uf = row[2]

    chave = f"{cidade}|{uf}"
    municipios[chave] = codigo
    estados_validos.add(uf)


Tk().withdraw()

arquivo = filedialog.askopenfilename(
    title="Selecione a planilha",
    filetypes=[("Planilhas", "*.csv *.xlsx *.xls *.ods")]
)

print("Lendo planilha...")

ext = os.path.splitext(arquivo)[1].lower()

if ext == ".csv":
    df = pd.read_csv(arquivo, encoding="latin1", sep=";")
elif ext == ".ods":
    df = pd.read_excel(arquivo, engine='odf')
else:
    df = pd.read_excel(arquivo)

print(f"{len(df)} clientes encontrados.")


cursor.execute("SELECT ISNULL(MAX(codigoparceiro),1000000) FROM CADPARCEIRO")
codigo_parceiro = int(cursor.fetchone()[0])


dados_insert = []
dados_invalidos = []

print("Preparando dados...")


for i, row in tqdm(df.iterrows(), total=len(df)):

    try:

        cpfcgc = ''.join(filter(str.isdigit, str(row.get('CPF/CNPJ',''))))
        
        if cpfcgc and len(cpfcgc) < 11 and 'E' in str(row.get('CPF/CNPJ','')).upper():
            try:
                valor_str = str(row.get('CPF/CNPJ','')).replace(',', '.')
                num = float(valor_str)
                cpfcgc = f"{int(num)}" 
            except:
                pass

        if not cpfcgc:
            continue

        if len(cpfcgc) == 11:
            tipo = 'F'
        elif len(cpfcgc) >= 11: 
            tipo = 'J' if len(cpfcgc) >= 14 else 'F'
        else:
            tipo = 'F' if len(cpfcgc) < 14 else 'J'


        cidade = tratar_texto(row.get('CIDADE','')).upper()
        uf = tratar_texto(row.get('UF','')).upper()

        if uf not in estados_validos:
            logging.warning(f"UF inválido substituído: {uf} -> PB - CPF/CNPJ: {cpfcgc}")
            uf = 'PB' 

        chave = f"{cidade}|{uf}"
        cod_ibge = municipios.get(chave)


        data = datetime.now()

        registro = {
            "codigoparceiro": codigo_parceiro + 1,
            "nivel": '9',
            "tipo": tipo,
            "clientefornecedor": 'C',
            "descricao": tratar_texto(row.get('RAZÃO','')),
            "cpfcgc": cpfcgc,
            "inscricaoestadual": '',
            "datacadastro": data,
            "estado": uf,
            "cep": '',
            "fone1": tratar_texto(row.get('TELEFONE','')),
            "fone2": tratar_texto(row.get('CELULAR','')),
            "alterarfuncionario": 'F',
            "alteraralmoxarifado": 'F',
            "alterarcentrocusto": 'F',
            "alterartipoevento": 'F',
            "alterarformapagamento": 'F',
            "alterartabelapreco": 'F',
            "nomefantasia": tratar_texto(row.get('FANTASIA','')),
            "status": 'A',
            "residenciapropria": 'F',
            "atualizacao": data,
            "codigomunicipio": cod_ibge,
            "tipolagradouro": 'RUA',
            "numerologradouro": numero_seguro(row.get('No','')),
            "codigopais": '01058',
            "crt": '3',
            "bairro": tratar_texto(row.get('BAIRRO','')),
            "endereco": tratar_texto(row.get('ENDEREÇO','')),
            "cidade": cidade
        }


        for campo in registro:

            if campo in tamanho_colunas and isinstance(registro[campo], str):

                limite = tamanho_colunas[campo]

                if len(registro[campo]) > limite:
                    registro[campo] = registro[campo][:limite]


        dados_insert.append(list(registro.values()))

        codigo_parceiro += 1
        cpfs_existentes.add(cpfcgc)

    except Exception as e:

        logging.error(f"Linha {i} erro: {e}")


insert = """
INSERT INTO CADPARCEIRO (
codigoparceiro,nivel,tipo,clientefornecedor,descricao,cpfcgc,inscricaoestadual,datacadastro,estado,cep,
fone1,fone2,alterarfuncionario,alteraralmoxarifado,alterarcentrocusto,alterartipoevento,alterarformapagamento,alterartabelapreco,
nomefantasia,status,residenciapropria,atualizacao,codigomunicipio,tipolagradouro,numerologradouro,
codigopais,crt,bairro,endereco,cidade
)
VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
"""


print("\nExecutando insert...")

cursor.fast_executemany = True
cursor.executemany(insert, dados_insert)

conn.commit()

print("\nImportação finalizada.")
print(f"{len(dados_insert)} clientes importados com sucesso.")

if dados_invalidos:
    df_invalidos = pd.DataFrame(dados_invalidos)
    nome_arquivo_invalidos = f"clientes_invalidos_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
    df_invalidos.to_csv(nome_arquivo_invalidos, index=False, sep=';', encoding='utf-8')
    print(f"\n{len(dados_invalidos)} registros inválidos salvos em: {nome_arquivo_invalidos}")
    
    resumo = df_invalidos['motivo'].value_counts()
    print("\nResumo dos registros inválidos:")
    for motivo, quantidade in resumo.items():
        print(f"  {motivo}: {quantidade}")
else:
    print("\nNenhum registro inválido encontrado.")