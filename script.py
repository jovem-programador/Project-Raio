import os
import subprocess
import pandas as pd
import ezdxf
import shutil

# ================= CONFIGURAÇÕES DE CAMINHO =================
PATH_ODA = r"C:\Program Files\ODA\ODAFileConverter 26.12.0\ODAFileConverter.exe"
PASTA_DWG_ORIGEM = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\Projetos_DWG"
PASTA_DXF_TEMP = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\DXF_Temporario"
ARQUIVO_EXCEL_SAIDA = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\Excel Raio\Extração_Carimbos_Vale.xlsx"

# MAPEAMENTO DOS CAMPOS SOLICITADOS (Tag do CAD -> Nome no Excel)
MAPEAMENTO_FINAL = {
    'NUMERO_VALE': 'Nº VALE',
    'NÚMERO_DA_CONTRATADA': 'Nº CONTRATADA',
    'ESCALA': 'ESCALA',
    'REVISÃO': 'REV',
    'DATA': 'DATA',
    'TÍTULO_DO_DESENHO': 'PROJETO',
    'SUBTÍTULO_1_DO_DESENHO': 'TÍTULO 1',
    'SUBTÍTULO_2_DO_DESENHO': 'TÍTULO 2'
}

# Define a ordem exata das colunas principais no Excel
ORDEM_COLUNAS = ['Nome_Arquivo', 'Nº VALE', 'Nº CONTRATADA', 'ESCALA', 'REV', 'DATA']


# ============================================================

def preparar_pastas():
    if os.path.exists(PASTA_DXF_TEMP):
        shutil.rmtree(PASTA_DXF_TEMP)
    os.makedirs(PASTA_DXF_TEMP)


def converter_arquivos():
    if not os.path.exists(PATH_ODA):
        raise FileNotFoundError(f"ODA não encontrado em: {PATH_ODA}")
    print("---> Iniciando conversão DWG para DXF...")
    comando = [PATH_ODA, PASTA_DWG_ORIGEM, PASTA_DXF_TEMP, "ACAD2018", "DXF", "0", "1"]
    subprocess.run(comando, check=True, shell=True)


def extrair_dados():
    resultados = []
    arquivos = [f for f in os.listdir(PASTA_DXF_TEMP) if f.lower().endswith('.dxf')]

    for nome_arq in arquivos:
        caminho = os.path.join(PASTA_DXF_TEMP, nome_arq)
        try:
            doc = ezdxf.readfile(caminho)
            # Varre todos os layouts (Paper Space) e o Model Space
            for layout in doc.layouts:
                for bloco in layout.query('INSERT'):
                    if bloco.attribs:
                        dados = {"NOME_ARQUIVO": nome_arq.replace('.dxf', '.dwg')}
                        for attr in bloco.attribs:
                            # Normaliza as tags para maiúsculo
                            tag = attr.dxf.tag.upper()
                            valor = attr.dxf.text.strip()
                            dados[tag] = valor

                        # Filtro para garantir que estamos pegando o bloco do carimbo
                        if len(dados) > 8:
                            resultados.append(dados)
        except Exception as e:
            print(f"Erro ao processar {nome_arq}: {e}")
    return resultados


def salvar_tabela(dados):
    if not dados:
        print("[ERRO] Nenhum dado extraído dos blocos.")
        return

    df = pd.DataFrame(dados)

    # Padroniza as colunas do DataFrame para maiúsculo
    df.columns = [c.upper() for c in df.columns]

    # Prepara o mapeamento em maiúsculo para bater com o DataFrame
    map_upper = {k.upper(): v for k, v in MAPEAMENTO_FINAL.items()}

    # Renomeia as colunas conforme solicitado
    df = df.rename(columns=map_upper)
    df = df.rename(columns={'NOME_ARQUIVO': 'Nome_Arquivo'})

    # Organiza a ordem das colunas
    existentes = [c for c in ORDEM_COLUNAS if c in df.columns]
    outras = [c for c in df.columns if c not in ORDEM_COLUNAS]
    df = df[existentes + outras]

    # Remove duplicatas (um registro por arquivo)
    df = df.drop_duplicates(subset=['Nome_Arquivo'], keep='first')

    # Salva no caminho especificado
    df.to_excel(ARQUIVO_EXCEL_SAIDA, index=False)
    print(f"\n---> Planilha gerada com sucesso: {ARQUIVO_EXCEL_SAIDA}")


if __name__ == "__main__":
    preparar_pastas()
    converter_arquivos()
    lista_dados = extrair_dados()
    salvar_tabela(lista_dados)