import os
import re
import shutil
import subprocess
from pathlib import Path

import ezdxf
import pandas as pd

# ================= CONFIGURAÇÕES DE CAMINHO =================
PATH_ODA = r"C:\Program Files\ODA\ODAFileConverter 26.12.0\ODAFileConverter.exe"
PASTA_DWG_ORIGEM = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\Projetos_DWG"
PASTA_DXF_TEMP = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\DXF_Temporario"
ARQUIVO_EXCEL_SAIDA = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\Excel Raio\Extração_Carimbos_Vale.xlsx"

DXF_VERSION = "ACAD2018"
CONVERTER_DWG_PARA_DXF = True

# ================= CAMPOS (MESMOS DO teste.py) =================
CAMPOS_ORDEM = [
    "CLASSIFICAÇÃO",
    "PROJETO",
    "N_PROJ_SE",
    "N_CONTRATO",
    #"FASE_DO_PROJETO",
    #"ÁREA_E/OU_SUBÁREA",
    #"TÍTULO_DO_DESENHO",
    #"SUBTÍTULO_1_DO_DESENHO",
    #"SUBTÍTULO_2_DO_DESENHO",
    #"ESCALA",
    "NÚMERO_DA_CONTRATADA",
    "NUMERO_VALE",
    "REVISÃO",
    "1a_REV",
    "EMIS_1",
    "DESCRIÇÃO_DA_REVISÃO_1",
    "2a_REV",
    "EMIS_2",
    "DESCRIÇÃO_DA_REVISÃO_2",
]

ALIASES = {
    "CLASSIFICAÇÃO": ["CLASSIFICAÇÃO", "CLASSIFICACAO"],
    "PROJETO": ["PROJETO", "PROJ.", "PROJ:"],

    "N_PROJ_SE": [
        "Nº DO PROJETO OU SE", "N° DO PROJETO OU SE", "NR DO PROJETO OU SE", "N DO PROJETO OU SE",
        "Nº DO PROJETO", "N° DO PROJETO", "NR DO PROJETO", "N DO PROJETO",
        "N_PROJ_SE",
    ],

    "N_CONTRATO": [
    "Nº DO CONTRATO", "N° DO CONTRATO", "NR DO CONTRATO", "N DO CONTRATO",
    "Nº CONTRATO", "N° CONTRATO", "NR CONTRATO", "N CONTRATO",
    "CONTRATO", "CONTRATO Nº", "CONTRATO N°", "CONTRATO NR",
    "N_CONTRATO",
    ],

    # ✅ Atualizado (abreviações)
    #"FASE_DO_PROJETO": [
    #    "FASE DO PROJETO", "FASE_DO_PROJETO", "FASE", "FASE.", "FASE:",
    #],

    # Mantemos aqui por texto, mas a composição final será feita por função dedicada (ÁREA + SUBÁREA)
    #"ÁREA_E/OU_SUBÁREA": [
    #    "ÁREA E/OU SUBÁREA", "AREA E/OU SUBAREA",
    #    "ÁREA", "AREA", "SUBÁREA", "SUBAREA",
    #],

    # ✅ Atualizado (abreviações)
    #"TÍTULO_DO_DESENHO": [
    #"TÍTULO DO DESENHO", "TITULO DO DESENHO",
    #"TÍTULO", "TITULO",
    #"TIT.", "TIT:", "TIT", "TÍT.", "TÍT:",],

    # ✅ Atualizado (abreviações)
    #"SUBTÍTULO_1_DO_DESENHO": [
    #    "SUBTÍTULO 1 DO DESENHO", "SUBTITULO 1 DO DESENHO", "SUBTÍTULO 1", "SUBTITULO 1",
    #    "SUB1", "SUB1.", "SUB1:", "SUBT1", "SUBT1.", "SUBT1:", "SUBTITULO1", "SUBTÍTULO1",
    #    "SUBTIT.1", "SUBTÍT.1", "SUBTIT. 1", "SUBTÍT. 1",
    #],

    # ✅ Atualizado (abreviações)
    #"SUBTÍTULO_2_DO_DESENHO": [
    #    "SUBTÍTULO 2 DO DESENHO", "SUBTITULO 2 DO DESENHO", "SUBTÍTULO 2", "SUBTITULO 2",
    #    "SUB2", "SUB2.", "SUB2:", "SUBT2", "SUBT2.", "SUBT2:", "SUBTITULO2", "SUBTÍTULO2",
    #    "SUBTIT.2", "SUBTÍT.2", "SUBTIT. 2", "SUBTÍT. 2",
    #],

    #"ESCALA": ["ESCALA", "ESC.", "ESC:"],

    "NÚMERO_DA_CONTRATADA": [
        "Nº CONTRATADA", "N° CONTRATADA", "N CONTRATADA", "Nº DA CONTRATADA", "N° DA CONTRATADA",
        "DG-PACG", "NÚMERO_DA_CONTRATADA",
    ],

    "NUMERO_VALE": [
        "Nº VALE", "N° VALE", "N VALE",
        "Nº DO DESENHO VALE", "N° DO DESENHO VALE",
        "VALE", "NUMERO_VALE",
    ],

    "REVISÃO": ["REVISÃO", "REVISAO", "REV", "REV.", "REV:"],
}

# OBS: estes aliases são usados apenas no modo "por texto".
# Para ATTRIB, a lógica principal é contagem por ocorrência.
ALIAS_EMIS = ["EMIS.", "EMIS", "EMISSÃO", "EMISSAO"]
ALIAS_DESC = ["DESCRIÇÃO", "DESCRICAO", "DESCRIÇÃO DA REVISÃO", "DESCRICAO DA REVISAO", "DESC"]


# ================= UTIL =================
def _near_value_for_key(items: list[dict], key_item: dict, campo: str, y_tol: float = 2.0) -> str:
    """Retorna um valor "vizinho" para uma chave que veio sozinha.

    Regras:
      - Prioriza texto à direita na mesma linha.
      - Se não achar, tenta texto logo abaixo (mesmo x aproximado).
      - Ignora candidatos que parecem ser outro rótulo (label).
      - Aplica validação por campo (ex.: N_CONTRATO só dígitos; N_PROJ_SE não pode ser só dígitos).
    """
    x0, y0 = key_item.get("x"), key_item.get("y")
    if x0 is None or y0 is None:
        return ""

    # 1) candidatos à direita na mesma linha
    right = []
    for it in items:
        txt = (it.get("text") or "").strip()
        if not txt or _looks_like_label(txt):
            continue
        x, y = it.get("x"), it.get("y")
        if x is None or y is None:
            continue
        if x > x0 and abs(y - y0) <= y_tol:
            right.append((x - x0, abs(y - y0), txt))

    right.sort(key=lambda t: (t[0], t[1]))
    for _, __, txt in right:
        if _valid_value_for_field(campo, txt):
            return txt.strip()

    # 2) fallback: candidatos abaixo (mesma coluna aproximada)
    below = []
    for it in items:
        txt = (it.get("text") or "").strip()
        if not txt or _looks_like_label(txt):
            continue
        x, y = it.get("x"), it.get("y")
        if x is None or y is None:
            continue
        if y < y0 and abs(x - x0) <= 8.0:
            below.append((y0 - y, abs(x - x0), txt))

    below.sort(key=lambda t: (t[0], t[1]))
    for _, __, txt in below:
        if _valid_value_for_field(campo, txt):
            return txt.strip()

    return ""

def normalize(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip().upper()

# --- Heurísticas para evitar "troca" de campos (ex.: N_CONTRATO cair em N_PROJ_SE) ---
_ALL_ALIAS_PREFIXES_NORM = sorted(
    {normalize(a) for lst in ALIASES.values() for a in lst},
    key=len,
    reverse=True,
)

def _looks_like_label(txt: str) -> bool:
    nt = normalize(txt)
    return any(nt.startswith(p) for p in _ALL_ALIAS_PREFIXES_NORM)

def _valid_value_for_field(campo: str, v: str) -> bool:
    v = (v or "").strip()
    if not v:
        return False
    # N_CONTRATO: somente dígitos (>=6). Limpa separadores antes de validar.
    if campo == "N_CONTRATO":
        import re
        return bool(re.fullmatch(r"\d{6,}", re.sub(r"\D", "", v)))
    # N_PROJ_SE: aceita alfanumérico, separadores (24-0068), ou só dígitos longos (>=6).
    if campo == "N_PROJ_SE":
        import re
        v_norm = normalize(v)
        if re.search(r"[A-Z]", v_norm) and re.search(r"\d", v_norm):
            return True
        if re.search(r"[-./]", v) and re.search(r"\d", v):
            return True
        if re.fullmatch(r"\d{6,}", re.sub(r"\D", "", v)):
            return True
        return False
    return True
def clean_mtext(s: str) -> str:
    if not s:
        return ""
    s = s.replace(r"\P", "\n")
    s = re.sub(r"{\\.*?;|}", "", s)            # remove grupos {...}
    s = re.sub(r"\\[A-Za-z0-9]+", "", s)       # remove comandos \H \W etc (básico)
    s = s.replace("\\~", " ")
    return s.strip()

def pick_value_after_key(full_text: str, key: str) -> str:
    """
    Extrai valor após a chave, com separadores comuns.
    Ex: 'Nº DO CONTRATO 5500081543' -> '5500081543'
    """
    up = normalize(full_text)
    ku = normalize(key)
    m = re.search(re.escape(ku) + r"[\s:=-]*([A-Z0-9\.\-/]+.*)$", up)
    return m.group(1).strip() if m else ""


# ================= EXTRAÇÃO (ATTRIB + TEXT + MTEXT, TODOS OS LAYOUTS) =================
def extract_all_texts(dxf_path: str) -> list[dict]:
    try:
        doc = ezdxf.readfile(dxf_path)
    except Exception as e:
        print(f"Erro ao ler DXF {dxf_path}: {e}")
        return []

    out = []
    for layout in doc.layouts:
        for entity in layout:
            dxft = entity.dxftype()

            if dxft == "INSERT":
                for attr in getattr(entity, "attribs", []):
                    tag = (attr.dxf.tag or "").strip().upper()
                    text = (attr.dxf.text or "").strip()
                    ins = getattr(attr.dxf, "insert", None)
                    x, y = (float(ins.x), float(ins.y)) if ins else (None, None)
                    out.append({"tag": tag, "text": text, "x": x, "y": y, "kind": "ATTRIB"})

            elif dxft == "TEXT":
                text = (entity.dxf.text or "").strip()
                ins = getattr(entity.dxf, "insert", None)
                x, y = (float(ins.x), float(ins.y)) if ins else (None, None)
                out.append({"tag": "TEXT_ENTITY", "text": text, "x": x, "y": y, "kind": "TEXT"})

            elif dxft == "MTEXT":
                text = clean_mtext(getattr(entity, "text", "") or "")
                text = re.sub(
                    r"\\P|\\f[^;]*;|\\H[^;]*;|\\S[^;]*;|\\Q[^;]*;|\\W[^;]*;|\\A[^;]*;|\\L|\\l|\\O|\\o|{|}|\\~",
                    " ",
                    text,
                ).strip()
                ins = getattr(entity.dxf, "insert", None)
                x, y = (float(ins.x), float(ins.y)) if ins else (None, None)
                out.append({"tag": "TEXT_ENTITY", "text": text, "x": x, "y": y, "kind": "MTEXT"})

    return out

# ================= PREENCHIMENTO (TAG + TEXTO “CHAVE VALOR”) =================
def fill_by_alias_tags(items: list[dict], carimbo: dict):
    """
    Preenche por TAG (quando o carimbo vem em ATTRIB e a tag é igual ao alias).
    Ex: tag == 'PROJETO' -> valor direto.
    """
    for item in items:
        tag = normalize(item.get("tag") or "")
        val = (item.get("text") or "").strip()
        if not val:
            continue

        for campo, aliases in ALIASES.items():
            for a in aliases:
                if tag == normalize(a):
                    if not carimbo.get(campo):
                        carimbo[campo] = val

def fill_by_key_value_text(items: list[dict], carimbo: dict):
    """
    Preenche por texto “chave + valor” (bom para TEXT/MTEXT).

    - Caso a chave esteja no texto junto com o valor:
        'Nº DO CONTRATO: 5500...' -> extrai 5500...
    - Caso a chave venha sozinha em um objeto e o valor esteja em outro (muito comum em carimbos),
      aplica um fallback espacial: pega o texto mais próximo à direita (mesma linha) ou abaixo.
    """
    # mantém somente itens com texto (e preserva x/y para fallback)
    texts = [it for it in items if (it.get("text") or "").strip()]

    for campo in [
        "CLASSIFICAÇÃO",
        "PROJETO",
        "N_PROJ_SE",
        "N_CONTRATO",
        "FASE_DO_PROJETO",
        "ÁREA_E/OU_SUBÁREA",
        "TÍTULO_DO_DESENHO",
        "SUBTÍTULO_1_DO_DESENHO",
        "SUBTÍTULO_2_DO_DESENHO",
        "ESCALA",
        "NÚMERO_DA_CONTRATADA",
        "NUMERO_VALE",
        "REVISÃO",
    ]:
        if carimbo.get(campo):
            continue

        aliases = sorted(ALIASES.get(campo, []), key=lambda x: len(normalize(x)), reverse=True)

        for k in aliases:
            ku = normalize(k)

            for it in texts:
                t = (it.get("text") or "").strip()
                if not t:
                    continue

                # chave no início do texto
                if ku in normalize(t):
                    v = pick_value_after_key(t, k)

                    # valida valor extraído do próprio texto
                    if v and not _valid_value_for_field(campo, v):
                        v = ""

                    # ✅ fallback: chave isolada (sem valor no mesmo texto)
                    if not v:
                        v = _near_value_for_key(texts, it, campo=campo, y_tol=2.0)

                    if v:
                        carimbo[campo] = v
                        break

            if carimbo.get(campo):
                break




# ================= ÁREA/SUBÁREA (CORREÇÃO) =================
def processar_area_subarea_por_tag(items: list[dict], carimbo: dict):
    """
    Corrige casos em que o carimbo tem ÁREA e SUBÁREA em ATTRIBs separados.
    Monta o campo ÁREA_E/OU_SUBÁREA no formato: 'ÁREA: X | SUBÁREA: Y'
    """
    area = ""
    sub = ""

    for item in items:
        tag = (item.get("tag") or "").strip().upper()
        val = (item.get("text") or "").strip()
        if not val:
            continue

        # pega separado (muito comum em carimbo VALE)
        if tag in ("ÁREA", "AREA", "ÁREA:", "AREA:"):
            area = val
        elif tag in ("SUBÁREA", "SUBAREA", "SUBÁREA:", "SUBAREA:"):
            sub = val

    # Se encontrou algo separado, compõe (e sobrescreve o genérico)
    if area or sub:
        if area and sub:
            carimbo["ÁREA_E/OU_SUBÁREA"] = f"ÁREA: {area} | SUBÁREA: {sub}"
        elif area:
            carimbo["ÁREA_E/OU_SUBÁREA"] = f"ÁREA: {area}"
        else:
            carimbo["ÁREA_E/OU_SUBÁREA"] = f"SUBÁREA: {sub}"


# ================= REVISÕES (CORRIGIDO: SEQUÊNCIA REAL DO CARIMBO) =================
def processar_revisoes_dinamicas_por_tag(items: list[dict], carimbo: dict):
    """
    Este é o ponto que corrige seu caso do print:
      1A_REV / EMIS. / DESCRIÇÃO_DA_REVISÃO / ... / 2A_REV / EMIS. / DESCRIÇÃO_DA_REVISÃO / ...

    Como EMIS. e DESCRIÇÃO_DA_REVISÃO não possuem índice na TAG,
    a única forma robusta é contar ocorrências (1ª = _1, 2ª = _2).
    """
    contador_emis = 0
    contador_desc = 0

    for item in items:
        tag = (item.get("tag") or "").strip().upper()
        val = (item.get("text") or "").strip()
        if not val:
            continue

        # 1) 1A_REV / 2A_REV / 3A_REV...
        m_rev = re.search(r"(\d+)\s*[Aª]?\s*_?\s*REV", tag)
        if m_rev:
            key = f"{m_rev.group(1)}a_REV"
            if key in carimbo and not carimbo[key]:
                carimbo[key] = val
            continue

        # 2) EMIS / EMIS. / EMISSÃO...
        if tag.startswith("EMIS"):
            contador_emis += 1
            key = f"EMIS_{contador_emis}"
            if key in carimbo and not carimbo[key]:
                carimbo[key] = val
            continue

        # 3) DESCRIÇÃO_DA_REVISÃO / DESCRI...
        if "DESCRI" in tag:
            contador_desc += 1
            key = f"DESCRIÇÃO_DA_REVISÃO_{contador_desc}"
            if key in carimbo and not carimbo[key]:
                carimbo[key] = val
            continue

        # 4) DATA — (se quiser salvar depois, dá pra criar DATA_1/DATA_2)
        # if tag == "DATA": ...


def processar_revisoes_por_sequencia_texto(items: list[dict], carimbo: dict):
    """
    Complemento: caso a revisão venha em TEXT/MTEXT (chave + valor),
    tenta pegar:
      - "1a REV: A" / "2a REV: 0"
      - "EMIS.: 23/08/25" (ou similar) -> EMIS_1/EMIS_2 por ocorrência
      - "DESCRIÇÃO: ..." -> DESCRIÇÃO_DA_REVISÃO_1/2 por ocorrência
    """
    texts = [(it.get("text") or "").strip() for it in items if (it.get("text") or "").strip()]

    # REV por texto
    if not carimbo.get("1a_REV"):
        for t in texts:
            m = re.search(r"(1\s*[ªAa]?\s*REV)[\s:=-]*(.+)$", normalize(t))
            if m:
                carimbo["1a_REV"] = m.group(2).strip()
                break

    if not carimbo.get("2a_REV"):
        for t in texts:
            m = re.search(r"(2\s*[ªAa]?\s*REV)[\s:=-]*(.+)$", normalize(t))
            if m:
                carimbo["2a_REV"] = m.group(2).strip()
                break

    # EMIS e DESCRIÇÃO por ocorrência
    emis_vals = []
    desc_vals = []

    for t in texts:
        up = normalize(t)

        if any(normalize(a) in up for a in ALIAS_EMIS):
            v = ""
            for a in ALIAS_EMIS:
                if normalize(a) in up:
                    v = pick_value_after_key(t, a)
                    if v:
                        break
            if v:
                emis_vals.append(v)

        if any(normalize(a) in up for a in ALIAS_DESC):
            v = ""
            for a in ALIAS_DESC:
                if normalize(a) in up:
                    v = pick_value_after_key(t, a)
                    if v:
                        break
            if v:
                desc_vals.append(v)

    if emis_vals and not carimbo.get("EMIS_1"):
        carimbo["EMIS_1"] = emis_vals[0]
    if len(emis_vals) > 1 and not carimbo.get("EMIS_2"):
        carimbo["EMIS_2"] = emis_vals[1]

    if desc_vals and not carimbo.get("DESCRIÇÃO_DA_REVISÃO_1"):
        carimbo["DESCRIÇÃO_DA_REVISÃO_1"] = desc_vals[0]
    if len(desc_vals) > 1 and not carimbo.get("DESCRIÇÃO_DA_REVISÃO_2"):
        carimbo["DESCRIÇÃO_DA_REVISÃO_2"] = desc_vals[1]




import re as _re_autofill

def autopreencher_contrato_a_partir_de_proj_se(carimbo: dict, min_digitos: int = 6):
    """Se N_CONTRATO estiver vazio e N_PROJ_SE for numérico, copia N_PROJ_SE -> N_CONTRATO."""
    n_contrato = (carimbo.get("N_CONTRATO") or "").strip()
    n_proj = (carimbo.get("N_PROJ_SE") or "").strip()
    if n_contrato or not n_proj:
        return
    so_digitos = _re_autofill.sub(r"\D", "", n_proj)
    if len(so_digitos) >= min_digitos:
        carimbo["N_CONTRATO"] = so_digitos

def extrair_carimbo_de_um_dxf(dxf_path: str) -> dict | None:
    items = extract_all_texts(dxf_path)
    if not items:
        return None

    carimbo = {c: "" for c in CAMPOS_ORDEM}
    carimbo["Nome_Arquivo"] = os.path.basename(dxf_path).replace(".dxf", ".dwg")

    # 1) Preenche por TAG (ATTRIB)
    fill_by_alias_tags(items, carimbo)

    # 2) Preenche por texto chave+valor (TEXT/MTEXT)
    fill_by_key_value_text(items, carimbo)

    # ✅ Correção: compõe Área/Subárea quando vier separado em ATTRIB
    processar_area_subarea_por_tag(items, carimbo)

    # 3) Revisões: primeiro por TAG (seu caso do print), depois por texto (fallback)
    processar_revisoes_dinamicas_por_tag(items, carimbo)
    processar_revisoes_por_sequencia_texto(items, carimbo)

    # valida mínimo
    if carimbo["NUMERO_VALE"] or carimbo["PROJETO"] or carimbo["REVISÃO"]:
        return carimbo

    return None


# ================= FUNÇÕES DE AMBIENTE =================
def preparar_pastas():
    if os.path.exists(PASTA_DXF_TEMP):
        shutil.rmtree(PASTA_DXF_TEMP)
    os.makedirs(PASTA_DXF_TEMP, exist_ok=True)

def converter_arquivos():
    if not os.path.exists(PATH_ODA):
        raise FileNotFoundError(f"[ERRO] ODA Converter não localizado em: {PATH_ODA}")

    print("---> Convertendo DWG para DXF via ODA...")
    comando = [PATH_ODA, PASTA_DWG_ORIGEM, PASTA_DXF_TEMP, DXF_VERSION, "DXF", "0", "1"]
    subprocess.run(comando, check=True, shell=True)

def extrair_dados_completos():
    resultados = []
    if not os.path.exists(PASTA_DXF_TEMP):
        return resultados

    arquivos = [f for f in os.listdir(PASTA_DXF_TEMP) if f.lower().endswith(".dxf")]
    for arq in arquivos:
        caminho = os.path.join(PASTA_DXF_TEMP, arq)
        carimbo = extrair_carimbo_de_um_dxf(caminho)
        if carimbo:
            resultados.append(carimbo)

    return resultados

def salvar_excel(dados: list[dict]):
    if not dados:
        print("\n[AVISO] Nenhum dado extraído dos desenhos.")
        return

    df = pd.DataFrame(dados)

    cols = ["Nome_Arquivo"] + [c for c in CAMPOS_ORDEM if c in df.columns]
    df = df[cols].drop_duplicates(subset=["Nome_Arquivo"])

    try:
        Path(os.path.dirname(ARQUIVO_EXCEL_SAIDA)).mkdir(parents=True, exist_ok=True)
        df.to_excel(ARQUIVO_EXCEL_SAIDA, index=False)
        print(f"\n---> SUCESSO! Tabela gerada: {ARQUIVO_EXCEL_SAIDA}")
    except PermissionError:
        print("\n[ERRO] O arquivo Excel está aberto! Feche-o e execute o script novamente.")


if __name__ == "__main__":
    preparar_pastas()
    if CONVERTER_DWG_PARA_DXF:
        converter_arquivos()
    dados = extrair_dados_completos()
    salvar_excel(dados)