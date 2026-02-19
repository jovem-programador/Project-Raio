import re
import os
import subprocess
from pathlib import Path
import ezdxf
import pandas as pd

# =========================
# CONFIG - CONVERSÃO DWG -> DXF (ODA)
# =========================
CONVERTER_DWG_PARA_DXF = True

ODA_EXE = r"C:\Program Files\ODA\ODAFileConverter 26.12.0\ODAFileConverter.exe"  # <-- AJUSTE
PASTA_DWG = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\Projetos_DWG"  # <-- AJUSTE: pasta onde estão os .dwg
PASTA_DXF = r"C:\Users\anderson.marley\Documents\Projeta\5 - Projeto 'O RAIO'\DXF_Temporario"  # pasta onde ficam/serão gerados os .dxf (pode ser ".\DXF")
DXF_VERSION = "ACAD2018"  # "ACAD2013" também costuma ser ok

# =========================
# CONFIG - SAÍDA
# =========================
SAIDA_XLSX = "extracao_carimbo.xlsx"
SAIDA_TXT = "carimbo_formatado.txt"

# =========================
# CAMPOS FINAIS (somente os que você pediu)
# =========================
CAMPOS = [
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

# =========================
# ALIASES (títulos como aparecem no carimbo)
# Ajuste aqui se no seu desenho aparecer escrito diferente.
# =========================
ALIASES = {
    "CLASSIFICAÇÃO": ["CLASSIFICAÇÃO", "CLASSIFICACAO"],
    "PROJETO": ["PROJETO"],
    "N_PROJ_SE": [
        "Nº DO PROJETO OU SE", "N° DO PROJETO OU SE", "NR DO PROJETO OU SE", "N DO PROJETO OU SE",
        "Nº DO PROJETO", "N° DO PROJETO", "NR DO PROJETO", "N DO PROJETO",
    ],
    "N_CONTRATO": ["Nº DO CONTRATO", "N° DO CONTRATO", "NR DO CONTRATO", "N DO CONTRATO"],
    "FASE_DO_PROJETO": ["FASE DO PROJETO", "FASE"],
    "ÁREA_E/OU_SUBÁREA": ["ÁREA E/OU SUBÁREA", "AREA E/OU SUBAREA", "ÁREA", "AREA", "SUBÁREA", "SUBAREA"],
    "TÍTULO_DO_DESENHO": ["TÍTULO DO DESENHO", "TITULO DO DESENHO", "TÍTULO", "TITULO"],
    "SUBTÍTULO_1_DO_DESENHO": ["SUBTÍTULO 1 DO DESENHO", "SUBTITULO 1 DO DESENHO", "SUBTÍTULO 1", "SUBTITULO 1"],
    "SUBTÍTULO_2_DO_DESENHO": ["SUBTÍTULO 2 DO DESENHO", "SUBTITULO 2 DO DESENHO", "SUBTÍTULO 2", "SUBTITULO 2"],
    "ESCALA": ["ESCALA"],
    "NÚMERO_DA_CONTRATADA": ["Nº CONTRATADA", "N° CONTRATADA", "N CONTRATADA", "Nº DA CONTRATADA", "N° DA CONTRATADA"],
    "NUMERO_VALE": ["Nº VALE", "N° VALE", "N VALE", "Nº DO DESENHO VALE", "N° DO DESENHO VALE", "VALE"],
    "REVISÃO": ["REVISÃO", "REVISAO", "REV"],
    "1a_REV": ["1a REV", "1ª REV", "1A REV", "1ªREVISÃO", "1A REVISÃO", "1A REVISAO"],
    "2a_REV": ["2a REV", "2ª REV", "2A REV", "2ªREVISÃO", "2A REVISÃO", "2A REVISAO"],
}

# também vamos procurar por emis/descrição:
ALIAS_EMIS = ["EMIS.", "EMIS", "EMISSÃO", "EMISSAO"]
ALIAS_DESC = ["DESCRIÇÃO", "DESCRICAO", "DESCRIÇÃO DA REVISÃO", "DESCRICAO DA REVISAO"]


# =========================
# UTIL
# =========================
def clean_mtext(s: str) -> str:
    if not s:
        return ""
    s = s.replace(r"\P", "\n")
    s = re.sub(r"{\\.*?;|}", "", s)
    s = re.sub(r"\\[A-Za-z0-9]+", "", s)
    return s.strip()

def normalize(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip().upper()

def pick_value_after_key(full_text: str, key: str) -> str:
    """
    Extrai valor após a chave, com separadores comuns.
    Ex: 'Nº DO CONTRATO 5500081543' -> '5500081543'
    """
    up = normalize(full_text)
    ku = normalize(key)
    m = re.search(re.escape(ku) + r"[\s:=-]*([A-Z0-9\.\-/]+.*)$", up)
    return m.group(1).strip() if m else ""

def init_carimbo(arquivo: str) -> dict:
    d = {c: "" for c in CAMPOS}
    d["ARQUIVO"] = arquivo
    return d


# =========================
# CONVERSÃO DWG -> DXF (ODA)
# =========================
def converter_dwg_para_dxf_em_lote():
    Path(PASTA_DXF).mkdir(parents=True, exist_ok=True)

    if not os.path.exists(ODA_EXE):
        raise FileNotFoundError(f"ODAFileConverter.exe não encontrado em: {ODA_EXE}")

    cmd = [
        ODA_EXE,
        PASTA_DWG,
        PASTA_DXF,
        DXF_VERSION,
        "DXF",
        "1",   # recurse: 1 sim
        "1",   # audit: 1 sim
        "*.dwg"
    ]

    print("Convertendo DWG -> DXF (ODA) ...")
    result = subprocess.run(cmd, capture_output=True, text=True)

    if result.returncode != 0:
        print("STDOUT:\n", result.stdout)
        print("STDERR:\n", result.stderr)
        raise RuntimeError("Falha ao converter DWG para DXF via ODA.")

    print("Conversão concluída.")


# =========================
# EXTRAÇÃO DXF
# =========================
def extract_raw_from_dxf(path_dxf: str) -> pd.DataFrame:
    doc = ezdxf.readfile(path_dxf)
    msp = doc.modelspace()

    rows = []

    # 1) INSERT + ATTRIB
    for e in msp.query("INSERT"):
        block_name = e.dxf.name
        ins_pt = getattr(e.dxf, "insert", None)

        # compatível com versões do ezdxf
        has_attr = getattr(e, "has_attribs", None)
        if has_attr is None:
            has_attr = getattr(e, "has_attrib", False)

        if has_attr:
            for a in getattr(e, "attribs", []):
                rows.append({
                    "arquivo": os.path.basename(path_dxf),
                    "type": "ATTRIB",
                    "block": block_name,
                    "tag": a.dxf.tag,
                    "text": a.dxf.text,
                    "layer": a.dxf.layer,
                    "x": ins_pt.x if ins_pt else None,
                    "y": ins_pt.y if ins_pt else None,
                })

    # 2) TEXT
    for e in msp.query("TEXT"):
        rows.append({
            "arquivo": os.path.basename(path_dxf),
            "type": "TEXT",
            "block": "",
            "tag": "",
            "text": e.dxf.text,
            "layer": e.dxf.layer,
            "x": e.dxf.insert.x,
            "y": e.dxf.insert.y,
        })

    # 3) MTEXT
    for e in msp.query("MTEXT"):
        rows.append({
            "arquivo": os.path.basename(path_dxf),
            "type": "MTEXT",
            "block": "",
            "tag": "",
            "text": clean_mtext(e.text),
            "layer": e.dxf.layer,
            "x": e.dxf.insert.x,
            "y": e.dxf.insert.y,
        })

    return pd.DataFrame(rows)

def fill_field_from_texts(texts: list[str], campo: str, keys: list[str]) -> str:
    # pega o primeiro match que tiver valor após a chave
    for k in keys:
        ku = normalize(k)
        for t in texts:
            if ku in normalize(t):
                v = pick_value_after_key(t, k)
                if v:
                    return v
    return ""

def extract_revisions_sequence(texts: list[str], carimbo: dict):
    """
    Preenche EMIS_1/DESC_1 e EMIS_2/DESC_2 por sequência (na ordem que aparece).
    Também tenta capturar 1a_REV/2a_REV se houver texto explícito.
    """
    # 1a/2a rev (se existir em texto)
    if not carimbo["1a_REV"]:
        carimbo["1a_REV"] = fill_field_from_texts(texts, "1a_REV", ALIASES.get("1a_REV", []))
    if not carimbo["2a_REV"]:
        carimbo["2a_REV"] = fill_field_from_texts(texts, "2a_REV", ALIASES.get("2a_REV", []))

    emis_vals = []
    desc_vals = []

    for t in texts:
        up = normalize(t)

        # EMIS
        if any(normalize(a) in up for a in ALIAS_EMIS):
            v = ""
            for a in ALIAS_EMIS:
                if normalize(a) in up:
                    v = pick_value_after_key(t, a)
                    if v:
                        break
            if v:
                emis_vals.append(v)

        # DESCRIÇÃO
        if any(normalize(a) in up for a in ALIAS_DESC):
            v = ""
            for a in ALIAS_DESC:
                if normalize(a) in up:
                    v = pick_value_after_key(t, a)
                    if v:
                        break
            if v:
                desc_vals.append(v)

    # sequencial por arquivo (como você pediu)
    if emis_vals:
        carimbo["EMIS_1"] = emis_vals[0]
        if len(emis_vals) > 1:
            carimbo["EMIS_2"] = emis_vals[1]
    if desc_vals:
        carimbo["DESCRIÇÃO_DA_REVISÃO_1"] = desc_vals[0]
        if len(desc_vals) > 1:
            carimbo["DESCRIÇÃO_DA_REVISÃO_2"] = desc_vals[1]

def build_carimbo_final(df_raw: pd.DataFrame, arquivo: str) -> dict:
    carimbo = init_carimbo(arquivo)

    if df_raw.empty:
        return carimbo

    # Usar todos os textos (ATTRIB + TEXT + MTEXT) para maximizar chance
    texts = df_raw["text"].dropna().astype(str).tolist()

    # Preencher campos principais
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
        keys = ALIASES.get(campo, [])
        carimbo[campo] = fill_field_from_texts(texts, campo, keys)

    # Revisões / emissões / descrições por sequência
    extract_revisions_sequence(texts, carimbo)

    return carimbo


def main():
    # 1) Converter DWG->DXF (opcional)
    if CONVERTER_DWG_PARA_DXF:
        converter_dwg_para_dxf_em_lote()

    # 2) Ler DXFs
    dxfs = [p for p in Path(PASTA_DXF).rglob("*.dxf")]
    if not dxfs:
        print("Nenhum .DXF encontrado na pasta.")
        return

    all_raw = []
    carimbos = []

    for path in dxfs:
        df_raw = extract_raw_from_dxf(str(path))
        all_raw.append(df_raw)

        carimbo = build_carimbo_final(df_raw, arquivo=path.name)
        carimbos.append(carimbo)

    df_raw_all = pd.concat(all_raw, ignore_index=True) if all_raw else pd.DataFrame()
    df_final = pd.DataFrame(carimbos)

    # 3) Exportar Excel (RAW + FINAL)
    with pd.ExcelWriter(SAIDA_XLSX, engine="openpyxl") as writer:
        df_raw_all.to_excel(writer, index=False, sheet_name="RAW_ENTIDADES")
        df_final.to_excel(writer, index=False, sheet_name="CARIMBO_FINAL")

    # 4) Exportar TXT (somente campos finais)
    with open(SAIDA_TXT, "w", encoding="utf-8") as f:
        for _, r in df_final.iterrows():
            f.write(f"\n=== {r['ARQUIVO']} ===\n")
            for c in CAMPOS:
                f.write(f"{c}: {r.get(c, '')}\n")

    print(f"OK! Gerados: {SAIDA_XLSX} e {SAIDA_TXT}")


if __name__ == "__main__":
    main()
