import re
import os
import subprocess
from pathlib import Path

import ezdxf
import pandas as pd

# ============================================================
# CONFIG
# ============================================================
CONVERTER_DWG_PARA_DXF = True

# Ajuste o caminho do ODAFileConverter.exe
ODA_EXE = r"C:\Program Files\ODA\ODAFileConverter 26.12.0\ODAFileConverter.exe"

# Pasta base = mesma pasta onde está este .py
PASTA_BASE = Path(__file__).parent.resolve()

# ODA (na sua versão) exige output diferente do input.
# Então a saída vai para uma subpasta temporária dentro da mesma pasta.
PASTA_DXF_TEMP = PASTA_BASE / "_DXF_TEMP"

DXF_VERSION = "ACAD2018"  # "ACAD2013" também costuma funcionar

# Saídas (na pasta base)
SAIDA_XLSX = str(PASTA_BASE / "extracao_carimbo.xlsx")
SAIDA_TXT = str(PASTA_BASE / "carimbo_formatado.txt")

# ============================================================
# CAMPOS FINAIS (somente os que você pediu)
# ============================================================
CAMPOS = [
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
    "1a_REV",
    "EMIS_1",
    "DESCRIÇÃO_DA_REVISÃO_1",
    "2a_REV",
    "EMIS_2",
    "DESCRIÇÃO_DA_REVISÃO_2",
    "RODAPE_CARIMBO",
]

# ============================================================
# ALIASES (rótulos como aparecem no carimbo)
# Ajuste se necessário.
# ============================================================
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
    "NUMERO_VALE": ["Nº VALE", "N° VALE", "N VALE", "Nº DO DESENHO VALE", "N° DO DESENHO VALE"],
    "REVISÃO": ["REVISÃO", "REVISAO", "REV"],
    "1a_REV": ["1a REV", "1ª REV", "1A REV", "1ªREVISÃO", "1A REVISÃO", "1A REVISAO"],
    "2a_REV": ["2a REV", "2ª REV", "2A REV", "2ªREVISÃO", "2A REVISÃO", "2A REVISAO"],
    "RODAPE_CARIMBO": ["PR-"],
}

ALIAS_EMIS = ["EMIS.", "EMIS", "EMISSÃO", "EMISSAO"]
ALIAS_DESC = ["DESCRIÇÃO", "DESCRICAO", "DESCRIÇÃO DA REVISÃO", "DESCRICAO DA REVISAO"]

# ============================================================
# UTIL
# ============================================================
VALUE_PATTERNS = {
    "RODAPE_CARIMBO": [
        r"\bPR[-\s]*E[-\s]*\d{3}\b.*\bANEXO\b.*\([A-Z]\d\)",  # PR-E-022 ANEXO B (A1)
        r"\bPR[-\s]*E[-\s]*\d{3}\b",                          # fallback: só PR-E-### se não tiver resto
    ],
}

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

# ============================================================
# CONVERSÃO DWG -> DXF (ODA) - saída em subpasta (ODA exige)
# ============================================================
def converter_dwg_para_dxf_mesma_pasta():
    """
    Converte todos os .dwg da pasta do script (PASTA_BASE)
    e gera .dxf em uma subpasta (_DXF_TEMP) porque o ODA
    exige output diferente do input.
    """
    if not os.path.exists(ODA_EXE):
        raise FileNotFoundError(f"ODAFileConverter.exe não encontrado em: {ODA_EXE}")

    dwgs = list(PASTA_BASE.glob("*.dwg")) + list(PASTA_BASE.glob("*.DWG"))
    if not dwgs:
        print("Nenhum .DWG encontrado na pasta base.")
        return []

    PASTA_DXF_TEMP.mkdir(parents=True, exist_ok=True)

    print(f"Convertendo {len(dwgs)} DWG -> DXF (ODA) na mesma pasta (saída em _DXF_TEMP): {PASTA_BASE}")

    cmd = [
        ODA_EXE,
        str(PASTA_BASE),
        str(PASTA_DXF_TEMP),
        DXF_VERSION,
        "DXF",
        "0",  # recurse folders (0 = não)
        "1",  # audit (1 = sim)
    ]

    result = subprocess.run(cmd, capture_output=True, text=True)

    if result.returncode != 0:
        print("STDOUT:\n", result.stdout)
        print("STDERR:\n", result.stderr)
        raise RuntimeError("Falha ao converter DWG para DXF via ODA.")

    dxfs = list(PASTA_DXF_TEMP.glob("*.dxf")) + list(PASTA_DXF_TEMP.glob("*.DXF"))
    if not dxfs:
        raise RuntimeError(
            "ODA executou, mas nenhum DXF foi gerado.\n"
            f"Verifique se os DWGs são válidos e se há permissão de escrita em:\n{PASTA_DXF_TEMP}"
        )

    print(f"Conversão concluída. DXFs gerados: {len(dxfs)}")
    return dxfs

# ============================================================
# EXTRAÇÃO DXF (RAW)
# ============================================================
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

# ============================================================
# REGRAS DE CAPTURA
# ============================================================
def fill_field_from_texts(texts: list[str], keys: list[str]) -> str:
    """
    Pega o primeiro match que tiver valor após a chave na mesma string.
    """
    for k in keys:
        ku = normalize(k)
        for t in texts:
            if ku in normalize(t):
                v = pick_value_after_key(t, k)
                if v:
                    return v
    return ""

def get_value_below_label(df_raw: pd.DataFrame, label_aliases: list[str],
                          y_tol: float = 300.0, x_tol: float = 400.0) -> str:
    """
    Encontra um rótulo (ex.: 'PROJETO') e retorna o texto mais próximo ABAIXO dele.
    Ideal quando o valor está em outra linha (como no seu carimbo).
    """
    if df_raw.empty:
        return ""

    df = df_raw[df_raw["text"].notna()].copy()
    df = df[df["x"].notna() & df["y"].notna()].copy()
    df["text_u"] = df["text"].astype(str).map(normalize)

    # localizar o label
    label_rows = []
    for a in label_aliases:
        au = normalize(a)
        label_rows.append(df[df["text_u"] == au])
        label_rows.append(df[df["text_u"].str.contains(au, na=False)])

    df_label = pd.concat(label_rows, ignore_index=True).drop_duplicates()
    if df_label.empty:
        return ""

    lx = float(df_label.iloc[0]["x"])
    ly = float(df_label.iloc[0]["y"])
    label_text_u = df_label.iloc[0]["text_u"]

    # candidatos abaixo
    cand = df[
        (df["y"] < ly) &
        ((ly - df["y"]) <= y_tol) &
        ((df["x"] - lx).abs() <= x_tol) &
        (df["text_u"] != label_text_u)
    ].copy()

    if cand.empty:
        return ""

    cand["dy"] = (ly - cand["y"]).abs()
    cand = cand.sort_values(["dy", "x"], ascending=[True, True])

    return str(cand.iloc[0]["text"]).strip()

def extract_revisions_sequence(texts: list[str], carimbo: dict):
    """
    Preenche EMIS_1/DESC_1 e EMIS_2/DESC_2 por sequência (na ordem que aparece).
    Também tenta capturar 1a_REV/2a_REV se houver texto explícito.
    """
    if not carimbo["1a_REV"]:
        carimbo["1a_REV"] = fill_field_from_texts(texts, ALIASES.get("1a_REV", []))
    if not carimbo["2a_REV"]:
        carimbo["2a_REV"] = fill_field_from_texts(texts, ALIASES.get("2a_REV", []))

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

    if emis_vals:
        carimbo["EMIS_1"] = emis_vals[0]
        if len(emis_vals) > 1:
            carimbo["EMIS_2"] = emis_vals[1]

    if desc_vals:
        carimbo["DESCRIÇÃO_DA_REVISÃO_1"] = desc_vals[0]
        if len(desc_vals) > 1:
            carimbo["DESCRIÇÃO_DA_REVISÃO_2"] = desc_vals[1]

def get_rodape_carimbo(df_raw: pd.DataFrame,
                       bottom_band_ratio: float = 0.12,
                       y_bucket: float = 8.0,
                       x_join_gap: float = 60.0) -> str:
    """
    Tenta pegar o rodapé do carimbo (ex.: 'PR-E-022 ANEXO B (A1)').

    Estratégia:
    1) Considera apenas uma "faixa inferior" do desenho (bottom_band_ratio).
    2) Agrupa textos por linhas (bucket de Y).
    3) Ordena por X e concatena para reconstruir a linha.
    4) Prioriza linha que contenha padrões típicos (PR-..., ANEXO, (A1)).
    5) Fallback: retorna a linha mais baixa e mais à direita.

    Ajuste os parâmetros se a escala do seu DWG/DXF variar muito.
    """
    if df_raw.empty:
        return ""

    df = df_raw[df_raw["text"].notna()].copy()
    df = df[df["type"].isin(["TEXT", "MTEXT", "ATTRIB"])].copy()
    df = df[df["x"].notna() & df["y"].notna()].copy()
    if df.empty:
        return ""

    df["text_s"] = df["text"].astype(str).str.strip()
    df = df[df["text_s"].str.len() >= 2]
    if df.empty:
        return ""

    # --- faixa inferior (bottom band) ---
    y_min = float(df["y"].min())
    y_max = float(df["y"].max())
    y_range = max(1.0, (y_max - y_min))
    band_h = y_range * bottom_band_ratio

    dfb = df[df["y"] <= (y_min + band_h)].copy()
    if dfb.empty:
        dfb = df.copy()

    # --- agrupar por linhas (bucket de Y) ---
    # arredonda Y para juntar textos que estão "na mesma linha"
    dfb["y_key"] = (dfb["y"] / y_bucket).round().astype(int)

    lines = []
    for yk, g in dfb.groupby("y_key"):
        g2 = g.sort_values("x", ascending=True).copy()
        parts = []
        last_x = None
        for _, r in g2.iterrows():
            txt = r["text_s"]
            x = float(r["x"])

            # se tiver salto grande, adiciona separador para não colar palavras indevidas
            if last_x is not None and (x - last_x) > x_join_gap:
                parts.append(" ")
            parts.append(txt)
            last_x = x

        line_text = re.sub(r"\s+", " ", "".join(parts)).strip()

        # métricas para desempate
        line_y = float(g2["y"].median())
        line_xmax = float(g2["x"].max())
        lines.append((line_text, line_y, line_xmax))

    if not lines:
        return ""

    # --- prioridade por padrão típico do seu rodapé ---
    # PR-E-022 / PR E 022 / PR-E-022 ANEXO B (A1)
    rodape_patterns = [
        r"\bPR[-\s]?E[-\s]?\d{3}\b",
        r"\bANEXO\b",
        r"\([A-Z]\d\)",  # (A1), (A0) etc.
    ]

    def score_line(s: str) -> int:
        su = normalize(s)
        score = 0
        for pat in rodape_patterns:
            if re.search(pat, su):
                score += 10
        # bônus se tiver PR e ANEXO juntos
        if ("PR" in su) and ("ANEXO" in su):
            score += 10
        return score

    # escolhe a melhor por: score desc, y asc (mais embaixo), xmax desc (mais à direita)
    lines = sorted(lines, key=lambda t: (score_line(t[0]), -t[1], t[2]), reverse=True)
    best = lines[0][0].strip()

    # fallback de sanidade: se ficou curto demais, pega a linha mais baixa e à direita
    if len(best) < 4:
        lines2 = sorted(lines, key=lambda t: (t[1], -t[2]))  # y menor primeiro, x maior
        best = lines2[0][0].strip()

    return best


def build_carimbo_final(df_raw: pd.DataFrame, arquivo: str) -> dict:
    carimbo = init_carimbo(arquivo)

    if df_raw.empty:
        return carimbo

    texts = df_raw["text"].dropna().astype(str).tolist()

    # PROJETO: valor está em outra linha abaixo do rótulo
    carimbo["PROJETO"] = get_value_below_label(df_raw, ALIASES["PROJETO"])

    # Campos principais (exceto PROJETO)
    for campo in [
        "CLASSIFICAÇÃO",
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
        carimbo[campo] = fill_field_from_texts(texts, keys)

    # Revisões / emissões / descrições por sequência
    extract_revisions_sequence(texts, carimbo)

    # Rodapé canto inferior direito
    carimbo["RODAPE_CARIMBO"] = get_rodape_carimbo(df_raw)

    return carimbo

# ============================================================
# MAIN
# ============================================================
def main():
    dxfs = []

    # 1) Converter DWG -> DXF (ODA)
    if CONVERTER_DWG_PARA_DXF:
        dxfs = converter_dwg_para_dxf_mesma_pasta()

    # 2) Se não converteu, tenta ler DXF da pasta base e/ou _DXF_TEMP
    if not dxfs:
        dxfs = list(PASTA_BASE.glob("*.dxf")) + list(PASTA_BASE.glob("*.DXF"))
        dxfs += list(PASTA_DXF_TEMP.glob("*.dxf")) + list(PASTA_DXF_TEMP.glob("*.DXF"))

    if not dxfs:
        print(f"Nenhum .DXF encontrado em: {PASTA_BASE} (ou {PASTA_DXF_TEMP})")
        return

    all_raw = []
    carimbos = []

    for path in dxfs:
        df_raw = extract_raw_from_dxf(str(path))
        all_raw.append(df_raw)

        carimbo = build_carimbo_final(df_raw, arquivo=Path(path).name)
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

    print(f"OK! Gerados:\n- {SAIDA_XLSX}\n- {SAIDA_TXT}")
    print(f"DXFs usados: {len(dxfs)}")
    if CONVERTER_DWG_PARA_DXF:
        print(f"DXFs gerados em: {PASTA_DXF_TEMP}")

if __name__ == "__main__":
    main()