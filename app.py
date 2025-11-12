# app.py
# CBF Academy - Presenças (versão consolidada)
# Instalar dependências:
# pip install streamlit pandas openpyxl supabase

import streamlit as st
import pandas as pd
import io
import datetime
import json
from typing import Tuple, Dict, List, Any
from supabase import create_client, Client

# ---------------------- CONFIGURE AQUI -----------------------
SUPABASE_URL = "https://zzrprifozweofyilfutw.supabase.co"
SUPABASE_KEY = "eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9.eyJpc3MiOiJzdXBhYmFzZSIsInJlZiI6Inp6cnByaWZvendlb2Z5aWxmdXR3Iiwicm9sZSI6ImFub24iLCJpYXQiOjE3NjI4ODQ5NzMsImV4cCI6MjA3ODQ2MDk3M30.ZEywajnuYZaY43MruXlTdBEmweo2K6C2jRtq-Fj2ZRw"
# ------------------------------------------------------------

DEFAULT_THRESHOLD = 51

DEFAULT_PRESETS = {
    "Licenca B (240x10)": {"duracao_aula_min": 240, "total_aulas": 10},
    "Licenca C (180x8)" : {"duracao_aula_min": 180, "total_aulas": 8},
}

# ---------------------- Supabase client ----------------------
def get_supabase_client() -> Client:
    if "supabase" not in st.session_state:
        if not SUPABASE_URL or "YOUR_SUPABASE_URL" in SUPABASE_URL:
            st.error("Cole sua SUPABASE_URL e SUPABASE_KEY no topo do app.py antes de rodar.")
            st.stop()
        client = create_client(SUPABASE_URL, SUPABASE_KEY)
        st.session_state["supabase"] = client
    return st.session_state["supabase"]

# Helper para extrair data/erro de responses de forma tolerante
def resp_extract(resp: Any) -> Dict[str, Any]:
    """Retorna dict com keys: data, error, status_code (quando disponível)."""
    out = {"data": None, "error": None, "status_code": None}
    try:
        if hasattr(resp, "data"):
            out["data"] = resp.data
    except Exception:
        out["data"] = None
    try:
        if hasattr(resp, "error"):
            out["error"] = resp.error
    except Exception:
        out["error"] = None
    try:
        if isinstance(resp, dict):
            out["data"] = out["data"] or resp.get("data")
            out["error"] = out["error"] or resp.get("error")
            out["status_code"] = resp.get("status_code", out["status_code"])
    except Exception:
        pass
    # alguns clients retornam .status_code
    try:
        if hasattr(resp, "status_code"):
            out["status_code"] = getattr(resp, "status_code")
    except Exception:
        pass
    return out

# ---------------------- Parsers -----------------------------
def parse_uploaded_file(uploaded) -> pd.DataFrame:
    byte_data = uploaded.read()
    name = uploaded.name.lower()
    try:
        if name.endswith(".xlsx") or name.endswith(".xls"):
            df = pd.read_excel(io.BytesIO(byte_data))
            return df
        else:
            try:
                df = pd.read_csv(io.BytesIO(byte_data), sep=None, engine="python")
            except Exception:
                df = pd.read_csv(io.BytesIO(byte_data), sep=",", engine="python")
            if df.shape[1] == 1:
                col0 = df.columns[0]
                splitted = df[col0].str.split(",", expand=True)
                header = splitted.iloc[0].tolist()
                new_df = splitted[1:].copy()
                new_df.columns = [str(h).strip() for h in header]
                return new_df.reset_index(drop=True)
            return df
    except Exception as e:
        st.error(f"Erro ao ler arquivo: {e}")
        raise

def detect_columns(df: pd.DataFrame) -> Tuple[str, str, str]:
    cols = [c.lower() for c in df.columns.astype(str)]
    name_col = None
    email_col = None
    dur_col = None
    for i, c in enumerate(cols):
        if "nome" in c or "name" in c:
            if name_col is None:
                name_col = df.columns[i]
        if "email" in c:
            email_col = df.columns[i]
        if "duração" in c or "duracao" in c or "dur" in c or "minuto" in c or "minutes" in c or "duration" in c:
            if dur_col is None:
                dur_col = df.columns[i]
    if name_col is None and len(df.columns) >= 1:
        name_col = df.columns[0]
    if dur_col is None and len(df.columns) >= 3:
        dur_col = df.columns[2]
    return (name_col, email_col, dur_col)

def parse_minutes_value(v) -> int:
    if pd.isna(v):
        return 0
    s = str(v)
    s = s.replace("min", "").replace("mins", "").replace(" ", "")
    s = s.replace(",", ".")
    import re
    s = re.sub(r"[^\d.]", "", s)
    try:
        if s == "":
            return 0
        return int(float(s))
    except:
        return 0

# ---------------------- DB Operations (tolerantes) -----------------------
def list_turmas() -> List[Dict]:
    sup = get_supabase_client()
    try:
        resp = sup.table("turmas").select("*").execute()
    except Exception as e:
        st.error("Erro ao consultar turmas: " + str(e))
        return []
    info = resp_extract(resp)
    data = info.get("data") or []
    try:
        data = sorted(data, key=lambda x: x.get("criado_em") or "", reverse=True)
    except Exception:
        pass
    return data

def create_turma(name: str, duracao_aula_min: int, total_aulas: int):
    sup = get_supabase_client()
    payload = {"nome": name, "duracao_aula_min": int(duracao_aula_min), "total_aulas": int(total_aulas)}
    try:
        resp = sup.table("turmas").insert(payload).execute()
    except Exception as e:
        st.error(f"Erro ao criar turma (exceção): {e}")
        return None
    info = resp_extract(resp)
    data = info.get("data")
    if not data:
        # tentar extrair mensagem de erro para diagnóstico
        err = info.get("error")
        st.error(f"Falha ao criar turma. Detalhe: {err or 'resposta inesperada do Supabase.'}")
        return None
    try:
        return data[0] if isinstance(data, list) and len(data) > 0 else data
    except Exception:
        return data

def create_aula(turma_id: int, session_id: str, data: str, duracao_min: int):
    sup = get_supabase_client()
    payload = {
        "turma_id": int(turma_id),
        "session_id": session_id,
        "data": data,
        "duracao_min": int(duracao_min)
    }
    try:
        resp = sup.table("aulas").insert(payload).execute()
    except Exception as e:
        st.error(f"Erro ao criar aula (exceção): {e}")
        return None
    info = resp_extract(resp)
    data = info.get("data")
    if not data:
        st.error("Falha ao criar aula (resposta inválida do Supabase).")
        return None
    try:
        return data[0] if isinstance(data, list) and len(data) > 0 else data
    except Exception:
        return data

def find_or_create_aluno(nome: str, email: str = None):
    sup = get_supabase_client()
    nome_trim = nome.strip()
    try:
        resp = sup.table("alunos").select("*").ilike("nome", nome_trim).limit(1).execute()
    except Exception as e:
        st.error("Erro ao consultar aluno (exceção): " + str(e))
        return None
    info = resp_extract(resp)
    found = info.get("data")
    if found and len(found) > 0:
        return found[0]
    payload = {"nome": nome_trim, "email": (email.strip() if email else None)}
    try:
        ins = sup.table("alunos").insert(payload).execute()
    except Exception as e:
        st.error("Erro ao inserir aluno (exceção): " + str(e))
        return None
    info2 = resp_extract(ins)
    ins_data = info2.get("data")
    if not ins_data:
        st.error("Falha ao inserir aluno (resposta inválida do Supabase).")
        return None
    try:
        return ins_data[0] if isinstance(ins_data, list) and len(ins_data) > 0 else ins_data
    except Exception:
        return ins_data

def insert_presenca(aula_id:int, aluno_id:int, minutos:int, presente:bool):
    sup = get_supabase_client()
    payload = {"aula_id": int(aula_id), "aluno_id": int(aluno_id), "minutos_assistidos": int(minutos), "presente": bool(presente)}
    try:
        resp = sup.table("presencas").insert(payload).execute()
    except Exception as e:
        st.error("Erro ao inserir presença (exceção): " + str(e))
        return False
    info = resp_extract(resp)
    if not info.get("data"):
        st.error("Falha ao inserir presença (resposta inválida do Supabase).")
        return False
    return True

def delete_turma(turma_id: int):
    sup = get_supabase_client()
    try:
        resp = sup.table("turmas").delete().eq("id", int(turma_id)).execute()
    except Exception as e:
        st.error(f"Erro ao deletar turma (exceção): {e}")
        return False
    info = resp_extract(resp)
    # se error existe, falhou
    if info.get("error"):
        st.error(f"Falha ao deletar turma: {info.get('error')}")
        return False
    # refresh cache
    refresh_turmas_cache()
    return True

def refresh_turmas_cache():
    try:
        st.session_state["turmas_cache"] = list_turmas()
    except Exception:
        st.session_state["turmas_cache"] = []

# ---------------------- Consolidation -----------------------
def consolidate_for_turma(turma_id: int, threshold_percent:int=51):
    sup = get_supabase_client()

    # Buscar aulas (sem usar .order no client) e ordenar em Python
    a_resp = sup.table("aulas").select("*").eq("turma_id", turma_id).execute()
    info_a = resp_extract(a_resp)
    aulas = info_a.get("data") or []

    try:
        # ordenar por campo 'data' (espera-se string ISO 'YYYY-MM-DD' ou similar)
        aulas = sorted(aulas, key=lambda x: x.get("data") or "", reverse=False)
    except Exception:
        # fallback: manter ordem original se algo der errado
        pass

    if len(aulas) == 0:
        # não há aulas -> retorna DataFrame vazio
        return pd.DataFrame()

    total_aulas = len(aulas)
    total_min_possivel = sum([a.get("duracao_min", 0) or 0 for a in aulas])
    aula_dur = {a["id"]: a.get("duracao_min", 0) or 0 for a in aulas}

    # buscar presenças vinculadas às aulas encontradas
    aula_ids = [a["id"] for a in aulas]
    pres_resp = sup.table("presencas").select("*").in_("aula_id", aula_ids).execute()
    info_p = resp_extract(pres_resp)
    presencas = info_p.get("data") or []

    # mapper de alunos
    aluno_ids = list({p["aluno_id"] for p in presencas})
    alunos_map = {}
    if aluno_ids:
        a2 = sup.table("alunos").select("*").in_("id", aluno_ids).execute()
        info_a2 = resp_extract(a2)
        for r in info_a2.get("data") or []:
            alunos_map[r["id"]] = r.get("nome", "")

    from collections import defaultdict
    aluno_minutes = defaultdict(int)
    aluno_aulas_validas = defaultdict(set)

    for p in presencas:
        aid = p.get("aluno_id")
        minutos = p.get("minutos_assistidos", 0) or 0
        aula_id = p.get("aula_id")
        dur = aula_dur.get(aula_id, 0) or 0
        aluno_minutes[aid] += minutos
        percent = (minutos / dur * 100) if dur > 0 else 0
        if percent >= threshold_percent:
            aluno_aulas_validas[aid].add(aula_id)

    rows = []
    for aid, nome in alunos_map.items():
        mins = aluno_minutes.get(aid, 0)
        aulas_validas = len(aluno_aulas_validas.get(aid, set()))
        percent_min = round((mins / total_min_possivel) * 100, 2) if total_min_possivel > 0 else 0.0
        percent_aulas = round((aulas_validas / total_aulas) * 100, 2) if total_aulas > 0 else 0.0
        aprovado = "Sim" if percent_aulas >= 100 else "Não"
        rows.append({
            "aluno_id": aid,
            "nome": nome,
            "minutos_totais": mins,
            "aulas_validas": aulas_validas,
            "total_aulas": total_aulas,
            "percentual_minutos": f"{percent_min}%",
            "percentual_aulas": f"{percent_aulas}%",
            "aprovado": aprovado
        })

    df = pd.DataFrame(rows)
    if not df.empty:
        df = df.sort_values("nome").reset_index(drop=True)
    return df


# ---------------------- Streamlit UI ------------------------
st.set_page_config(page_title="CBF Academy - Presenças", layout="wide")
st.title("CBF Academy — Controle de Presenças")

# Conexão
try:
    sup = get_supabase_client()
except Exception:
    st.stop()

# Sidebar: presets + criar turma (mantemos o formulário na sidebar)
st.sidebar.header("Turmas & Presets")

if "presets" not in st.session_state:
    try:
        with open("presets.json", "r", encoding="utf-8") as f:
            st.session_state["presets"] = json.load(f)
    except Exception:
        st.session_state["presets"] = DEFAULT_PRESETS.copy()

st.sidebar.subheader("Adicionar turma")
with st.sidebar.form("form_add_turma"):
    preset_choice = st.selectbox("Escolher preset (ou Manual)", ["Manual"] + list(st.session_state["presets"].keys()))
    if preset_choice != "Manual":
        default = st.session_state["presets"][preset_choice]
        nome_t = st.text_input("Nome da turma", value=f"{preset_choice} - {datetime.date.today()}")
        dur_t = st.number_input("Duração (min por aula)", value=int(default["duracao_aula_min"]), min_value=1)
        total_t = st.number_input("Total de aulas", value=int(default["total_aulas"]), min_value=1)
    else:
        nome_t = st.text_input("Nome da turma", value=f"Turma {datetime.date.today()}")
        dur_t = st.number_input("Duração (min por aula)", value=120, min_value=1)
        total_t = st.number_input("Total de aulas", value=10, min_value=1)
    add_turma = st.form_submit_button("Criar turma")
    if add_turma:
        if not nome_t.strip():
            st.error("Nome da turma obrigatório")
        else:
            new = create_turma(nome_t.strip(), int(dur_t), int(total_t))
            if new:
                st.success("Turma criada com sucesso")
                # atualizar cache e setar seleção para a nova turma
                refresh_turmas_cache()
                try:
                    st.session_state["selected_turma"] = new["nome"]
                except Exception:
                    pass
            else:
                st.error("Falha ao criar turma.")

st.sidebar.markdown("---")
st.sidebar.subheader("Config")
threshold = st.sidebar.number_input("Threshold por aula (%)", value=DEFAULT_THRESHOLD, min_value=1, max_value=100)
st.sidebar.caption("Presença conta quando >= threshold% da duração da sessão.")

# -------------------------------
# Carregar turmas e mostrar selectbox no painel principal
# -------------------------------
if "turmas_cache" not in st.session_state:
    try:
        st.session_state["turmas_cache"] = list_turmas()
    except Exception:
        st.session_state["turmas_cache"] = []

turmas = st.session_state.get("turmas_cache", [])
turma_options = {t["nome"]: t for t in turmas} if turmas else {}
turma_names = ["-- Nova turma --"] + list(turma_options.keys())

if "selected_turma" not in st.session_state:
    st.session_state["selected_turma"] = "-- Nova turma --"

selected_turma_name = st.selectbox(
    "Selecionar turma",
    turma_names,
    index=turma_names.index(st.session_state["selected_turma"]) if st.session_state["selected_turma"] in turma_names else 0,
    key="selected_turma"
)
selected_turma = turma_options.get(selected_turma_name)
# -------------------------------

# Layout principal
col1, col2 = st.columns([1,2])

with col1:
    st.subheader("Ações da turma")
    if not selected_turma:
        st.info("Selecione ou crie uma turma (use o formulário na barra lateral).")
    else:
        st.markdown(f"**Turma:** {selected_turma['nome']}")
        st.markdown(f"- Duração por aula: **{selected_turma['duracao_aula_min']}** min")
        st.markdown(f"- Total de aulas: **{selected_turma['total_aulas']}**")

        st.markdown("### Upload relatório (Zoom)")
        uploaded = st.file_uploader("Arraste o arquivo .csv ou .xlsx aqui (Nome, E-mail, Duração)", type=["csv","xlsx"])
        if uploaded is not None:
            try:
                df_uploaded = parse_uploaded_file(uploaded)
                st.success("Arquivo lido com sucesso — preview:")
                st.dataframe(df_uploaded.head(8))
                name_col, email_col, dur_col = detect_columns(df_uploaded)
                st.info(f"Colunas detectadas — Nome: `{name_col}`, Email: `{email_col}`, Duração: `{dur_col}`")
                session_id = st.text_input("Session ID (identificador único desta aula)", value=f"{datetime.date.today()}_{selected_turma['nome']}")
                session_date = st.date_input("Data da sessão", value=datetime.date.today())
                session_dur_input = st.number_input("Duração oficial desta sessão (minutos)", value=int(selected_turma["duracao_aula_min"]), min_value=1)
                if st.button("Adicionar relatório à turma (Append)"):
                    aula = create_aula(selected_turma["id"], session_id, session_date.isoformat(), session_dur_input)
                    if not aula:
                        st.error("Falha ao criar aula.")
                    else:
                        aula_id = aula["id"]
                        added = 0
                        skipped = 0
                        for idx, row in df_uploaded.iterrows():
                            nome_val = str(row.get(name_col,"")).strip() if name_col in df_uploaded.columns else ""
                            if not nome_val:
                                skipped += 1
                                continue
                            if "ambientevirtual" in nome_val.lower():
                                skipped += 1
                                continue
                            email_val = str(row.get(email_col,"")).strip() if (email_col and email_col in df_uploaded.columns) else None
                            minutos_val = parse_minutes_value(row.get(dur_col, 0)) if (dur_col and dur_col in df_uploaded.columns) else 0
                            aluno = find_or_create_aluno(nome_val, email_val)
                            if not aluno:
                                skipped += 1
                                continue
                            presente_bool = (minutos_val / session_dur_input * 100) >= threshold
                            ok = insert_presenca(aula_id, aluno["id"], minutos_val, presente_bool)
                            if ok:
                                added += 1
                        st.success(f"Relatório adicionado: {added} participantes. {skipped} linhas ignoradas.")
            except Exception as e:
                st.error(f"Erro ao processar arquivo: {e}")

        st.markdown("---")
        # botão para recalcular consolidado
        if st.button("Recalcular presenças e gerar consolidado"):
            with st.spinner("Consolidando..."):
                df_con = consolidate_for_turma(selected_turma["id"], threshold_percent=int(threshold))
                if df_con is None:
                    st.error("Erro na consolidação.")
                elif df_con.empty:
                    st.info("Nenhuma presença registrada ainda.")
                else:
                    st.success("Consolidado pronto.")
                    st.dataframe(df_con)
                    csv = df_con.to_csv(index=False).encode("utf-8")
                    st.download_button("Exportar consolidado (CSV)", data=csv, file_name=f"consolidado_{selected_turma['nome']}.csv", mime="text/csv")

        st.markdown("---")
                # Excluir turma (com confirmação via checkbox)
        if st.checkbox("Marque para confirmar exclusão desta turma", key=f"confirm_del_{selected_turma['id']}"):
            if st.button("Excluir turma"):
                ok = delete_turma(selected_turma["id"])
                if ok:
                    # atualiza cache e recarrega a página para evitar erros com session_state
                    refresh_turmas_cache()
                    st.success("Turma excluída com sucesso.")
                    try:
                        st.rerun()
                    except Exception:
                        # fallback: nada — o usuário pode dar F5 manualmente
                        pass
                else:
                    st.error("Falha ao excluir turma.")


with col2:
    st.subheader("Turmas recentes")
    if not turmas:
        st.info("Nenhuma turma criada ainda. Use o formulário na barra lateral.")
    else:
        tdf = pd.DataFrame(turmas)
        tdf_display = tdf[['id','nome','duracao_aula_min','total_aulas','criado_em']].sort_values('criado_em', ascending=False).reset_index(drop=True)
        st.dataframe(tdf_display)

st.markdown("---")
st.caption("CBF Academy — sistema de presenças. Use suas credenciais do Supabase no topo do arquivo.")
