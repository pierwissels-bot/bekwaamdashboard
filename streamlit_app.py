import io
from pathlib import Path

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

st.set_page_config(page_title="Bekwaamheidsdashboard STR2", page_icon="📊", layout="wide")

# ---------- Vormgeving ----------
ORANGE = "#E87722"
NAVY = "#17324D"
BLUE = "#2E5B88"
LIGHT = "#F3F6F8"
GREEN = "#2E8B57"
RED = "#C94C4C"

st.markdown(
    f"""
    <style>
      .stApp {{background: #FFFFFF;}}
      [data-testid="stSidebar"] {{background: {NAVY};}}
      [data-testid="stSidebar"] * {{color: white;}}
      h1, h2, h3 {{color: {NAVY};}}
      div[data-testid="stMetric"] {{
        background: {LIGHT}; border-left: 5px solid {ORANGE};
        padding: 14px 16px; border-radius: 8px;
      }}
      .small-note {{color:#637282; font-size:0.9rem;}}
    </style>
    """,
    unsafe_allow_html=True,
)

PROCESS_COLS = [
    "Shuttering", "Nettenlas", "Opbouw", "Stort", "Isolatie", "Vlinderen",
    "Deshuttering", "GAF", "RBG", "Uitvoerstraat", "Tasveld", "A21",
    "Magazijnen", "LP1", "LP2"
]
ID_COLS = [
    "Teamlead", "Tag", "Naam", "Werkgever", "Bedrijfsonderdeel", "Afdeling",
    "Area", "Basiswerkplek / station", "Functieinzet VW",
    "Functie werkgever (AFAS)", "Datum indienst"
]
CERTIFICATE_COLS = [
    "Huisregels S2.0", "BHV", "Preventiemdw", "Bovenloopkraan", "Heftruck",
    "Reachtruck", "Zijlader", "Smallegangen truck/\ncombitruck", "Terminaltruck",
    "Hoogwerker", "Toolbox Diisocyanaten", "Toolbox hotmeltapplicator",
    "Toolbox Veilig hijsen", "Veilig beladen van sledes",
    "Veilig beladen van trailers", "Leermeester", "Werkplekbegeleider"
]

@st.cache_data(show_spinner=False)
def load_matrix(file_bytes: bytes) -> pd.DataFrame:
    # Rij 2 van Excel is de echte kopregel, dus header=1.
    df = pd.read_excel(io.BytesIO(file_bytes), sheet_name="Matrix S2 Optie 2", header=1, engine="openpyxl")
    df.columns = [str(c).strip() if not str(c).startswith("Unnamed") else str(c) for c in df.columns]
    # Alleen echte medewerkers: de matrix bevat onderaan reken- en hulprijen.
    df = df[df["Naam"].notna() & df["Afdeling"].isin(["Productie", "Logistiek"])].copy()
    for c in PROCESS_COLS:
        if c not in df.columns:
            df[c] = np.nan
        df[c] = df[c].astype("string").str.strip().str.title()
        df.loc[~df[c].isin(["Bekwaam", "Werkzaam"]), c] = pd.NA
    for c in ID_COLS + CERTIFICATE_COLS:
        if c not in df.columns:
            df[c] = pd.NA
    return df

@st.cache_data(show_spinner=False)
def to_long(df: pd.DataFrame) -> pd.DataFrame:
    long = df.melt(
        id_vars=[c for c in ID_COLS if c in df.columns],
        value_vars=PROCESS_COLS,
        var_name="Proces",
        value_name="Status",
    )
    return long[long["Status"].isin(["Bekwaam", "Werkzaam"])].copy()

def pct(n, d):
    return 0.0 if d == 0 else 100 * n / d

def process_summary(df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    total = len(df)
    for p in PROCESS_COLS:
        b = int((df[p] == "Bekwaam").sum())
        w_only = int((df[p] == "Werkzaam").sum())
        rows.append({
            "Proces": p,
            "Bekwaam": b,
            "Werkzaam": b + w_only,  # inzetbaar = bekwaam plus werkzaam/in opleiding
            "Alleen werkzaam": w_only,
            "% bekwaam": pct(b, b + w_only),
            "% inzetbaar": pct(b + w_only, total),
            "Skill-gap": w_only,
        })
    return pd.DataFrame(rows)

def team_summary(df: pd.DataFrame) -> pd.DataFrame:
    records = []
    for team, g in df.groupby("Teamlead", dropna=False):
        if pd.isna(team):
            continue
        cells = g[PROCESS_COLS]
        b = int((cells == "Bekwaam").sum().sum())
        w = int(cells.isin(["Bekwaam", "Werkzaam"]).sum().sum())
        unique_b = int((cells == "Bekwaam").any(axis=1).sum())
        records.append({
            "Teamlead": str(team), "Medewerkers": len(g),
            "Bekwaamheidsregistraties": b, "Inzetbaarheidsregistraties": w,
            "% bekwaam van inzetbaar": pct(b, w),
            "% minimaal 1 proces bekwaam": pct(unique_b, len(g)),
        })
    return pd.DataFrame(records).sort_values("% bekwaam van inzetbaar", ascending=False)

# ---------- Bestand kiezen ----------
st.sidebar.markdown("## STR2 dashboard")
st.sidebar.caption("Excel is uitsluitend de databron")
upload = st.sidebar.file_uploader("Upload de actuele bekwaamheidsmatrix", type=["xlsm", "xlsx"])

if upload is not None:
    raw = upload.getvalue()
    source_name = upload.name
else:
    candidates = [
        Path("Bekwaamheidsmatrix STR2 2026 .xlsm"),
        Path("data/Bekwaamheidsmatrix STR2 2026 .xlsm"),
    ]
    existing = next((p for p in candidates if p.exists()), None)
    if existing is None:
        st.title("Bekwaamheidsdashboard STR2")
        st.info("Upload links in de zijbalk het Excel-bestand, of plaats het bestand naast streamlit_app.py.")
        st.stop()
    raw = existing.read_bytes()
    source_name = existing.name

try:
    data = load_matrix(raw)
except Exception as exc:
    st.error(f"Het Excel-bestand kon niet worden gelezen: {exc}")
    st.caption("Controleer of het tabblad exact 'Matrix S2 Optie 2' heet en rij 2 de kopteksten bevat.")
    st.stop()

# ---------- Algemene filters ----------
st.sidebar.markdown("### Filters")
def options(col):
    return sorted(data[col].dropna().astype(str).unique().tolist())

sel_department = st.sidebar.multiselect("Afdeling", options("Afdeling"), default=options("Afdeling"))
sel_team = st.sidebar.multiselect("Teamlead", options("Teamlead"), default=options("Teamlead"))
sel_employer = st.sidebar.multiselect("Werkgever", options("Werkgever"), default=options("Werkgever"))

filtered = data[
    data["Afdeling"].astype(str).isin(sel_department)
    & data["Teamlead"].astype(str).isin(sel_team)
    & data["Werkgever"].astype(str).isin(sel_employer)
].copy()

st.sidebar.caption(f"Bron: {source_name}")
st.sidebar.caption(f"Zichtbare medewerkers: {len(filtered)}")

st.title("Bekwaamheidsdashboard STR2")
st.markdown("<p class='small-note'>Inzicht in bekwaamheid, inzetbaarheid en ontwikkelbehoefte. Selecties in de zijbalk werken door in alle pagina’s.</p>", unsafe_allow_html=True)

if filtered.empty:
    st.warning("De gekozen filters leveren geen medewerkers op.")
    st.stop()

long = to_long(filtered)
proc = process_summary(filtered)
teams = team_summary(filtered)

page = st.sidebar.radio(
    "Pagina",
    ["Overzicht", "Processen", "Teams", "Medewerker", "Ontwikkelbehoefte"],
)

# ---------- Pagina 1: Uitgebreid managementoverzicht ----------
if page == "Overzicht":
    cells = filtered[PROCESS_COLS]
    employees = len(filtered)
    bekwaam_count = (cells == "Bekwaam").sum(axis=1)
    inzetbaar_count = cells.isin(["Bekwaam", "Werkzaam"]).sum(axis=1)
    skilled_people = int((bekwaam_count >= 1).sum())
    active_people = int((inzetbaar_count >= 1).sum())
    multi_inzetbaar = int((inzetbaar_count >= 2).sum())
    uitwisselbaarheid = pct(multi_inzetbaar, employees)
    gap_regs = int((cells == "Werkzaam").sum().sum())
    total_registrations = int(cells.isin(["Bekwaam", "Werkzaam"]).sum().sum())
    total_skilled = int((cells == "Bekwaam").sum().sum())
    avg_bekwaam = pct(total_skilled, total_registrations)

    st.subheader("Kerncijfers STR2")
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Medewerkers", employees)
    c2.metric("Minimaal 1 proces bekwaam", f"{pct(skilled_people, employees):.1f}%", f"{skilled_people} medewerkers")
    c3.metric("Minimaal 1 proces inzetbaar", f"{pct(active_people, employees):.1f}%", f"{active_people} medewerkers")
    c4.metric("Bekwaam binnen geregistreerde inzet", f"{avg_bekwaam:.1f}%")

    c5, c6, c7, c8 = st.columns(4)
    c5.metric("Uitwisselbaarheid", f"{uitwisselbaarheid:.1f}%", "2+ processen inzetbaar")
    c6.metric("Multi-inzetbaar", multi_inzetbaar, "2+ processen")
    c7.metric("Ontwikkelbehoefte", gap_regs, "werkzaam, nog niet bekwaam")
    grens = st.number_input("Grens kwetsbaar proces: minder dan dit aantal bekwame medewerkers", min_value=1, max_value=100, value=3, step=1)
    kwetsbaar = proc[(proc["Werkzaam"] > 0) & (proc["Bekwaam"] < grens)]
    c8.metric("Kwetsbare processen", len(kwetsbaar), f"minder dan {grens} bekwaam")

    st.caption("Uitwisselbaarheid = aandeel medewerkers dat bij minstens twee processen de status Bekwaam of Werkzaam heeft. Dit is een operationele definitie; toets deze aan de definitie van het Excel-tabblad 'Grafieken'.")
    left, right = st.columns(2)
    with left:
        st.subheader("Uitwisselbaarheid per teamleider")
        exchange_rows = []
        for team, group in filtered.groupby("Teamlead"):
            n = len(group)
            multi = int((group[PROCESS_COLS].isin(["Bekwaam", "Werkzaam"]).sum(axis=1) >= 2).sum())
            exchange_rows.append({"Teamleider": str(team), "Uitwisselbaarheid (%)": pct(multi, n), "Multi-inzetbaar": multi, "Medewerkers": n})
        exchange_df = pd.DataFrame(exchange_rows)
        if not exchange_df.empty:
            fig = px.bar(exchange_df.sort_values("Uitwisselbaarheid (%)"), x="Uitwisselbaarheid (%)", y="Teamleider", orientation="h", text="Uitwisselbaarheid (%)", color_discrete_sequence=[ORANGE], hover_data=["Multi-inzetbaar", "Medewerkers"])
            fig.update_traces(texttemplate="%{x:.1f}%", textposition="outside")
            fig.update_layout(height=410, xaxis_range=[0, 105], xaxis_title="% multi-inzetbaar", yaxis_title="", margin=dict(l=5,r=35,t=10,b=10))
            st.plotly_chart(fig, use_container_width=True)
    with right:
        st.subheader("Bekwaamheid binnen ieder proces")
        process_display = proc[proc["Werkzaam"] > 0].sort_values("% bekwaam")
        fig = px.bar(process_display, x="% bekwaam", y="Proces", orientation="h", color_discrete_sequence=[BLUE], hover_data=["Bekwaam", "Werkzaam", "Alleen werkzaam"])
        fig.update_layout(height=410, xaxis_range=[0, 105], xaxis_title="Bekwaam / (bekwaam + werkzaam) × 100", yaxis_title="", margin=dict(l=5,r=20,t=10,b=10))
        st.plotly_chart(fig, use_container_width=True)

    left, right = st.columns(2)
    with left:
        st.subheader("Aantal bekwame processen per medewerker")
        distribution = bekwaam_count.clip(upper=4).value_counts().reindex(range(5), fill_value=0).sort_index()
        labels = ["0", "1", "2", "3", "4+"]
        fig = px.bar(x=labels, y=distribution.values, labels={"x":"Aantal processen", "y":"Aantal medewerkers"}, text=distribution.values, color_discrete_sequence=[BLUE])
        fig.update_layout(height=350, showlegend=False, margin=dict(l=5,r=5,t=10,b=10))
        st.plotly_chart(fig, use_container_width=True)
    with right:
        st.subheader("Ontwikkelbehoefte per proces")
        gaps = proc.sort_values("Alleen werkzaam", ascending=False).head(10)
        fig = px.bar(gaps, x="Alleen werkzaam", y="Proces", orientation="h", color_discrete_sequence=[ORANGE], text="Alleen werkzaam")
        fig.update_layout(height=350, yaxis=dict(autorange="reversed"), xaxis_title="Aantal werkzaam, nog niet bekwaam", yaxis_title="", margin=dict(l=5,r=10,t=10,b=10))
        st.plotly_chart(fig, use_container_width=True)

    st.subheader("Kwetsbare processen")
    st.caption("Alleen processen met geregistreerde inzet; de gekozen grens is een signalering, geen vastgestelde personeelsnorm.")
    if kwetsbaar.empty:
        st.success("Geen processen onder de ingestelde grens.")
    else:
        show = kwetsbaar[["Proces", "Bekwaam", "Alleen werkzaam", "Werkzaam", "% bekwaam"]].copy()
        show.columns = ["Proces", "Bekwaam", "Werkzaam, nog niet bekwaam", "Totaal inzetbaar", "% bekwaam binnen proces"]
        st.dataframe(show.style.format({"% bekwaam binnen proces": "{:.1f}%"}), hide_index=True, use_container_width=True)

# ---------- Pagina 2 ----------
elif page == "Processen":
    selected_process = st.selectbox("Selecteer proces", PROCESS_COLS)
    s = proc.set_index("Proces").loc[selected_process]
    c1,c2,c3,c4=st.columns(4)
    c1.metric("Bekwaam", int(s["Bekwaam"]))
    c2.metric("Inzetbaar totaal", int(s["Werkzaam"]))
    c3.metric("% bekwaam binnen proces", f"{s['% bekwaam']:.1f}%")
    c4.metric("Skill-gap", int(s["Skill-gap"]), "werkzaam, nog niet bekwaam")

    left,right=st.columns([1.2,1])
    with left:
        pdat=filtered[["Naam","Teamlead","Afdeling","Werkgever",selected_process]].rename(columns={selected_process:"Status"})
        pdat=pdat[pdat["Status"].isin(["Bekwaam","Werkzaam"])]
        fig=px.histogram(pdat,x="Teamlead",color="Status",barmode="group",color_discrete_map={"Bekwaam":ORANGE,"Werkzaam":BLUE},title=f"{selected_process} per teamlead")
        st.plotly_chart(fig,use_container_width=True)
    with right:
        st.markdown(f"#### Medewerkers voor {selected_process}")
        st.dataframe(pdat.sort_values(["Status","Naam"]),hide_index=True,use_container_width=True,height=420)

# ---------- Pagina 3 ----------
elif page == "Teams":
    chosen = st.selectbox("Selecteer teamlead", options("Teamlead"))
    team_data = filtered[filtered["Teamlead"].astype(str)==chosen]
    team_proc=process_summary(team_data)
    tcells=team_data[PROCESS_COLS]
    c1,c2,c3=st.columns(3)
    c1.metric("Medewerkers",len(team_data))
    c2.metric("Minimaal 1 proces bekwaam",f"{pct((tcells=='Bekwaam').any(axis=1).sum(),len(team_data)):.0f}%")
    c3.metric("Werkzaam, nog niet bekwaam",int((tcells=='Werkzaam').sum().sum()))
    fig=px.bar(team_proc,x="Proces",y=["Bekwaam","Alleen werkzaam"],barmode="group",color_discrete_sequence=[ORANGE,BLUE],title=f"Procesdekking team {chosen}")
    fig.update_layout(xaxis_tickangle=-40,yaxis_title="Aantal medewerkers",legend_title="Status")
    st.plotly_chart(fig,use_container_width=True)
    st.dataframe(team_data[["Naam","Werkgever","Area","Basiswerkplek / station"]+PROCESS_COLS],hide_index=True,use_container_width=True)

# ---------- Pagina 4 ----------
elif page == "Medewerker":
    employee=st.selectbox("Zoek/selecteer medewerker",sorted(filtered["Naam"].astype(str).tolist()))
    row=filtered[filtered["Naam"].astype(str)==employee].iloc[0]
    c1,c2,c3,c4=st.columns(4)
    c1.metric("Teamlead",str(row["Teamlead"]))
    c2.metric("Afdeling",str(row["Afdeling"]))
    c3.metric("Area",str(row["Area"]))
    c4.metric("Basiswerkplek",str(row["Basiswerkplek / station"]))

    pstat=pd.DataFrame({"Proces":PROCESS_COLS,"Status":[row[p] for p in PROCESS_COLS]})
    pstat=pstat[pstat["Status"].isin(["Bekwaam","Werkzaam"])]
    left,right=st.columns(2)
    with left:
        st.markdown("#### Processtatus")
        if pstat.empty: st.info("Geen processtatus geregistreerd.")
        else: st.dataframe(pstat,hide_index=True,use_container_width=True)
    with right:
        st.markdown("#### Certificaten, veiligheid en begeleiding")
        cert=pd.DataFrame({"Onderdeel":CERTIFICATE_COLS,"Registratie":[row[c] for c in CERTIFICATE_COLS]})
        cert=cert[cert["Registratie"].notna() & (cert["Registratie"].astype(str).str.strip()!="")]
        st.dataframe(cert,hide_index=True,use_container_width=True)

# ---------- Pagina 5 ----------
else:
    st.subheader("Ontwikkelbehoefte")
    st.caption("Prioriteit is gebaseerd op het aantal medewerkers met status 'Werkzaam' maar nog niet 'Bekwaam'. Stel beleidsgrenzen altijd met HR/leiding vast.")
    priority=proc.sort_values(["Skill-gap","Bekwaam"],ascending=[False,True]).copy()
    priority["Prioriteit"] = pd.cut(priority["Skill-gap"], bins=[-1,1,4,np.inf], labels=["Laag","Middel","Hoog"])
    fig=px.scatter(priority,x="Bekwaam",y="Skill-gap",size="Werkzaam",color="Prioriteit",text="Proces",color_discrete_map={"Laag":GREEN,"Middel":ORANGE,"Hoog":RED},title="Skill-gap versus aantal bekwame medewerkers")
    fig.update_traces(textposition="top center")
    fig.update_layout(xaxis_title="Aantal bekwame medewerkers",yaxis_title="Werkzaam, nog niet bekwaam",height=520)
    st.plotly_chart(fig,use_container_width=True)
    st.dataframe(priority[["Proces","Bekwaam","Alleen werkzaam","Werkzaam","% bekwaam","% inzetbaar","Prioriteit"]].style.format({"% bekwaam":"{:.1f}%","% inzetbaar":"{:.1f}%"}),hide_index=True,use_container_width=True)

st.divider()
st.caption("Dashboard leest uitsluitend het tabblad 'Matrix S2 Optie 2'. Wijzig de Excel-bron en upload/vervang het bestand om de cijfers te vernieuwen.")
