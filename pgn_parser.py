"""Leitor de arquivo PGN do Chess.com e exportador para planilha Excel.
Autor: Pedro Santos, feito com ajuda do Claude AI
Junho de 2026"""

import io
import json
import re
from datetime import datetime, timedelta
from urllib.error import HTTPError, URLError
from urllib.parse import quote
from urllib.request import urlopen

import pandas as pd
import streamlit as st

TIME_CONTROL_MAP = {
    "600": "Rápida",
    "1800": "Rápida",
    "900": "Rápida",
    "300": "Blitz",
    "180": "Blitz",
    "120": "Blitz",
    "60": "Bala",
    "30": "Bala",
}

TERMINATION_MAP = [
    # Ordem importa: mais específico primeiro
    ("desistência", "Desistência"),
    ("abandonada", "Abandono"),
    ("abandono", "Abandono"),
    ("abandoned", "Abandono"),
    ("resignation", "Desistência"),
    ("resigned", "Desistência"),
    ("xeque-mate", "Xeque-mate"),
    ("checkmate", "Xeque-mate"),
    ("tempo esgotado", "Tempo"),
    ("tempo", "Tempo"),
    ("time", "Tempo"),
    ("acordo", "Acordo"),
    ("agreement", "Acordo"),
    ("repetição", "Repetição"),
    ("repetition", "Repetição"),
    ("material insuficiente", "Material insuficiente"),
    ("insufficient material", "Material insuficiente"),
    ("afogamento", "Afogamento"),
    ("stalemate", "Afogamento"),
    ("50 moves", "Regra dos 50 lances"),
    ("50-move", "Regra dos 50 lances"),
    ("50 lances", "Regra dos 50 lances"),
]

COLS_NOTAS = ["Rating da partida", "Rating da partida (adv.)"]

def classify_termination(termination):
    """Classifica a forma de término da partida com base na tag Termination."""
    term_lower = termination.lower()
    for key, val in TERMINATION_MAP:
        if key in term_lower:
            return val
    print(f"Warning: Termination '{termination}' not classified.")
    return "?"

def parse_time(data, end_time_str, utc_offset_hours):
    """Parse EndTime string, apply UTC offset, return HH:MM string."""
    if not end_time_str:
        return ""
    # Format: "18:32:28 GMT+0000" or "1:13:03 GMT+0000" or "1:13:03"
    time_part = end_time_str.split(" ")[0]
    try:
        data_completa = datetime.combine(data, datetime.strptime(time_part, "%H:%M:%S").time()) + timedelta(hours=utc_offset_hours)
        return data_completa #dt.strftime("%H:%M")
    except ValueError:
        # Fallback: return up to first 5 chars but handle short strings
        if len(time_part) >= 5 and time_part[2] == ":":
            return time_part[:5]
        elif ":" in time_part:
            return time_part.rsplit(":", 1)[0]
        return time_part

def parse_month_input(value):
    """Converte um valor como 2025-02, 2025/02 ou 202502 em (ano, mês)."""
    if value is None:
        raise ValueError("Informe um mês válido.")

    raw = str(value).strip()
    if not raw:
        raise ValueError("Informe um mês válido.")

    match = re.fullmatch(r"(\d{4})[-/](\d{1,2})", raw)
    if match:
        year, month = int(match.group(1)), int(match.group(2))
    else:
        match = re.fullmatch(r"(\d{6})", raw)
        if match:
            year, month = int(raw[:4]), int(raw[4:])
        else:
            match = re.fullmatch(r"(\d{1,2})[-/](\d{4})", raw)
            if match:
                month, year = int(match.group(1)), int(match.group(2))
            else:
                raise ValueError("Use um formato como 2025-02 ou 2025/02.")

    if not 1 <= month <= 12:
        raise ValueError("O mês deve estar entre 1 e 12.")

    return year, month


def build_month_range(start_month, end_month):
    """Gera a lista de meses entre o início e o fim, inclusive."""
    start_year, start_month = parse_month_input(start_month)
    end_year, end_month = parse_month_input(end_month)

    start_dt = datetime(start_year, start_month, 1)
    end_dt = datetime(end_year, end_month, 1)

    if start_dt > end_dt:
        raise ValueError("O mês final não pode ser anterior ao mês inicial.")

    current = start_dt
    while current <= end_dt:
        yield current.year, current.month
        if current.month == 12:
            current = datetime(current.year + 1, 1, 1)
        else:
            current = datetime(current.year, current.month + 1, 1)


def build_month_range_from_dates(start_date, end_date):
    """Gera a lista de meses entre duas datas, inclusive."""
    # Normalize to datetime objects (first day of month) to avoid
    # comparing `datetime.datetime` with `datetime.date`.
    start_dt = datetime(start_date.year, start_date.month, 1)
    end_dt = datetime(end_date.year, end_date.month, 1)

    if start_dt > end_dt:
        raise ValueError("A data final não pode ser anterior à data inicial.")

    current = start_dt
    while current <= end_dt:
        yield current.year, current.month
        if current.month == 12:
            current = datetime(current.year + 1, 1, 1)
        else:
            current = datetime(current.year, current.month + 1, 1)


def fetch_games_from_chess_com(username, year, month):
    """Busca o JSON mensal de partidas de um jogador no chess.com."""
    url = f"https://api.chess.com/pub/player/{quote(username)}/games/{year}/{month:02d}"
    try:
        with urlopen(url, timeout=20) as response:
            return response.read().decode("utf-8", errors="replace")
    except HTTPError as exc:
        if exc.code == 404:
            return None
        raise RuntimeError(f"Falha ao buscar as partidas {year}/{month:02d}: HTTP {exc.code}") from exc
    except URLError as exc:
        raise RuntimeError(f"Falha ao buscar as partidas {year}/{month:02d}: {exc}") from exc


def parse_pgn(pgn_text, username, utc_offset):
    """Função principal para processar o texto PGN e retornar um DataFrame com as partidas."""
    games = re.split(r'\n(?=\[Event )', pgn_text.strip())
    records = []

    for game in games:
        if not game.strip():
            continue

        tags = {}
        for match in re.finditer(r'\[(\w+)\s+"([^"]*)"\]', game):
            tags[match.group(1)] = match.group(2)

        white = tags.get("White", "")
        black = tags.get("Black", "")
        result_tag = tags.get("Result", "")
        termination = tags.get("Termination", "")
        time_control = tags.get("TimeControl", "")
        date_str = tags.get("EndDate", "") if tags.get("EndDate", "") != "" else tags.get("Date", "")
        start_time_str = tags.get("StartTime", "")
        end_time_str = tags.get("EndTime", "")

        # Determine player color
        if white.lower() == username.lower():
            cor = "Brancas"
            my_elo = int(tags.get("WhiteElo", ""))
        elif black.lower() == username.lower():
            cor = "Pretas"
            my_elo = int(tags.get("BlackElo", ""))
        else:
            cor = "?"
            my_elo = 0

        # Determine result
        if result_tag == "1-0":
            resultado = "Vitória" if cor == "Brancas" else "Derrota"
        elif result_tag == "0-1":
            resultado = "Vitória" if cor == "Pretas" else "Derrota"
        elif result_tag == "1/2-1/2":
            resultado = "Empate"
        else:
            resultado = "?"

        detalhe = classify_termination(termination)

        # Game type
        base_tc = time_control.split("+")[0]
        tipo = TIME_CONTROL_MAP.get(base_tc, f"Outro ({time_control})")

        # Date
        hora = ""
        duracao = None
        try:
            date_obj = datetime.strptime(date_str, "%Y.%m.%d")
            # data = date_obj.strftime("%d/%m/%Y")
            data_completa = parse_time(date_obj, end_time_str, utc_offset)
            data = data_completa.strftime("%d/%m/%Y")
            hora = data_completa.strftime("%H:%M:%S") if data_completa else ""
            duracao = datetime.strptime(end_time_str.split(" ")[0], "%H:%M:%S") - datetime.strptime(start_time_str.split(" ")[0], "%H:%M:%S") if end_time_str and start_time_str else None
        except ValueError:
            data = date_str

        #hora = parse_time(data, end_time_str, utc_offset)

        # Move count
        movetext = re.sub(r'\[.*?\]', '', game).strip()
        movetext = re.sub(r'\{[^}]*\}', '', movetext)
        move_nums = re.findall(r'\b(\d+)\.', movetext)
        num_lances = 0
        if move_nums:
            num_lances = int(move_nums[-1])
            #last_num = int(move_nums[-1])
            #all_moves = re.findall(r'\d+\.\s*(\S+)(?:\s+(\S+))?', movetext)
            #if all_moves:
                #last_black = all_moves[-1][1] if len(all_moves[-1]) > 1 else ""
                #if not last_black or last_black in ("1-0", "0-1", "1/2-1/2", "*"):
                #    num_lances = (last_num - 1) * 2 + 1
                #else:
                #    num_lances = last_num * 2

        # Busca dados do adversário
        opp_tag = {"Brancas": "BlackElo", "Pretas": "WhiteElo"}.get(cor)
        opp_elo = int(tags[opp_tag]) if opp_tag else None
        link = tags.get("Link", "")
        analise = link.replace("/game/", "/analysis/game/") + "/review" if link else ""

        records.append({
            "Tipo": tipo,
            "Data": data,
            "Hora": hora,
            "Cor": cor,
            "Resultado": resultado,
            "Detalhe": detalhe,
            "Lances": num_lances,
            "Rating": my_elo,
            "Duração": str(duracao) if duracao else "",
            "Rating adversário": opp_elo,
            "Link": link,
            "Análise": analise
        })

    return pd.DataFrame(records).sort_values(by=["Data", "Hora"], ascending=[True, True]).reset_index(drop=True)


def parse_chess_com_json(json_text, username, utc_offset):
    """Processa o JSON exportado pelo Chess.com e inclui as precisões dos jogadores."""
    data = json.loads(json_text)
    records = []

    for game in data.get("games", []):
        pgn_text = game.get("pgn", "")
        if not pgn_text.strip():
            continue

        game_df = parse_pgn(pgn_text, username, utc_offset)
        if game_df.empty:
            continue

        record = game_df.iloc[0].to_dict()
        url = game.get("url", "")
        if url:
            record["Análise"] = url.replace("/game/", "/analysis/game/") + "/review"
        accuracies = game.get("accuracies", {})
        if record["Cor"] == "Brancas":
            player_accuracy = accuracies.get("white")
            opponent_accuracy = accuracies.get("black")
        elif record["Cor"] == "Pretas":
            player_accuracy = accuracies.get("black")
            opponent_accuracy = accuracies.get("white")
        else:
            player_accuracy = None
            opponent_accuracy = None

        record_with_accuracies = {}
        for column, value in record.items():
            record_with_accuracies[column] = value
            if column == "Lances":
                record_with_accuracies["Precisão"] = player_accuracy
        record_with_accuracies["Precisão adversário"] = opponent_accuracy
        records.append(record_with_accuracies)

    if not records:
        return pd.DataFrame(columns=[
            "Tipo", "Data", "Hora", "Cor", "Resultado", "Detalhe", "Lances",
            "Precisão", "Rating", "Duração", "Precisão adversário", "Link", "Análise"
        ])

    return pd.DataFrame(records).sort_values(
        by=["Data", "Hora"], ascending=[True, True]
    ).reset_index(drop=True)

def aplicar_notas(df, arquivo):
    df = df.copy()
    for col in COLS_NOTAS:
        df[col] = pd.NA
    if arquivo is None:
        return df

    notas = pd.read_excel(arquivo)
    if not {"Link", *COLS_NOTAS} <= set(notas.columns):
        st.warning("A planilha precisa ter as colunas Link e de rating da partida.")
        return df

    notas = (notas.dropna(subset=["Link"])
                  .drop_duplicates("Link", keep="last")
                  .set_index("Link"))
    for col in COLS_NOTAS:
        df[col] = df["Link"].map(notas[col])
    return df

def centered_content():
    # standard center layout proportions on a wide screen
    _, center_col, _ = st.columns([1, 4, 1])
    return center_col

def main():
    """Função principal para a interface Streamlit."""
    st.set_page_config(page_title="Xadrez → Planilha", page_icon="♟️", layout="wide")

    with centered_content():
        st.title("♟️ Xadrez → Planilha")
        st.caption("Exporte suas partidas do Chess.com para Excel")

        col_user, col_tz = st.columns([2, 1])
        with col_user:
            username = st.text_input("Seu nome de usuário no Chess.com", placeholder="ex: PedroSantosG")
        with col_tz:
            utc_offset = st.number_input(
                "Fuso horário (UTC)",
                min_value=-12,
                max_value=14,
                value=-3,
                step=1,
                help="Ex: Brasília = -3",
            )

        source_mode = st.radio(
            "Como quer carregar as partidas?",
            ["Enviar arquivo PGN", "Enviar arquivo JSON", "Buscar automaticamente no chess.com"],
            horizontal=True,
        )

        notas = st.file_uploader("Planilha com anotações (opcional)", type=["xlsx", "xls"])

        if source_mode in ("Enviar arquivo PGN", "Enviar arquivo JSON"):
            is_json = source_mode == "Enviar arquivo JSON"
            uploaded = st.file_uploader(
                "Envie o arquivo .json" if is_json else "Envie o arquivo .pgn",
                type=["json"] if is_json else ["pgn", "txt"],
            )

            if uploaded and username.strip():
                file_text = uploaded.read().decode("utf-8", errors="replace")

                with st.spinner("Processando partidas..."):
                    if is_json:
                        df = parse_chess_com_json(file_text, username.strip(), utc_offset)
                    else:
                        df = parse_pgn(file_text, username.strip(), utc_offset)

                st.success(f"✅ {len(df)} partidas encontradas para **{username}**")
                render_results(aplicar_notas(df, notas), username)
            elif uploaded and not username.strip():
                st.warning("Preencha o nome de usuário para processar o arquivo.")
        else:
            st.info("Informe o período e o aplicativo buscará os arquivos PGN de cada mês diretamente do chess.com.")
            today = datetime.now().date()
            default_start = today.replace(day=1)
            default_end = today

            col_start, col_end = st.columns(2)
            with col_start:
                start_date = st.date_input("Data inicial", value=default_start, format="DD/MM/YYYY")
            with col_end:
                end_date = st.date_input("Data final", value=default_end, format="DD/MM/YYYY")

            if st.button("Buscar partidas no chess.com", type="primary"):
                if not username.strip():
                    st.warning("Preencha o nome de usuário para buscar as partidas.")
                else:
                    try:
                        months = list(build_month_range_from_dates(start_date, end_date))
                    except ValueError as exc:
                        st.error(str(exc))
                        months = []

                    if months:
                        frames = []
                        with st.spinner("Buscando e processando os arquivos PGN..."):
                            for year, month in months:
                                try:
                                    games_json = fetch_games_from_chess_com(username.strip(), year, month)
                                except RuntimeError as exc:
                                    st.warning(str(exc))
                                    continue

                                if not games_json or not games_json.strip():
                                    continue

                                month_df = parse_chess_com_json(games_json, username.strip(), utc_offset)
                                if month_df.empty:
                                    continue

                                month_df = month_df.copy()
                                month_df.insert(0, "Mês", f"{year:04d}-{month:02d}")
                                frames.append(month_df)

                        if frames:
                            df = pd.concat(frames, ignore_index=True)
                            st.success(f"✅ {len(df)} partidas encontradas para **{username}** no período informado")
                            render_results(aplicar_notas(df, notas), username)
                        else:
                            st.warning("Nenhum arquivo PGN foi encontrado para esse usuário e período.")


def render_results(df, username):
    """Exibe métricas, dados e botão de download a partir de um DataFrame."""
    col1, col2, col3 = st.columns(3)
    with col1:
        st.metric("Vitórias", len(df[df["Resultado"] == "Vitória"]))
    with col2:
        st.metric("Derrotas", len(df[df["Resultado"] == "Derrota"]))
    with col3:
        st.metric("Empates", len(df[df["Resultado"] == "Empate"]))

    st.dataframe(
        df,
        width='stretch',
        hide_index=True,
        column_config={
            "Análise": st.column_config.LinkColumn("Análise", display_text="Abrir",help="Clique para ver a análise da partida"),
        },
    )

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Partidas")
        ws = writer.sheets["Partidas"]
        col_widths = {"A": 12, "B": 12, "C": 12, "D": 8, "E": 10, "F": 10, "G": 22, "H": 8, "I": 16, "J": 10, "K": 20}
        for col, width in col_widths.items():
            if col <= chr(64 + len(df.columns)):
                ws.column_dimensions[col].width = width
        col_analise = df.columns.get_loc("Análise") + 1
        for linha in range(2, len(df) + 2):
            celula = ws.cell(row=linha, column=col_analise)
            if celula.value:
                celula.hyperlink = celula.value
                celula.value = "Abrir"
                celula.style = "Hyperlink"

    output.seek(0)
    st.download_button(
        label="📥 Baixar planilha Excel",
        data=output,
        file_name=f"partidas_{username}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

if __name__ == "__main__":
    main()
