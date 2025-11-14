from datetime import datetime
import numpy as np
import pandas as pd
from dotenv import load_dotenv
from geopy.geocoders import Nominatim
import openrouteservice
import mysql.connector
import os
import time


def rodar_km():
    # Carregar variáveis de ambiente
    load_dotenv()


    # Conectar ao banco
    conn = mysql.connector.connect(
        host=os.getenv("host"),
        port=int(os.getenv("porta", 3306)),
        user=os.getenv("usuario"),
        password=os.getenv("senha"),
        database=os.getenv("banco")
    )

    # Ler query do arquivo .txt
    with open("enderecos.txt", "r", encoding="utf-8") as f:
        query = f.read()

    # Executar query e criar DataFrame
    df = pd.read_sql(query, conn)
    conn.close()

    # Verificar colunas esperadas
    if 'ORIGEM' not in df.columns or 'DESTINO' not in df.columns:
        raise ValueError("As colunas ORIGEM e DESTINO não foram encontradas na query!")

    # Função para converter endereço em coordenadas
    def get_coords(endereco):
        geolocator = Nominatim(user_agent="myApp")
        location = geolocator.geocode(endereco, timeout=10)
        if location:
            return (location.latitude, location.longitude)
        else:
            raise ValueError(f"Endereço não encontrado: {endereco}")

    # Configurar OpenRouteService
    client = openrouteservice.Client(key=os.getenv("ORS_KEY") or "sua key aqui")

    # Calcular distâncias
    distancias = []
    erros = []

    for idx, row in df.iterrows():
        carteira = row.get("carteira", "")
        origem = row.get("ORIGEM", "")
        destino = row.get("DESTINO", "")

        try:
            # === Verifica se os endereços estão válidos ===
            if not origem or not destino:
                raise ValueError("Endereço de origem ou destino ausente.")

            origem_coord = get_coords(origem)
            destino_coord = get_coords(destino)

            if not origem_coord or not destino_coord:
                raise ValueError("Endereço não encontrado.")

            rota = client.directions(
                coordinates=[(origem_coord[1], origem_coord[0]), (destino_coord[1], destino_coord[0])],
                profile='driving-car'
            )

            distancia_km = rota['routes'][0]['summary']['distance'] / 1000
            distancias.append(distancia_km)
            print(f"{origem} -> {destino}: {distancia_km:.2f} km")

        except Exception as e:
            erros.append({
                "Index": idx,
                "ID_DILIGENCIA": row.get("ID_DILIGENCIA", ""),
                "SINISTRO": row.get("SINISTRO"),
                "Carteira": carteira,
                "ORIGEM": origem,
                "DESTINO": destino,
                "ERRO": str(e)
            })
            distancias.append(None)
            print(f"⚠️ Erro na linha {idx}: {e}")

        time.sleep(1)

    # === Verifica consistência ===
    if len(distancias) != len(df):
        raise ValueError(f"Inconsistência: {len(distancias)} distâncias para {len(df)} linhas.")

    # === Adiciona coluna de distâncias ===
    df["KM"] = distancias

    # === Campos adicionais ===
    df["DATA_DILIGENCIA"] = pd.to_datetime(df["DATA_DILIGENCIA"], errors='coerce')
    df["DATA_HIST"] = df["DATA_DILIGENCIA"].dt.date
    df["HORA_HIST"] = df["DATA_DILIGENCIA"].dt.strftime("%H.%M")
    df["HORA_HIST"] = np.where(df["HORA_HIST"] == "00.00", "8.30", df["HORA_HIST"])

    df["OCORR_HIST"] = np.where(df["carteira"] == "TRIAGEM", 522, 523)

    df["DESCR_HIST"] = (
        "<br>CODIGO: " + df["ID_DILIGENCIA"].astype(str)
        + "<br>ORIGEM: " + df["ORIGEM"]
        + "<br>DESTINO: " + df["DESTINO"]
        + "<br>KM: " + df["KM"].round(2).astype(str) + " km"
    )

    tab_cpj = ["SINISTRO", "DATA_HIST", "HORA_HIST", "OCORR_HIST", "DESCR_HIST"]
    df_tab_cpj = df[tab_cpj]

    # === Caminhos de destino ===
    agora = datetime.now().strftime("%d_%m_%Y_%H.%M")

    caminho_destino = r"Tabulação KM"
    caminho_erros = r"Erros KM"

    os.makedirs(caminho_destino, exist_ok=True)
    os.makedirs(caminho_erros, exist_ok=True)

    nome_arquivo = os.path.join(caminho_destino, f"TABULACAO_{agora}.xlsx")
    nome_erros = os.path.join(caminho_erros, f"ERROS_TABULACAO_{agora}.xlsx")

    # === Remove as linhas que deram erro ===
    if erros:
        # Remove pelo índice (seguro e direto)
        idx_com_erro = [e["Index"] for e in erros]
        df_tab_cpj = df_tab_cpj.drop(idx_com_erro, errors='ignore')

        # Salva planilha de erros
        df_erros = pd.DataFrame(erros)
        df_erros.to_excel(nome_erros, index=False, engine="openpyxl")
        print(f"🚨 {len(erros)} endereços com erro salvos em: {nome_erros}")

    # === Salva o resultado principal ===
    if df_tab_cpj.empty:
        print("⚠️ Nenhuma linha válida para salvar. Arquivo principal NÃO será gerado.")
    else:
        df_tab_cpj.to_excel(nome_arquivo, index=False, engine="openpyxl")
        print(f"\n✅ Arquivo principal salvo em: {nome_arquivo}")