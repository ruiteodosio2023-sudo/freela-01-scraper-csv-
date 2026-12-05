from __future__ import annotations

import csv
from datetime import datetime
import json
import logging
from pathlib import Path
import time
from typing import Any

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


BASE_DIR = Path(__file__).resolve().parent
CONFIG_PATH = BASE_DIR / "config.json"


def carregar_config(caminho: Path) -> dict[str, Any]:
    padrao = {
        "urls_file": "urls.txt",
        "csv_output": "relatorio_coleta.csv",
        "xlsx_output": "relatorio_coleta.xlsx",
        "log_output": "coleta_pro.log",
        "timeout_seconds": 15,
        "delay_seconds": 1.0,
        "max_retries": 2,
        "selectors": {
            "titulo": "title",
            "cabecalho_h1": "h1",
            "primeiro_paragrafo": "p",
        },
    }
    if not caminho.exists():
        caminho.write_text(json.dumps(padrao, indent=2, ensure_ascii=False), encoding="utf-8")
        return padrao
    dados = json.loads(caminho.read_text(encoding="utf-8"))
    padrao.update(dados)
    if isinstance(dados.get("selectors"), dict):
        padrao["selectors"] = dados["selectors"]
    return padrao


def configurar_logger(log_path: Path) -> logging.Logger:
    logger = logging.getLogger("coletor_pro")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formato = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")

    ch = logging.StreamHandler()
    ch.setFormatter(formato)
    logger.addHandler(ch)

    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setFormatter(formato)
    logger.addHandler(fh)

    return logger


def criar_sessao(max_retries: int) -> requests.Session:
    session = requests.Session()
    retry = Retry(
        total=max_retries,
        backoff_factor=0.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0.0.0 Safari/537.36"
            )
        }
    )
    return session


def carregar_urls_unicas(caminho: Path, logger: logging.Logger) -> list[str]:
    if not caminho.exists():
        logger.warning("Arquivo de URLs nao encontrado: %s", caminho)
        return []

    urls: list[str] = []
    vistas: set[str] = set()
    for linha in caminho.read_text(encoding="utf-8").splitlines():
        url = linha.strip()
        if not url or url.startswith("#"):
            continue
        if url not in vistas:
            vistas.add(url)
            urls.append(url)
    return urls


def extrair_campos(html: str, seletores: dict[str, str]) -> dict[str, str]:
    soup = BeautifulSoup(html, "html.parser")
    extraidos: dict[str, str] = {}
    for campo, seletor in seletores.items():
        elemento = soup.select_one(seletor)
        if not elemento:
            extraidos[campo] = ""
            continue
        texto = " ".join(elemento.get_text(" ", strip=True).split())
        extraidos[campo] = texto[:250]
    return extraidos


def coletar_url(
    session: requests.Session,
    url: str,
    seletores: dict[str, str],
    timeout: int,
    logger: logging.Logger,
) -> dict[str, str]:
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    base_linha: dict[str, str] = {
        "data_hora": agora,
        "url": url,
        "status": "",
        "tamanho_bytes": "0",
        "observacao": "",
    }
    for campo in seletores:
        base_linha[campo] = ""

    try:
        resp = session.get(url, timeout=timeout)
        campos_extraidos = extrair_campos(resp.text or "", seletores)
        base_linha.update(
            {
                "status": str(resp.status_code),
                "tamanho_bytes": str(len(resp.content)),
                "observacao": "OK" if resp.ok else f"HTTP {resp.status_code}",
            }
        )
        base_linha.update(campos_extraidos)
        logger.info("Coletado %s -> status %s", url, resp.status_code)
    except Exception as exc:
        base_linha["status"] = "ERRO"
        base_linha["observacao"] = str(exc)[:200]
        logger.error("Falha em %s -> %s", url, exc)

    return base_linha


def salvar_csv(linhas: list[dict[str, str]], campos: list[str], destino: Path) -> None:
    arquivo_existe = destino.exists()
    with destino.open("a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=campos, extrasaction="ignore")
        if not arquivo_existe:
            writer.writeheader()
        writer.writerows(linhas)


def salvar_xlsx(linhas: list[dict[str, str]], campos: list[str], destino: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Relatorio"

    cabecalho_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    cabecalho_font = Font(color="FFFFFF", bold=True)

    ws.append(campos)
    for col_idx in range(1, len(campos) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = cabecalho_fill
        cell.font = cabecalho_font

    for linha in linhas:
        ws.append([linha.get(campo, "") for campo in campos])

    for coluna in ws.columns:
        max_len = 0
        col_letra = coluna[0].column_letter
        for celula in coluna:
            val = str(celula.value or "")
            if len(val) > max_len:
                max_len = len(val)
        ws.column_dimensions[col_letra].width = min(max(max_len + 3, 12), 55)

    wb.save(destino)


def main() -> None:
    cfg = carregar_config(CONFIG_PATH)
    logger = configurar_logger(BASE_DIR / str(cfg["log_output"]))

    seletores: dict[str, str] = cfg["selectors"]
    campos = ["data_hora", "url", "status", "tamanho_bytes", "observacao", *seletores.keys()]

    urls = carregar_urls_unicas(BASE_DIR / str(cfg["urls_file"]), logger)
    if not urls:
        logger.warning("Nenhuma URL valida para processar.")
        return

    session = criar_sessao(int(cfg["max_retries"]))
    resultados: list[dict[str, str]] = []
    delay = float(cfg["delay_seconds"])
    timeout = int(cfg["timeout_seconds"])

    for idx, url in enumerate(urls):
        resultados.append(coletar_url(session, url, seletores, timeout, logger))
        if delay > 0 and idx < len(urls) - 1:
            time.sleep(delay)

    csv_path = BASE_DIR / str(cfg["csv_output"])
    xlsx_path = BASE_DIR / str(cfg["xlsx_output"])

    salvar_csv(resultados, campos, csv_path)
    salvar_xlsx(resultados, campos, xlsx_path)

    logger.info("Finalizado: %d URL(s). CSV: %s | XLSX: %s", len(resultados), csv_path.name, xlsx_path.name)


if __name__ == "__main__":
    main()
