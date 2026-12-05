from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path
import re
import requests


ARQUIVO_URLS = Path("urls.txt")
ARQUIVO_SAIDA = Path("relatorio_coleta.csv")
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
}


def carregar_urls(caminho: Path) -> list[str]:
    if not caminho.exists():
        return []
    linhas = []
    for linha in caminho.read_text(encoding="utf-8").splitlines():
        url = linha.strip()
        if url and not url.startswith("#"):
            linhas.append(url)
    return linhas


def extrair_titulo(html: str) -> str:
    match = re.search(r"<title[^>]*>(.*?)</title>", html, flags=re.IGNORECASE | re.DOTALL)
    if not match:
        return "Sem titulo"
    return re.sub(r"\s+", " ", match.group(1)).strip()[:150]


def coletar_url(url: str) -> dict[str, str]:
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        resp = requests.get(url, headers=HEADERS, timeout=15)
        titulo = extrair_titulo(resp.text or "")
        return {
            "data_hora": agora,
            "url": url,
            "status": str(resp.status_code),
            "titulo": titulo,
            "tamanho_bytes": str(len(resp.content)),
            "observacao": "OK" if resp.ok else f"HTTP {resp.status_code}",
        }
    except Exception as exc:
        return {
            "data_hora": agora,
            "url": url,
            "status": "ERRO",
            "titulo": "",
            "tamanho_bytes": "0",
            "observacao": str(exc)[:180],
        }


def salvar_csv(linhas: list[dict[str, str]], destino: Path) -> None:
    campos = ["data_hora", "url", "status", "titulo", "tamanho_bytes", "observacao"]
    arquivo_existe = destino.exists()
    with destino.open("a", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=campos)
        if not arquivo_existe:
            writer.writeheader()
        writer.writerows(linhas)


def main() -> None:
    urls = carregar_urls(ARQUIVO_URLS)
    if not urls:
        print("Nenhuma URL encontrada em urls.txt")
        return

    resultados = [coletar_url(u) for u in urls]
    salvar_csv(resultados, ARQUIVO_SAIDA)
    print(f"Concluido: {len(resultados)} URL(s) processada(s). Salvo em {ARQUIVO_SAIDA}")


if __name__ == "__main__":
    main()
