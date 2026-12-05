from __future__ import annotations

import argparse
import csv
from datetime import datetime
import json
import logging
from pathlib import Path
import re
import time
from typing import Any
from urllib.parse import parse_qsl, urlencode, urlsplit, urlunsplit

from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


BASE_DIR = Path(__file__).resolve().parent
CONFIG_FILE = BASE_DIR / "sites_config.json"


def carregar_config(caminho: Path) -> dict[str, Any]:
    if not caminho.exists():
        raise FileNotFoundError(f"Arquivo de configuracao nao encontrado: {caminho}")
    return json.loads(caminho.read_text(encoding="utf-8"))


def configurar_logger(log_path: Path) -> logging.Logger:
    logger = logging.getLogger("coletor_universal")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")

    console = logging.StreamHandler()
    console.setFormatter(formatter)
    logger.addHandler(console)

    arquivo = logging.FileHandler(log_path, encoding="utf-8")
    arquivo.setFormatter(formatter)
    logger.addHandler(arquivo)

    return logger


def criar_sessao(max_retries: int, headers_extras: dict[str, str] | None = None) -> requests.Session:
    sessao = requests.Session()
    retry = Retry(
        total=max_retries,
        backoff_factor=0.5,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET"],
    )
    adapter = HTTPAdapter(max_retries=retry)
    sessao.mount("http://", adapter)
    sessao.mount("https://", adapter)

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        ),
        "Accept-Language": "pt-BR,pt;q=0.9,en-US;q=0.8,en;q=0.7",
    }
    if headers_extras:
        headers.update(headers_extras)
    sessao.headers.update(headers)
    return sessao


def limpar_texto(valor: str) -> str:
    return " ".join(valor.split()).strip()


def limpar_preco(valor: str) -> str:
    match = re.search(r"(\d[\d\.,]*)", valor)
    if not match:
        return ""
    bruto = match.group(1)
    if "," in bruto and "." in bruto:
        normalizado = bruto.replace(".", "").replace(",", ".")
    elif "," in bruto:
        partes = bruto.split(",")
        normalizado = f"{partes[0].replace('.', '')}.{partes[1]}" if len(partes[-1]) <= 2 else bruto.replace(",", "")
    else:
        normalizado = bruto
    try:
        return f"{float(normalizado):.2f}"
    except ValueError:
        return limpar_texto(valor)


def extrair_valor_elemento(elemento: Any, regra: dict[str, Any]) -> str:
    if not elemento:
        return ""
    tipo = regra.get("tipo", "texto")
    if tipo == "atributo":
        atributo = regra.get("atributo", "href")
        bruto = limpar_texto(str(elemento.get(atributo, "") or ""))
    else:
        bruto = limpar_texto(elemento.get_text(" ", strip=True))[:400]

    if regra.get("limpar_preco"):
        return limpar_preco(bruto)
    return bruto


def extrair_campo(raiz: Any, regra: dict[str, Any]) -> str:
    seletor = regra.get("seletor", "").strip()
    if not seletor:
        return ""

    tipo = regra.get("tipo", "texto")
    if tipo == "lista_texto":
        elementos = raiz.select(seletor)
        valores = [limpar_texto(el.get_text(" ", strip=True)) for el in elementos]
        valores = [v for v in valores if v]
        return " | ".join(valores)[:500]

    elemento = raiz.select_one(seletor)
    return extrair_valor_elemento(elemento, regra)


def extrair_resumo_pagina(soup: BeautifulSoup) -> dict[str, str]:
    meta_desc = soup.find("meta", attrs={"name": "description"})
    descricao = ""
    if meta_desc and meta_desc.get("content"):
        descricao = limpar_texto(str(meta_desc["content"]))[:300]

    links = []
    for a in soup.find_all("a", href=True)[:15]:
        href = limpar_texto(str(a["href"]))
        if href and not href.startswith("#") and not href.startswith("javascript:"):
            links.append(href)

    texto_visivel = limpar_texto(soup.get_text(" ", strip=True))[:400]
    return {
        "meta_description": descricao,
        "links_amostra": " | ".join(dict.fromkeys(links))[:500],
        "trecho_texto": texto_visivel,
    }


def montar_url_pagina(base_url: str, parametro: str, numero_pagina: int) -> str:
    partes = urlsplit(base_url)
    query_dict = dict(parse_qsl(partes.query, keep_blank_values=True))
    query_dict[parametro] = str(numero_pagina)
    nova_query = urlencode(query_dict)
    return urlunsplit((partes.scheme, partes.netloc, partes.path, nova_query, partes.fragment))


def buscar_html(
    url: str,
    renderizador: str,
    sessao: requests.Session,
    timeout: int,
    logger: logging.Logger,
) -> tuple[str, str, str]:
    if renderizador == "playwright":
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise RuntimeError("Playwright nao instalado. Rode: pip install playwright && playwright install chromium") from exc

        with sync_playwright() as p:
            browser = p.chromium.launch(headless=True)
            try:
                page = browser.new_page(
                    user_agent=(
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/124.0.0.0 Safari/537.36"
                    )
                )
                resp = page.goto(url, timeout=timeout * 1000, wait_until="networkidle")
                page.wait_for_timeout(1000)
                html = page.content()
                status_num = resp.status if resp else 200
                status = str(status_num)
                obs = "OK (JS)" if status_num < 400 else f"HTTP {status_num}"
                return html, status, obs
            finally:
                browser.close()

    resp = sessao.get(url, timeout=timeout)
    status = str(resp.status_code)
    obs = "OK" if resp.ok else f"HTTP {resp.status_code}"
    logger.debug("Resposta HTTP %s para %s (%d bytes)", status, url, len(resp.content))
    return resp.text or "", status, obs


def deduplicar_registros(linhas: list[dict[str, str]], campos_chave: list[str]) -> list[dict[str, str]]:
    if not campos_chave:
        return linhas
    vistos: set[tuple[str, ...]] = set()
    unicos: list[dict[str, str]] = []
    for linha in linhas:
        chave = tuple(linha.get(c, "") for c in campos_chave)
        if any(chave) and chave in vistos:
            continue
        if any(chave):
            vistos.add(chave)
        unicos.append(linha)
    return unicos


def processar_pagina(
    nome_site: str,
    url_alvo: str,
    cfg_site: dict[str, Any],
    sessao: requests.Session,
    timeout: int,
    logger: logging.Logger,
) -> list[dict[str, str]]:
    modo = cfg_site.get("modo", "pagina_unica")
    renderizador = str(cfg_site.get("renderizador", "requests")).lower()
    campos_cfg: dict[str, dict[str, Any]] = cfg_site.get("campos", {})
    coletar_resumo = bool(cfg_site.get("coletar_resumo_pagina", True))
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    try:
        html, status, obs = buscar_html(url_alvo, renderizador, sessao, timeout, logger)
        soup = BeautifulSoup(html, "html.parser")
        resumo = extrair_resumo_pagina(soup) if coletar_resumo else {}

        registros: list[dict[str, str]] = []
        if modo == "lista":
            seletor_item = str(cfg_site.get("seletor_item", "")).strip()
            itens = soup.select(seletor_item) if seletor_item else []
            for idx, item in enumerate(itens, start=1):
                linha: dict[str, str] = {
                    "data_hora": agora,
                    "site": nome_site,
                    "url": url_alvo,
                    "item_num": str(idx),
                    "status": status,
                    "observacao": obs,
                }
                for nome_campo, regra in campos_cfg.items():
                    linha[nome_campo] = extrair_campo(item, regra)
                for k, v in resumo.items():
                    linha[k] = v
                registros.append(linha)
        else:
            linha = {
                "data_hora": agora,
                "site": nome_site,
                "url": url_alvo,
                "item_num": "1",
                "status": status,
                "observacao": obs,
            }
            for nome_campo, regra in campos_cfg.items():
                linha[nome_campo] = extrair_campo(soup, regra)
            for k, v in resumo.items():
                linha[k] = v
            registros.append(linha)

        logger.info("Coletado '%s' (%s) -> %d registro(s) [%s]", nome_site, url_alvo, len(registros), status)
        return registros

    except Exception as exc:
        logger.error("Erro em '%s' (%s): %s", nome_site, url_alvo, exc)
        linha_erro: dict[str, str] = {
            "data_hora": agora,
            "site": nome_site,
            "url": url_alvo,
            "item_num": "0",
            "status": "ERRO",
            "observacao": str(exc)[:220],
        }
        for nome_campo in campos_cfg:
            linha_erro[nome_campo] = ""
        if coletar_resumo:
            for k in ("meta_description", "links_amostra", "trecho_texto"):
                linha_erro[k] = ""
        return [linha_erro]


def processar_site(
    nome_site: str,
    cfg_site: dict[str, Any],
    sessao: requests.Session,
    timeout: int,
    delay: float,
    logger: logging.Logger,
) -> list[dict[str, str]]:
    url_base = str(cfg_site.get("url", "")).strip()
    if not url_base:
        logger.warning("Site '%s' sem URL configurada.", nome_site)
        return []

    urls_para_visitar: list[str] = [url_base]
    pag_cfg = cfg_site.get("paginacao") or {}
    if bool(pag_cfg.get("ativo", False)):
        parametro = str(pag_cfg.get("parametro", "page"))
        inicio = int(pag_cfg.get("inicio", 2))
        fim = int(pag_cfg.get("fim", inicio))
        for num_pag in range(inicio, fim + 1):
            urls_para_visitar.append(montar_url_pagina(url_base, parametro, num_pag))

    coletados: list[dict[str, str]] = []
    for idx, url_alvo in enumerate(urls_para_visitar):
        registros_pag = processar_pagina(nome_site, url_alvo, cfg_site, sessao, timeout, logger)
        if cfg_site.get("modo") == "lista" and idx > 0 and not any(r.get("status") != "ERRO" and r.get("item_num") != "0" for r in registros_pag):
            logger.info("Paginacao encerrada antecipadamente em '%s' na URL %s", nome_site, url_alvo)
            break
        coletados.extend(registros_pag)
        if delay > 0 and idx < len(urls_para_visitar) - 1:
            time.sleep(delay)

    campos_dedup = cfg_site.get("deduplicar_por") or []
    if isinstance(campos_dedup, list) and campos_dedup:
        antes = len(coletados)
        coletados = deduplicar_registros(coletados, [str(c) for c in campos_dedup])
        if antes != len(coletados):
            logger.info("Removidas %d duplicata(s) em '%s'.", antes - len(coletados), nome_site)

    return coletados


def exportar_resultados(linhas: list[dict[str, str]], base_nome: str) -> tuple[Path, Path, Path]:
    colunas: list[str] = []
    vistas: set[str] = set()
    for linha in linhas:
        for chave in linha.keys():
            if chave not in vistas:
                vistas.add(chave)
                colunas.append(chave)

    csv_path = BASE_DIR / f"{base_nome}.csv"
    xlsx_path = BASE_DIR / f"{base_nome}.xlsx"
    json_path = BASE_DIR / f"{base_nome}.json"

    with csv_path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=colunas, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(linhas)

    wb = Workbook()
    ws = wb.active
    ws.title = "DadosExtraidos"

    fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)

    ws.append(colunas)
    for col_idx in range(1, len(colunas) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = fill
        cell.font = font

    for linha in linhas:
        ws.append([linha.get(col, "") for col in colunas])

    for coluna in ws.columns:
        max_len = 0
        letra = coluna[0].column_letter
        for celula in coluna:
            tamanho = len(str(celula.value or ""))
            if tamanho > max_len:
                max_len = tamanho
        ws.column_dimensions[letra].width = min(max(max_len + 3, 12), 60)

    wb.save(xlsx_path)
    json_path.write_text(json.dumps(linhas, indent=2, ensure_ascii=False), encoding="utf-8")

    return csv_path, xlsx_path, json_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Coletor universal configuravel para qualquer pagina HTML ou JS.")
    parser.add_argument("--site", help="Nome de um site configurado em sites_config.json (ou 'todos').")
    parser.add_argument("--url", help="URL avulsa para testar rapidamente sem editar o JSON.")
    parser.add_argument("--saida", default="resultado_universal", help="Prefixo dos arquivos de saida (padrao: resultado_universal).")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    cfg = carregar_config(CONFIG_FILE)
    logger = configurar_logger(BASE_DIR / "coletor_universal.log")

    timeout = int(cfg.get("timeout_seconds", 15))
    delay = float(cfg.get("delay_seconds", 1.0))
    max_retries = int(cfg.get("max_retries", 2))
    sessao = criar_sessao(max_retries)

    alvos: list[tuple[str, dict[str, Any]]] = []
    sites_dict: dict[str, dict[str, Any]] = cfg.get("sites", {})

    if args.url:
        alvos.append((
            "url_avulsa",
            {
                "url": args.url.strip(),
                "renderizador": "requests",
                "modo": "pagina_unica",
                "coletar_resumo_pagina": True,
                "campos": {
                    "titulo_pagina": {"seletor": "title", "tipo": "texto"},
                    "titulo_h1": {"seletor": "h1", "tipo": "texto"},
                },
            },
        ))
    elif args.site == "todos":
        alvos.extend(sites_dict.items())
    else:
        nome_escolhido = args.site or str(cfg.get("default_site", ""))
        if nome_escolhido in sites_dict:
            alvos.append((nome_escolhido, sites_dict[nome_escolhido]))
        else:
            logger.error("Site '%s' nao encontrado em sites_config.json.", nome_escolhido)
            return

    todos_registros: list[dict[str, str]] = []
    for idx, (nome_site, cfg_site) in enumerate(alvos):
        registros = processar_site(nome_site, cfg_site, sessao, timeout, delay, logger)
        todos_registros.extend(registros)
        if delay > 0 and idx < len(alvos) - 1:
            time.sleep(delay)

    if not todos_registros:
        logger.warning("Nenhum registro gerado.")
        return

    csv_path, xlsx_path, json_path = exportar_resultados(todos_registros, args.saida)
    logger.info(
        "Concluido (%d registro(s)): %s | %s | %s",
        len(todos_registros),
        csv_path.name,
        xlsx_path.name,
        json_path.name,
    )


if __name__ == "__main__":
    main()
