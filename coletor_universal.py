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
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/124.0.0.0 Safari/537.36"
)


class NavegadorPlaywright:
    """Gerencia uma instancia reutilizavel do Chromium durante a execucao."""

    def __init__(self, logger: logging.Logger) -> None:
        self.logger = logger
        self._playwright: Any = None
        self._browser: Any = None

    def __enter__(self) -> "NavegadorPlaywright":
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise RuntimeError(
                "Playwright nao instalado. Rode: pip install playwright && playwright install chromium"
            ) from exc

        self._playwright = sync_playwright().start()
        self._browser = self._playwright.chromium.launch(headless=True)
        self.logger.info("Navegador Playwright iniciado.")
        return self

    def renderizar(
        self,
        url: str,
        timeout_s: int,
        acoes_js: list[dict[str, Any]] | None = None,
    ) -> tuple[str, str, str]:
        if not self._browser:
            raise RuntimeError("Navegador Playwright nao esta ativo.")

        page = self._browser.new_page(user_agent=USER_AGENT)
        try:
            resp = page.goto(url, timeout=timeout_s * 1000, wait_until="domcontentloaded")
            page.wait_for_timeout(1000)

            for acao in acoes_js or []:
                tipo = str(acao.get("tipo", "")).strip()
                pausa_ms = int(acao.get("pausa_ms", 700))
                if tipo == "rolar_fim":
                    vezes = int(acao.get("vezes", 2))
                    for _ in range(max(1, vezes)):
                        page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                        page.wait_for_timeout(pausa_ms)
                elif tipo == "clicar":
                    seletor = str(acao.get("seletor", "")).strip()
                    if seletor and page.locator(seletor).count() > 0:
                        page.locator(seletor).first.click(timeout=5000)
                        page.wait_for_timeout(pausa_ms)

            html = page.content()
            status_num = resp.status if resp else 200
            status = str(status_num)
            obs = "OK (playwright)" if status_num < 400 else f"HTTP {status_num} (playwright)"
            return html, status, obs
        finally:
            page.close()

    def __exit__(self, exc_type: Any, exc_val: Any, exc_tb: Any) -> None:
        if self._browser:
            self._browser.close()
        if self._playwright:
            self._playwright.stop()
        self.logger.info("Navegador Playwright encerrado.")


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
        "User-Agent": USER_AGENT,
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
        normalizado = (
            f"{partes[0].replace('.', '')}.{partes[1]}"
            if len(partes[-1]) <= 2
            else bruto.replace(",", "")
        )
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


def html_parece_incompleto(html: str, status_num: int) -> bool:
    if status_num in (403, 429, 503):
        return True
    texto_limpo = limpar_texto(BeautifulSoup(html or "", "html.parser").get_text(" ", strip=True))
    return len(texto_limpo) < 40


def buscar_html(
    url: str,
    renderizador: str,
    sessao: requests.Session,
    navegador: NavegadorPlaywright | None,
    acoes_js: list[dict[str, Any]] | None,
    timeout: int,
    logger: logging.Logger,
) -> tuple[str, str, str, str]:
    modo_req = renderizador.lower()

    if modo_req == "playwright":
        if navegador is None:
            raise RuntimeError("Navegador Playwright nao inicializado.")
        html, status, obs = navegador.renderizar(url, timeout, acoes_js=acoes_js)
        return html, status, obs, "playwright"

    resp = sessao.get(url, timeout=timeout)
    status_num = resp.status_code
    html = resp.text or ""
    status = str(status_num)
    obs = "OK (requests)" if resp.ok else f"HTTP {status_num} (requests)"

    if modo_req == "auto" and navegador is not None and html_parece_incompleto(html, status_num):
        logger.info("Fallback automatico para Playwright em %s (motivo: %s)", url, obs)
        html_js, status_js, obs_js = navegador.renderizar(url, timeout, acoes_js=acoes_js)
        return html_js, status_js, f"{obs_js} [fallback]", "playwright"

    return html, status, obs, "requests"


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
    navegador: NavegadorPlaywright | None,
    timeout: int,
    logger: logging.Logger,
) -> list[dict[str, str]]:
    modo = cfg_site.get("modo", "pagina_unica")
    renderizador = str(cfg_site.get("renderizador", "requests")).lower()
    acoes_js = cfg_site.get("acoes_js") if isinstance(cfg_site.get("acoes_js"), list) else []
    campos_cfg: dict[str, dict[str, Any]] = cfg_site.get("campos", {})
    coletar_resumo = bool(cfg_site.get("coletar_resumo_pagina", True))
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    try:
        html, status, obs, motor_usado = buscar_html(
            url_alvo, renderizador, sessao, navegador, acoes_js, timeout, logger
        )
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
                    "motor": motor_usado,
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
                "motor": motor_usado,
                "item_num": "1",
                "status": status,
                "observacao": obs,
            }
            for nome_campo, regra in campos_cfg.items():
                linha[nome_campo] = extrair_campo(soup, regra)
            for k, v in resumo.items():
                linha[k] = v
            registros.append(linha)

        logger.info(
            "Coletado '%s' (%s) via %s -> %d registro(s) [%s]",
            nome_site,
            url_alvo,
            motor_usado,
            len(registros),
            status,
        )
        return registros

    except Exception as exc:
        logger.error("Erro em '%s' (%s): %s", nome_site, url_alvo, exc)
        linha_erro: dict[str, str] = {
            "data_hora": agora,
            "site": nome_site,
            "url": url_alvo,
            "motor": renderizador,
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
    navegador: NavegadorPlaywright | None,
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
        registros_pag = processar_pagina(
            nome_site, url_alvo, cfg_site, sessao, navegador, timeout, logger
        )
        if (
            cfg_site.get("modo") == "lista"
            and idx > 0
            and not any(
                r.get("status") != "ERRO" and r.get("item_num") != "0" for r in registros_pag
            )
        ):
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
    parser = argparse.ArgumentParser(
        description="Coletor universal configuravel com requests, playwright e modo auto."
    )
    parser.add_argument("--site", help="Nome de um site em sites_config.json (ou 'todos').")
    parser.add_argument("--url", help="URL avulsa para testar rapidamente sem editar o JSON.")
    parser.add_argument(
        "--motor",
        choices=["requests", "playwright", "auto"],
        help="Sobrescreve o renderizador da execucao atual.",
    )
    parser.add_argument(
        "--saida",
        default="resultado_universal",
        help="Prefixo dos arquivos de saida (padrao: resultado_universal).",
    )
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
        alvos.append(
            (
                "url_avulsa",
                {
                    "url": args.url.strip(),
                    "renderizador": args.motor or "auto",
                    "modo": "pagina_unica",
                    "coletar_resumo_pagina": True,
                    "campos": {
                        "titulo_pagina": {"seletor": "title", "tipo": "texto"},
                        "titulo_h1": {"seletor": "h1", "tipo": "texto"},
                    },
                },
            )
        )
    elif args.site == "todos":
        for nome_s, cfg_s in sites_dict.items():
            copia = dict(cfg_s)
            if args.motor:
                copia["renderizador"] = args.motor
            alvos.append((nome_s, copia))
    else:
        nome_escolhido = args.site or str(cfg.get("default_site", ""))
        if nome_escolhido in sites_dict:
            copia = dict(sites_dict[nome_escolhido])
            if args.motor:
                copia["renderizador"] = args.motor
            alvos.append((nome_escolhido, copia))
        else:
            logger.error("Site '%s' nao encontrado em sites_config.json.", nome_escolhido)
            return

    precisa_playwright = any(
        str(cfg_s.get("renderizador", "requests")).lower() in ("playwright", "auto")
        for _, cfg_s in alvos
    )

    todos_registros: list[dict[str, str]] = []
    navegador_ok = False
    if precisa_playwright:
        try:
            with NavegadorPlaywright(logger) as navegador:
                for idx, (nome_site, cfg_site) in enumerate(alvos):
                    registros = processar_site(
                        nome_site, cfg_site, sessao, navegador, timeout, delay, logger
                    )
                    todos_registros.extend(registros)
                    if delay > 0 and idx < len(alvos) - 1:
                        time.sleep(delay)
            navegador_ok = True
        except Exception as exc:
            logger.warning("Playwright indisponivel ou sem Node.js (%s). Seguindo com requests.", exc)

    if not navegador_ok:
        for idx, (nome_site, cfg_site) in enumerate(alvos):
            copia = dict(cfg_site)
            copia["renderizador"] = "requests"
            registros = processar_site(
                nome_site, copia, sessao, None, timeout, delay, logger
            )
            todos_registros.extend(registros)
            if delay > 0 and idx < len(alvos) - 1:
                time.sleep(delay)
    if not todos_registros:
        logger.warning("Nenhum registro gerado.")
        return

    csv_path, xlsx_path, json_path = exportar_resultados(todos_registros, args.saida)
    qtd_req = sum(1 for r in todos_registros if r.get("motor") == "requests")
    qtd_pw = sum(1 for r in todos_registros if r.get("motor") == "playwright")
    logger.info(
        "Concluido (%d registro(s) | requests=%d, playwright=%d): %s | %s | %s",
        len(todos_registros),
        qtd_req,
        qtd_pw,
        csv_path.name,
        xlsx_path.name,
        json_path.name,
    )


if __name__ == "__main__":
    main()


# --- EXTENSAO 3 MODOS DE COLETA PUBLICA ---
import csv as _csv
from urllib.parse import urljoin as _urljoin, urlparse as _urlparse

EXTENSOES_ARQUIVOS = (
    ".pdf", ".csv", ".xlsx", ".xls", ".zip", ".rar", ".7z",
    ".doc", ".docx", ".ppt", ".pptx", ".txt", ".json", ".xml"
)

def _gravar_csv(nome_arquivo, cabecalhos, linhas):
    with open(nome_arquivo, "w", newline="", encoding="utf-8") as f:
        w = _csv.DictWriter(f, fieldnames=cabecalhos)
        w.writeheader()
        for l in linhas:
            w.writerow({k: l.get(k, "") for k in cabecalhos})

def exportar_tres_modos(url_base, html_texto, destino_dir="."):
    from bs4 import BeautifulSoup
    soup = BeautifulSoup(html_texto or "", "html.parser")
    dominio_base = _urlparse(url_base).netloc.lower()
    base_path = Path(destino_dir)

    # 1. Links e arquivos publicos
    linhas_links = []
    for idx, a in enumerate(soup.find_all("a", href=True), 1):
        href_abs = _urljoin(url_base, a["href"].strip())
        parsed = _urlparse(href_abs)
        if parsed.scheme not in ("http", "https"):
            continue
        caminho_low = parsed.path.lower()
        tipo_arq = next((ext for ext in EXTENSOES_ARQUIVOS if caminho_low.endswith(ext)), "")
        escopo = "interno" if parsed.netloc.lower() == dominio_base else "externo"
        linhas_links.append({
            "num": idx,
            "url_origem": url_base,
            "url_destino": href_abs,
            "escopo": escopo,
            "e_arquivo": "sim" if tipo_arq else "nao",
            "extensao": tipo_arq,
            "texto_ancora": " ".join(a.get_text(" ", strip=True).split())[:200],
        })
    _gravar_csv(
        base_path / "links_arquivos.csv",
        ["num", "url_origem", "url_destino", "escopo", "e_arquivo", "extensao", "texto_ancora"],
        linhas_links,
    )

    # 2. Tabelas HTML e itens repetitivos
    linhas_itens = []
    seq = 0
    for t_idx, tabela in enumerate(soup.find_all("table"), 1):
        for r_idx, tr in enumerate(tabela.find_all("tr"), 1):
            celulas = [" ".join(c.get_text(" ", strip=True).split()) for c in tr.find_all(["th", "td"])]
            if any(celulas):
                seq += 1
                linhas_itens.append({
                    "num": seq,
                    "url_origem": url_base,
                    "tipo_bloco": f"tabela_{t_idx}_linha_{r_idx}",
                    "conteudo": " | ".join(celulas)[:500],
                })
    for b_idx, bloco in enumerate(soup.find_all(["li", "article"])[:100], 1):
        txt = " ".join(bloco.get_text(" ", strip=True).split())
        if len(txt) >= 15:
            seq += 1
            linhas_itens.append({
                "num": seq,
                "url_origem": url_base,
                "tipo_bloco": f"{bloco.name}_{b_idx}",
                "conteudo": txt[:500],
            })
    _gravar_csv(
        base_path / "tabelas_itens.csv",
        ["num", "url_origem", "tipo_bloco", "conteudo"],
        linhas_itens,
    )

    # 3. Metadados, textos, imagens e recursos estaticos
    titulo = soup.title.string.strip() if soup.title and soup.title.string else ""
    meta_desc_tag = soup.find("meta", attrs={"name": lambda v: v and v.lower() == "description"})
    meta_desc = meta_desc_tag.get("content", "").strip() if meta_desc_tag else ""
    h1_txt = " | ".join(" ".join(h.get_text(" ", strip=True).split()) for h in soup.find_all("h1"))[:300]
    texto_limpo = " ".join(soup.get_text(" ", strip=True).split())[:600]

    linhas_meta = [{
        "categoria": "pagina",
        "url_origem": url_base,
        "recurso_url": url_base,
        "detalhe": f"title={titulo} | h1={h1_txt} | desc={meta_desc} | texto={texto_limpo}",
    }]
    for img in soup.find_all("img", src=True):
        src_abs = _urljoin(url_base, img["src"].strip())
        alt_txt = img.get("alt", "").strip()
        linhas_meta.append({
            "categoria": "imagem",
            "url_origem": url_base,
            "recurso_url": src_abs,
            "detalhe": f"alt={alt_txt}",
        })
    for sc in soup.find_all("script", src=True):
        linhas_meta.append({
            "categoria": "script_js",
            "url_origem": url_base,
            "recurso_url": _urljoin(url_base, sc["src"].strip()),
            "detalhe": "",
        })
    for lk in soup.find_all("link", href=True):
        rels = ",".join(lk.get("rel", [])) if isinstance(lk.get("rel"), list) else str(lk.get("rel", ""))
        linhas_meta.append({
            "categoria": f"link_{rels or 'estatico'}",
            "url_origem": url_base,
            "recurso_url": _urljoin(url_base, lk["href"].strip()),
            "detalhe": "",
        })
    _gravar_csv(
        base_path / "metadados_estaticos.csv",
        ["categoria", "url_origem", "recurso_url", "detalhe"],
        linhas_meta,
    )


def _executar_pos_coleta_tres_modos():
    import requests as _req
    from pathlib import Path as _Path
    alvo = None
    for p in ("resultado_universal.csv",):
        arq = _Path(p)
        if arq.exists():
            with open(arq, encoding="utf-8") as f:
                primeira = next(_csv.DictReader(f), None)
                if primeira and primeira.get("url"):
                    alvo = primeira["url"]
                    break
    if alvo:
        try:
            resp = _req.get(alvo, timeout=20, headers={"User-Agent": "Mozilla/5.0"})
            exportar_tres_modos(alvo, resp.text, ".")
        except Exception as e:
            print("Aviso ao gerar os 3 CSVs extras:", e)

if __name__ == "__main__":
    _executar_pos_coleta_tres_modos()
