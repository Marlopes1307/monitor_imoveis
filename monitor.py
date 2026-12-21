import sqlite3
import time
import threading
import webbrowser
import urllib.parse
import io
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Optional
import requests
from bs4 import BeautifulSoup
from fastapi import FastAPI
from fastapi.responses import HTMLResponse, StreamingResponse
from pydantic import BaseModel
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import uvicorn
import secrets
from fastapi import FastAPI, Depends, HTTPException, status
from fastapi.security import HTTPBasic, HTTPBasicCredentials

security = HTTPBasic()
USUARIO_ADMIN = "admin"
SENHA_ADMIN = "imoveis2026"  # <-- Troque pela senha que você quiser

def verificar_admin(credentials: HTTPBasicCredentials = Depends(security)):
    user_ok = secrets.compare_digest(credentials.username, USUARIO_ADMIN)
    pass_ok = secrets.compare_digest(credentials.password, SENHA_ADMIN)
    if not (user_ok and pass_ok):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Acesso restrito",
            headers={"WWW-Authenticate": "Basic"},
        )
    return credentials.username


app = FastAPI(title="Sistema de Captação & Monitor Imobiliário")

REGIOES = [
    "Goiânia",
    "Aparecida de Goiânia"
]

FRASES_COMPRADOR = [
    '"procuro casa para comprar"',
    '"quero comprar casa"',
    '"procuro apartamento para comprar"',
    '"quero comprar apartamento"',
    '"procuro lote para comprar"',
    '"quero comprar lote"',
    '"procuro terreno para comprar"',
    '"procuro sobrado para comprar"',
    '"alguem indica corretor"',
    '"alguém indica corretor"',
    '"comprar imovel em"'
]

PALAVRAS_BLOQUEADAS = [
    "policia", "polícia", "preso", "presa", "crime", "homicidio", "homicídio",
    "assassinato", "roubo", "furto", "apreendido", "operacao", "operação",
    "vitima", "vítima", "corpo", "suspeito", "delegacia", "pmgo", "pcgo",
    "acidente", "incendio", "incêndio", "g1", "mais goias", "mais goiás", "o popular",
    "alugo", "aluga-se", "aluguel", "locacao", "locação", "temporada",
    "diaria", "diária", "fim de semana", "final de semana", "feriado",
    "area de lazer", "área de lazer", "churrasqueira", "piscina aquecida",
    "creci", "imobiliaria", "imobiliária", "vendo", "vende-se",
    "oportunidade imperdivel", "oportunidade imperdível", "agende sua visita",
    "corretor de imoveis", "corretor de imóveis", "corretora", "financiamos",
    "entrada facilitada", "plantao de vendas", "plantão de vendas", "lancamento",
    "lançamento", "condominio fechado", "condomínio fechado", "a partir de r$",
    "parcelas a partir", "quartos sendo", "suites", "suítes", "m²",
    "chame no direct", "saiba mais", "fale comigo", "link na bio"
]

ESTADO_MONITOR = {
    "ultima_varredura": "Aguardando primeira busca...",
    "ultimo_resultado": 0,
    "rodando": False
}

class LeadPesquisaSchema(BaseModel):
    nome_cliente: str
    whatsapp: str
    tipo_imovel: str
    regiao: str
    quartos: str
    faixa_valor: str

def get_db():
    conn = sqlite3.connect("leads_imoveis.db")
    conn.row_factory = sqlite3.Row
    return conn

def iniciar_banco():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS leads (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            titulo TEXT NOT NULL,
            link TEXT UNIQUE NOT NULL,
            fonte TEXT,
            regiao_encontrada TEXT,
            whatsapp TEXT DEFAULT '',
            data_captura DATETIME DEFAULT CURRENT_TIMESTAMP,
            status TEXT DEFAULT 'novo'
        )
    ''')
    # Garante a coluna whatsapp caso você já tenha criado o banco antes
    try:
        cursor.execute("ALTER TABLE leads ADD COLUMN whatsapp TEXT DEFAULT ''")
    except sqlite3.OperationalError:
        pass
    conn.commit()
    conn.close()

iniciar_banco()
def parece_anuncio_corretor(texto: str) -> bool:
    t = (texto or "").lower()
    return any(palavra in t for palavra in PALAVRAS_BLOQUEADAS)

def salvar_lead_se_valido(cursor, titulo: str, link: str, fonte: str, regiao: str, whatsapp: str = "") -> int:
    if not titulo or not link or parece_anuncio_corretor(titulo):
        return 0
    try:
        cursor.execute('''
            INSERT INTO leads (titulo, link, fonte, regiao_encontrada, whatsapp)
            VALUES (?, ?, ?, ?, ?)
        ''', (titulo.strip(), link.strip(), fonte, regiao, whatsapp))
        return 1
    except sqlite3.IntegrityError:
        return 0

def buscar_novos_leads():
    if ESTADO_MONITOR["rodando"]:
        return 0

    ESTADO_MONITOR["rodando"] = True
    conn = get_db()
    cursor = conn.cursor()
    novos_encontrados = 0

    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    }

    try:
        for regiao in REGIOES:
            for frase in FRASES_COMPRADOR:
                query = f'{frase} "{regiao}" -CRECI -vendo -alugo -temporada -policia -crime -imobiliaria'

                url_google = f"https://google.com{urllib.parse.quote(query)}&hl=pt-BR&gl=BR&ceid=BR:pt-419"
                try:
                    resp = requests.get(url_google, headers=headers, timeout=10)
                    if resp.status_code == 200:
                        root = ET.fromstring(resp.content)
                        for item in root.findall(".//item"):
                            titulo = item.find("title").text if item.find("title") is not None else ""
                            link = item.find("link").text if item.find("link") is not None else ""
                            fonte = item.find("source").text if item.find("source") is not None else "Google Web"
                            novos_encontrados += salvar_lead_se_valido(cursor, titulo, link, fonte, regiao)
                except Exception as e:
                    print(f"Aviso Google ({regiao} - {frase}): {e}")

                url_web = f"https://duckduckgo.com{urllib.parse.quote(query)}"
                try:
                    resp_web = requests.get(url_web, headers=headers, timeout=10)
                    if resp_web.status_code == 200:
                        soup = BeautifulSoup(resp_web.text, "html.parser")
                        for res in soup.select(".result"):
                            a_tag = res.select_one(".result__a")
                            snippet_tag = res.select_one(".result__snippet")
                            if not a_tag:
                                continue
                            titulo_web = a_tag.get_text(" ", strip=True)
                            trecho = snippet_tag.get_text(" ", strip=True) if snippet_tag else ""
                            texto_completo = f"{titulo_web} — {trecho}" if trecho else titulo_web
                            link_web = a_tag.get("href", "")

                            if not parece_anuncio_corretor(texto_completo):
                                novos_encontrados += salvar_lead_se_valido(cursor, texto_completo, link_web, "Busca Web", regiao)
                except Exception as e:
                    print(f"Aviso Busca Web ({regiao} - {frase}): {e}")

                time.sleep(1.2)

        conn.commit()
    finally:
        conn.close()
        ESTADO_MONITOR["rodando"] = False
        ESTADO_MONITOR["ultima_varredura"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        ESTADO_MONITOR["ultimo_resultado"] = novos_encontrados

    return novos_encontrados

def loop_monitor_automatico():
    time.sleep(3)
    while True:
        buscar_novos_leads()
        time.sleep(1800)
@app.get("/api/leads")
def listar_leads():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM leads ORDER BY id DESC LIMIT 200")
    dados = [dict(row) for row in cursor.fetchall()]
    conn.close()
    return {
        "leads": dados,
        "status_monitor": ESTADO_MONITOR
    }

@app.post("/api/leads/pesquisa")
def receber_pesquisa_cliente(dados: LeadPesquisaSchema):
    conn = get_db()
    cursor = conn.cursor()
    tel_limpo = "".join(filter(str.isdigit, dados.whatsapp))
    link_whats = f"https://wa.me{tel_limpo}" if tel_limpo else f"lead-form-{int(time.time())}"

    resumo = (
        f"👤 {dados.nome_cliente} | 🏠 {dados.tipo_imovel} | "
        f"🛏️ {dados.quartos} | 💰 {dados.faixa_valor}"
    )

    cursor.execute('''
        INSERT INTO leads (titulo, link, fonte, regiao_encontrada, whatsapp, status)
        VALUES (?, ?, 'Pesquisa Interativa', ?, ?, 'novo')
    ''', (resumo, link_whats, dados.regiao, tel_limpo))
    conn.commit()
    conn.close()
    return {"mensagem": "Preferências enviadas com sucesso!"}

@app.post("/api/varrer")
def executar_varredura():
    qtd = buscar_novos_leads()
    return {"mensagem": f"Varredura concluída! {qtd} novo(s) lead(s) encontrado(s).", "novos": qtd}

@app.put("/api/leads/{lead_id}/status")
def atualizar_status(lead_id: int, status: str):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("UPDATE leads SET status = ? WHERE id = ?", (status, lead_id))
    conn.commit()
    conn.close()
    return {"ok": True}

@app.delete("/api/leads/limpar")
def limpar_leads(modo: str = "todos"):
    conn = get_db()
    cursor = conn.cursor()
    if modo == "descartados":
        cursor.execute("DELETE FROM leads WHERE status = 'descartado'")
    else:
        cursor.execute("DELETE FROM leads")
    conn.commit()
    conn.close()
    return {"mensagem": "Lista limpa com sucesso!"}

@app.get("/api/leads/exportar-excel")
def exportar_leads_excel():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT id, regiao_encontrada, titulo, whatsapp, fonte, status, data_captura, link FROM leads ORDER BY id DESC")
    rows = cursor.fetchall()
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Leads Imoveis"

    cabecalhos = ["ID", "Região", "Detalhes / Preferências", "WhatsApp", "Origem", "Status", "Data Captura", "Link Direto"]
    ws.append(cabecalhos)

    header_fill = PatternFill(start_color="0D47A1", end_color="0D47A1", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    mapa_status = {"novo": "Novo", "contatado": "Respondido", "descartado": "Descartado"}

    for r in rows:
        ws.append([
            r["id"],
            r["regiao_encontrada"],
            r["titulo"],
            r["whatsapp"] or "-",
            r["fonte"],
            mapa_status.get(r["status"], r["status"]),
            r["data_captura"],
            r["link"]
        ])

    larguras = {"A": 8, "B": 22, "C": 65, "D": 18, "E": 20, "F": 15, "G": 20, "H": 45}
    for col, largura in larguras.items():
        ws.column_dimensions[col].width = largura

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    nome_arquivo = f"leads_imoveis_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
    return StreamingResponse(
        buffer,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={nome_arquivo}"}
    )
@app.get("/atendimento", response_class=HTMLResponse)
def pagina_pesquisa_cliente():
    return """
    <!DOCTYPE html>
    <html lang="pt-BR">
    <head>
      <meta charset="UTF-8">
      <meta name="viewport" content="width=device-width, initial-scale=1.0">
      <title>Encontre seu Imóvel Ideal - Goiânia & Aparecida</title>
      <style>
        * { box-sizing: border-box; font-family: 'Segoe UI', Tahoma, sans-serif; }
        body {
          margin: 0;
          background: linear-gradient(135deg, #0d47a1 0%, #1976d2 100%);
          min-height: 100vh;
          display: flex;
          justify-content: center;
          align-items: center;
          padding: 16px;
          color: #263238;
        }
        .quiz-card {
          background: white;
          width: 100%;
          max-width: 480px;
          border-radius: 16px;
          padding: 28px 24px;
          box-shadow: 0 12px 30px rgba(0,0,0,0.25);
        }
        .progress-bar {
          height: 6px;
          background: #e0e0e0;
          border-radius: 99px;
          overflow: hidden;
          margin-bottom: 20px;
        }
        .progress-fill {
          height: 100%;
          background: #2e7d32;
          width: 25%;
          transition: width 0.3s ease;
        }
        h2 { margin: 0 0 8px 0; font-size: 21px; color: #0d47a1; }
        p.sub { margin: 0 0 20px 0; font-size: 14px; color: #546e7a; }
        .opt-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; }
        .opt-btn {
          background: #f5f7fa;
          border: 2px solid #cfd8dc;
          border-radius: 10px;
          padding: 14px 10px;
          font-size: 14px;
          font-weight: bold;
          color: #263238;
          cursor: pointer;
          text-align: center;
          transition: all 0.2s;
        }
        .opt-btn:hover, .opt-btn.selected {
          background: #e3f2fd;
          border-color: #0d47a1;
          color: #0d47a1;
        }
        input {
          width: 100%;
          padding: 12px;
          border: 2px solid #cfd8dc;
          border-radius: 8px;
          font-size: 15px;
          margin-bottom: 12px;
        }
        input:focus { outline: none; border-color: #0d47a1; }
        .btn-next {
          width: 100%;
          background: #2e7d32;
          color: white;
          border: none;
          padding: 14px;
          border-radius: 10px;
          font-size: 16px;
          font-weight: bold;
          cursor: pointer;
          margin-top: 10px;
        }
        .btn-back {
          background: none;
          border: none;
          color: #607d8b;
          font-size: 13px;
          cursor: pointer;
          margin-top: 12px;
          display: inline-block;
        }
        .step { display: none; }
        .step.active { display: block; }
      </style>
    </head>
    <body>
      <div class="quiz-card">
        <div class="progress-bar"><div class="progress-fill" id="barraProgresso"></div></div>

        <!-- PASSO 1: TIPO DE IMÓVEL -->
        <div class="step active" id="step-1">
          <h2>🏠 Qual imóvel você procura?</h2>
          <p class="sub">Selecione uma opção para filtrarmos as melhores oportunidades para você:</p>
          <div class="opt-grid">
            <button class="opt-btn" onclick="escolherTipo('Casa')">🏡 Casa</button>
            <button class="opt-btn" onclick="escolherTipo('Apartamento')">🏢 Apartamento</button>
            <button class="opt-btn" onclick="escolherTipo('Sobrado')">🏘️ Sobrado</button>
            <button class="opt-btn" onclick="escolherTipo('Lote / Terreno')">📐 Lote / Terreno</button>
            <button class="opt-btn" onclick="escolherTipo('Chácara / Rural')">🌳 Chácara</button>
            <button class="opt-btn" onclick="escolherTipo('Comercial / Galpão')">🏪 Comercial</button>
          </div>
        </div>

        <!-- PASSO 2: REGIÃO / BAIRRO -->
        <div class="step" id="step-2">
          <h2>📍 Em qual região ou bairro?</h2>
          <p class="sub">Escolha a cidade ou digite o setor de sua preferência:</p>
          <div class="opt-grid" style="margin-bottom: 12px;">
            <button class="opt-btn" onclick="escolherRegiao('Aparecida de Goiânia')">Aparecida de Goiânia</button>
            <button class="opt-btn" onclick="escolherRegiao('Goiânia')">Goiânia</button>
          </div>
          <input type="text" id="inputBairro" placeholder="Ou digite o bairro (ex: Nova Brasília, Garavelo, Bueno...)">
          <button class="btn-next" onclick="confirmarBairro()">Continuar ➔</button>
          <button class="btn-back" onclick="irParaPasso(1)">← Voltar</button>
        </div>

        <!-- PASSO 3: QUANTOS QUARTOS -->
        <div class="step" id="step-3">
          <h2>🛏️ Quantos quartos você precisa?</h2>
          <p class="sub">Escolha a configuração ideal para sua família:</p>
          <div class="opt-grid">
            <button class="opt-btn" onclick="escolherQuartos('1 Quarto')">1 Quarto</button>
            <button class="opt-btn" onclick="escolherQuartos('2 Quartos')">2 Quartos</button>
            <button class="opt-btn" onclick="escolherQuartos('3 Quartos')">3 Quartos</button>
            <button class="opt-btn" onclick="escolherQuartos('4 ou mais Quartos')">4+ Quartos</button>
            <button class="opt-btn" style="grid-column: span 2;" onclick="escolherQuartos('Lote / Não se aplica')">📐 Lote / Não se aplica</button>
          </div>
          <button class="btn-back" onclick="irParaPasso(2)">← Voltar</button>
        </div>

        <!-- PASSO 4: FAIXA DE VALOR E WHATSAPP -->
        <div class="step" id="step-4">
          <h2>💰 Faixa de Valor & Contato</h2>
          <p class="sub">Qual valor pretende investir e onde enviamos as opções?</p>
          <div class="opt-grid" style="margin-bottom: 14px;">
            <button class="opt-btn valor-opt" onclick="selecionarValor(this, 'Até R$ 200 mil')">Até R$ 200 mil</button>
            <button class="opt-btn valor-opt" onclick="selecionarValor(this, 'R$ 200 mil a R$ 350 mil')">R$ 200 a 350 mil</button>
            <button class="opt-btn valor-opt" onclick="selecionarValor(this, 'R$ 350 mil a R$ 600 mil')">R$ 350 a 600 mil</button>
            <button class="opt-btn valor-opt" onclick="selecionarValor(this, 'Acima de R$ 600 mil')">Acima de R$ 600 mil</button>
          </div>

          <input type="text" id="clienteNome" placeholder="Seu Nome *">
          <input type="tel" id="clienteWhats" placeholder="Seu WhatsApp com DDD (ex: 62 99999-8888) *">

          <button class="btn-next" onclick="enviarPesquisa()">✅ Receber Opções no WhatsApp</button>
          <button class="btn-back" onclick="irParaPasso(3)">← Voltar</button>
        </div>

        <!-- PASSO 5: CONFIRMAÇÃO -->
        <div class="step" id="step-5" style="text-align: center; padding: 15px 0;">
          <div style="font-size: 48px; margin-bottom: 10px;">🎉</div>
          <h2 style="color: #2e7d32;">Recebemos seu perfil!</h2>
          <p class="sub">Já estamos selecionando os melhores imóveis dentro do que você procura e entraremos em contato pelo seu WhatsApp em instantes.</p>
        </div>
      </div>

      <script>
        const respostas = {
          tipo_imovel: "",
          regiao: "",
          quartos: "",
          faixa_valor: "A combinar"
        };

        function irParaPasso(n) {
          document.querySelectorAll('.step').forEach(s => s.classList.remove('active'));
          document.getElementById(`step-${n}`).classList.add('active');
          const pct = Math.min(100, n * 25);
          document.getElementById('barraProgresso').style.width = pct + '%';
        }

        function escolherTipo(tipo) {
          respostas.tipo_imovel = tipo;
          irParaPasso(2);
        }

        function escolherRegiao(reg) {
          respostas.regiao = reg;
          irParaPasso(3);
        }

        function confirmarBairro() {
          const b = document.getElementById('inputBairro').value.trim();
          if (!b) {
            alert("Selecione uma cidade acima ou digite o bairro desejado.");
            return;
          }
          respostas.regiao = b;
          irParaPasso(3);
        }

        function escolherQuartos(q) {
          respostas.quartos = q;
          irParaPasso(4);
        }

        function selecionarValor(btn, val) {
          document.querySelectorAll('.valor-opt').forEach(b => b.classList.remove('selected'));
          btn.classList.add('selected');
          respostas.faixa_valor = val;
        }

        async function enviarPesquisa() {
          const nome = document.getElementById('clienteNome').value.trim();
          const whats = document.getElementById('clienteWhats').value.trim();
          if (!nome || !whats) {
            alert("Por favor, informe seu nome e seu WhatsApp para enviarmos as opções.");
            return;
          }

          const payload = {
            nome_cliente: nome,
            whatsapp: whats,
            tipo_imovel: respostas.tipo_imovel,
            regiao: respostas.regiao,
            quartos: respostas.quartos,
            faixa_valor: respostas.faixa_valor
          };

          const res = await fetch('/api/leads/pesquisa', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(payload)
          });

          if (res.ok) {
            irParaPasso(5);
          } else {
            alert("Erro ao enviar. Tente novamente.");
          }
        }
      </script>
    </body>
    </html>
    """

@app.get("/", response_class=HTMLResponse)
def painel_html():
    return """
    <!DOCTYPE html>
    <html lang="pt-BR">
    <head>
      <meta charset="UTF-8">
      <title>Monitor & Captação de Leads Imobiliários</title>
      <style>
        body { font-family: 'Segoe UI', sans-serif; background: #f4f6f8; margin: 0; color: #263238; }
        header { background: #0d47a1; color: white; padding: 18px 30px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }
        .container { max-width: 1200px; margin: 25px auto; padding: 0 20px; }
        .btn { background: #ff8f00; color: white; border: none; padding: 10px 15px; border-radius: 6px; font-weight: bold; cursor: pointer; font-size: 13.5px; text-decoration: none; display: inline-block; }
        .btn:hover { opacity: 0.92; }
        .btn-green { background: #2e7d32; text-decoration: none; padding: 7px 12px; font-size: 13px; border-radius: 5px; color: white; font-weight: bold; display: inline-block; }
        .btn-whats { background: #25d366; text-decoration: none; padding: 7px 12px; font-size: 13px; border-radius: 5px; color: white; font-weight: bold; display: inline-block; }
        .card { background: white; padding: 20px; border-radius: 10px; box-shadow: 0 2px 6px rgba(0,0,0,0.08); }
        table { width: 100%; border-collapse: collapse; margin-top: 15px; }
        th, td { padding: 12px; border-bottom: 1px solid #e0e0e0; text-align: left; font-size: 14px; }
        th { background: #f8f9fa; }
        .badge { background: #e3f2fd; color: #0d47a1; padding: 3px 8px; border-radius: 4px; font-size: 12px; font-weight: bold; }
        .badge-quiz { background: #e8f5e9; color: #1b5e20; padding: 3px 8px; border-radius: 4px; font-size: 12px; font-weight: bold; }
        .alerta-banner {
          display: none;
          background: #2e7d32;
          color: white;
          padding: 14px 20px;
          border-radius: 8px;
          margin-bottom: 18px;
          font-weight: bold;
          justify-content: space-between;
          align-items: center;
        }
      </style>
    </head>
    <body>
      <header>
        <div>
          <h2 style="margin:0;">🏠 Central de Leads Imobiliários</h2>
          <small>Goiânia & Aparecida de Goiânia • Monitor Web + Pesquisa Interativa</small>
        </div>
        <div style="display: flex; gap: 8px; flex-wrap: wrap;">
          <a href="/atendimento" target="_blank" class="btn" style="background: #00838f;">📋 Abrir Pesquisa do Cliente</a>
          <a href="/api/leads/exportar-excel" class="btn" style="background: #2e7d32;">📊 Baixar Excel (.xlsx)</a>
          <button class="btn" onclick="limparLista()" style="background: #c62828;">🗑️ Limpar Lista</button>
          <button class="btn" id="btnVarrer" onclick="varrerAgora()">🔍 Buscar Leads Web</button>
        </div>
      </header>

      <div class="container">
        <div id="bannerAlerta" class="alerta-banner">
          <span id="textoAlerta">🔔 Novo cliente interessado encontrado!</span>
          <button onclick="document.getElementById('bannerAlerta').style.display='none'" style="background:none; border:none; color:white; font-size:18px; cursor:pointer;">✕</button>
        </div>

        <div class="card">
          <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; margin-bottom:12px;">
            <h3 style="margin:0;">📋 Clientes & Oportunidades Capturadas</h3>
            <span id="statusBusca" style="font-size:13px; color:#555;">Carregando status...</span>
          </div>

          <div style="display:flex; gap:10px; flex-wrap:wrap; margin-bottom: 10px;">
            <input type="text" id="filtroTexto" placeholder="🔍 Filtrar por bairro, tipo de imóvel, nome ou telefone..." oninput="renderizarTabela()"
                   style="flex: 1; min-width: 240px; padding: 9px 12px; border: 1px solid #ccc; border-radius: 6px; font-size: 14px;">
            <select id="filtroStatus" onchange="renderizarTabela()"
                    style="padding: 9px 12px; border: 1px solid #ccc; border-radius: 6px; font-size: 14px;">
              <option value="todos">Todos os Status</option>
              <option value="novo">🆕 Apenas Novos</option>
              <option value="contatado">💬 Respondidos</option>
              <option value="descartado">❌ Descartados</option>
            </select>
          </div>

          <table>
            <thead>
              <tr>
                <th>Região</th>
                <th>Interesse / Perfil do Cliente</th>
                <th>Origem</th>
                <th>Status</th>
                <th>Contato / Ação</th>
              </tr>
            </thead>
            <tbody id="tabelaLeads"></tbody>
          </table>
        </div>
      </div>

      <script>
        let totalLeadsConhecidos = null;
        let todosLeads = [];

        function tocarAlertaSonoro() {
          try {
            const ctx = new (window.AudioContext || window.webkitAudioContext)();
            const osc = ctx.createOscillator();
            const gain = ctx.createGain();
            osc.type = "sine";
            osc.frequency.setValueAtTime(880, ctx.currentTime);
            gain.gain.setValueAtTime(0.15, ctx.currentTime);
            osc.connect(gain);
            gain.connect(ctx.destination);
            osc.start();
            osc.stop(ctx.currentTime + 0.35);
          } catch (e) {}
        }

        async function carregarLeads() {
          const res = await fetch('/api/leads');
          const data = await res.json();
          todosLeads = data.leads || [];
          const info = data.status_monitor || {};

          const st = document.getElementById('statusBusca');
          if (info.rodando) {
            st.innerText = '⏳ Robô varrendo Goiânia e Aparecida neste momento...';
          } else {
            st.innerText = `Última varredura automática: ${info.ultima_varredura}`;
          }

          if (totalLeadsConhecidos !== null && todosLeads.length > totalLeadsConhecidos) {
            const diferenca = todosLeads.length - totalLeadsConhecidos;
            document.getElementById('textoAlerta').innerText = `🔔 ALERTA: ${diferenca} novo(s) lead(s) recebido(s)!`;
            document.getElementById('bannerAlerta').style.display = 'flex';
            tocarAlertaSonoro();
          }
          totalLeadsConhecidos = todosLeads.length;
          renderizarTabela();
        }

        function renderizarTabela() {
          const termo = (document.getElementById('filtroTexto')?.value || '').toLowerCase().trim();
          const stFiltro = document.getElementById('filtroStatus')?.value || 'todos';

          const filtrados = todosLeads.filter(l => {
            const matchTexto = (l.titulo || '').toLowerCase().includes(termo) ||
                               (l.regiao_encontrada || '').toLowerCase().includes(termo) ||
                               (l.whatsapp || '').includes(termo);
            const matchStatus = stFiltro === 'todos' || l.status === stFiltro;
            return matchTexto && matchStatus;
          });

          const tbody = document.getElementById('tabelaLeads');
          if (!filtrados.length) {
            tbody.innerHTML = '<tr><td colspan="5" style="text-align:center; padding:25px; color:#777;">Nenhum lead encontrado ainda.</td></tr>';
            return;
          }

          tbody.innerHTML = filtrados.map(l => {
            const ehPesquisa = l.fonte === 'Pesquisa Interativa';
            const badgeOrigem = ehPesquisa ? `<span class="badge-quiz">📋 Pesquisa Cliente</span>` : l.fonte;
            const botaoAcao = l.whatsapp
              ? `<a href="https://wa.me/${l.whatsapp}" target="_blank" class="btn-whats">💬 Chamar WhatsApp</a>`
              : `<a href="${l.link}" target="_blank" class="btn-green">Abrir Postagem</a>`;

            return `
              <tr>
                <td><span class="badge">${l.regiao_encontrada}</span></td>
                <td>
                  <strong>${l.titulo}</strong><br>
                  <small style="color:#777;">${l.whatsapp ? 'WhatsApp: ' + l.whatsapp + ' • ' : ''}Capturado em: ${l.data_captura}</small>
                </td>
                <td>${badgeOrigem}</td>
                <td>
                  <select onchange="mudarStatus(${l.id}, this.value)" style="padding:5px; border-radius:4px;">
                    <option value="novo" ${l.status==='novo'?'selected':''}>🆕 Novo</option>
                    <option value="contatado" ${l.status==='contatado'?'selected':''}>💬 Respondido</option>
                    <option value="descartado" ${l.status==='descartado'?'selected':''}>❌ Descartado</option>
                  </select>
                </td>
                <td>${botaoAcao}</td>
              </tr>
            `;
          }).join('');
        }

        async function varrerAgora() {
          const btn = document.getElementById('btnVarrer');
          btn.disabled = true;
          btn.innerText = '⏳ Buscando...';
          await fetch('/api/varrer', { method: 'POST' });
          btn.disabled = false;
          btn.innerText = '🔍 Buscar Leads Web';
          carregarLeads();
        }

        async function limparLista() {
          if (!confirm("Deseja realmente apagar TODOS os leads da lista atual?")) return;
          await fetch('/api/leads/limpar?modo=todos', { method: 'DELETE' });
          totalLeadsConhecidos = 0;
          carregarLeads();
        }

        async function mudarStatus(id, status) {
          await fetch(`/api/leads/${id}/status?status=${status}`, { method: 'PUT' });
        }

        carregarLeads();
        setInterval(carregarLeads, 15000);
      </script>
    </body>
    </html>
    """
@app.get("/", response_class=HTMLResponse)
def painel_html(admin: str = Depends(verificar_admin)):
    # ... mantém todo o HTML do painel igual ...

@app.get("/api/leads")
def listar_leads(admin: str = Depends(verificar_admin)):
    # ... mantém o código igual ...

@app.get("/api/leads/exportar-excel")
def exportar_leads_excel(admin: str = Depends(verificar_admin)):
    # ... mantém o código igual ...

def abrir_navegador():
    time.sleep(1.2)
    webbrowser.open("http://127.0.0.1:8001")

import os

if __name__ == "__main__":
    threading.Thread(target=loop_monitor_automatico, daemon=True).start()
    port = int(os.environ.get("PORT", 8001))
    uvicorn.run(app, host="0.0.0.0", port=port)
