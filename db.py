"""
db.py — Camada de acesso a dados.

Funciona com SQLite localmente (arquivo estoque.db, sem precisar
configurar nada) e com PostgreSQL em produção quando DATABASE_URL
estiver definida. A configuração recomendada é Neon PostgreSQL com
a aplicação publicada no Koyeb.
"""

import os
import re
import json
import contextvars
from datetime import datetime, timedelta

from werkzeug.security import generate_password_hash

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
RUNNING_ON_KOYEB = bool(os.environ.get("KOYEB_SERVICE_ID") or os.environ.get("KOYEB_PUBLIC_DOMAIN"))
REQUIRE_DATABASE_URL = os.environ.get("REQUIRE_DATABASE_URL", "1" if RUNNING_ON_KOYEB else "0") == "1"

if REQUIRE_DATABASE_URL and not DATABASE_URL:
    raise RuntimeError(
        "DATABASE_URL não foi configurada. No Koyeb, defina DATABASE_URL com a connection string do Neon."
    )

IS_PG = DATABASE_URL.startswith("postgres")

if IS_PG:
    # Alguns provedores ainda entregam URLs com postgres://. Psycopg2 aceita
    # melhor o prefixo postgresql://.
    if DATABASE_URL.startswith("postgres://"):
        DATABASE_URL = DATABASE_URL.replace("postgres://", "postgresql://", 1)
    # Neon exige SSL. Se a URL Neon vier sem sslmode, adicionamos require.
    if ".neon.tech" in DATABASE_URL and "sslmode=" not in DATABASE_URL:
        DATABASE_URL += ("&" if "?" in DATABASE_URL else "?") + "sslmode=require"
    import psycopg2
    import psycopg2.extras
else:
    import sqlite3
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    SQLITE_PATH = os.path.join(BASE_DIR, "estoque.db")


# Ambiente lógico isolado por usuário. A conexão com o Neon continua única,
# mas cada consulta operacional é escopada por site_area. ContextVar mantém
# o valor seguro entre requisições concorrentes do Flask.
_SITE_AREA = contextvars.ContextVar("controle_estoque_site_area", default="expansao")
VALID_SITE_AREAS = {"expansao", "estoque_cd"}

def set_site_area(area):
    area = str(area or "expansao").strip().lower()
    if area not in VALID_SITE_AREAS:
        area = "expansao"
    _SITE_AREA.set(area)
    return area

def get_site_area():
    area = _SITE_AREA.get()
    return area if area in VALID_SITE_AREAS else "expansao"

def _site_params(extra=None):
    return tuple(extra or ()) + (get_site_area(),)

def _site_filter(prefix=""):
    return f"{prefix}site_area = ?"


def _audit_actor():
    from flask import has_request_context, session
    return str(session.get("username") or "sistema") if has_request_context() else "sistema"


def get_conn():
    if IS_PG:
        conn = psycopg2.connect(
            DATABASE_URL,
            connect_timeout=12,
            application_name="controle_ativos",
        )
        with conn.cursor() as audit_cur:
            audit_cur.execute("SELECT set_config('app.audit_actor', %s, false)", (_audit_actor(),))
        return conn
    conn = sqlite3.connect(SQLITE_PATH)
    conn.row_factory = sqlite3.Row
    conn.create_function("expansao_actor", 0, _audit_actor)
    return conn


def q(sql):
    """Converte placeholders ``?`` do SQLite para ``%s`` no PostgreSQL.

    A conversão ignora sinais de interrogação dentro de literais SQL. Isso é
    importante para expressões regulares do PostgreSQL (por exemplo ``...?``),
    que não são parâmetros e não podem ser entregues ao psycopg2 como ``%s``.
    """
    if not IS_PG:
        return sql

    partes = []
    em_aspas_simples = False
    em_aspas_duplas = False
    i = 0
    while i < len(sql):
        ch = sql[i]

        if ch == "'" and not em_aspas_duplas:
            partes.append(ch)
            # SQL escapa aspas simples duplicando-as: ''.
            if em_aspas_simples and i + 1 < len(sql) and sql[i + 1] == "'":
                partes.append("'")
                i += 2
                continue
            em_aspas_simples = not em_aspas_simples
        elif ch == '"' and not em_aspas_simples:
            partes.append(ch)
            # O mesmo vale para identificadores entre aspas duplas: "".
            if em_aspas_duplas and i + 1 < len(sql) and sql[i + 1] == '"':
                partes.append('"')
                i += 2
                continue
            em_aspas_duplas = not em_aspas_duplas
        elif ch == "?" and not em_aspas_simples and not em_aspas_duplas:
            partes.append("%s")
        else:
            partes.append(ch)
        i += 1

    return "".join(partes)


def get_cursor(conn):
    if IS_PG:
        return conn.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
    return conn.cursor()


def row_to_dict(row):
    return dict(row) if row is not None else None


def _tabela_existe(cur, nome):
    if IS_PG:
        cur.execute(
            "SELECT EXISTS (SELECT FROM information_schema.tables WHERE table_name = %s)",
            (nome,),
        )
        return cur.fetchone()[0]
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (nome,))
    return cur.fetchone() is not None


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    imobilizados_ja_existia = _tabela_existe(cur, "imobilizados")

    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS itens (
                id SERIAL PRIMARY KEY,
                codigo TEXT NOT NULL,
                descricao TEXT,
                qtde TEXT,
                localizacao TEXT,
                nf_entrada TEXT,
                data_entrada TEXT,
                nf_saida TEXT,
                data_saida TEXT,
                vd_loja TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS usuarios (
                id SERIAL PRIMARY KEY,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user',
                criado_em TEXT,
                ambiente_acesso TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS movimentacoes (
                id SERIAL PRIMARY KEY,
                item_id INTEGER NOT NULL,
                tipo TEXT NOT NULL,
                quantidade TEXT,
                usuario TEXT,
                data_hora TEXT,
                observacao TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS imobilizados (
                id SERIAL PRIMARY KEY,
                codigo TEXT NOT NULL,
                descricao TEXT,
                qtde TEXT,
                localizacao TEXT,
                nf_entrada TEXT,
                data_entrada TEXT,
                nf_saida TEXT,
                data_saida TEXT,
                vd_loja TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS itens (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                descricao TEXT,
                qtde TEXT,
                localizacao TEXT,
                nf_entrada TEXT,
                data_entrada TEXT,
                nf_saida TEXT,
                data_saida TEXT,
                vd_loja TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS usuarios (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL DEFAULT 'user',
                criado_em TEXT,
                ambiente_acesso TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS movimentacoes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                item_id INTEGER NOT NULL,
                tipo TEXT NOT NULL,
                quantidade TEXT,
                usuario TEXT,
                data_hora TEXT,
                observacao TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS imobilizados (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT NOT NULL,
                descricao TEXT,
                qtde TEXT,
                localizacao TEXT,
                nf_entrada TEXT,
                data_entrada TEXT,
                nf_saida TEXT,
                data_saida TEXT,
                vd_loja TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)

    # Cadastro mestre de produtos: código de cadastro + descrição.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS produtos (
                id SERIAL PRIMARY KEY,
                codigo TEXT UNIQUE NOT NULL,
                descricao TEXT NOT NULL,
                qtde_por_loja INTEGER NOT NULL DEFAULT 1,
                custo TEXT NOT NULL DEFAULT '0.00',
                criado_por TEXT,
                criado_em TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS produtos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE NOT NULL,
                descricao TEXT NOT NULL,
                qtde_por_loja INTEGER NOT NULL DEFAULT 1,
                custo TEXT NOT NULL DEFAULT '0.00',
                criado_por TEXT,
                criado_em TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)

    conn.commit()

    # Kit padrão de loja: configuração independente usada pelo simulador de inauguração.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kit_padrao_loja (
                id SERIAL PRIMARY KEY,
                codigo TEXT,
                descricao TEXT NOT NULL,
                quantidade INTEGER NOT NULL DEFAULT 1,
                criado_por TEXT,
                criado_em TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kit_padrao_loja (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT,
                descricao TEXT NOT NULL,
                quantidade INTEGER NOT NULL DEFAULT 1,
                criado_por TEXT,
                criado_em TEXT,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
    conn.commit()

    try:
        if IS_PG:
            cur.execute("ALTER TABLE kit_padrao_loja ADD COLUMN IF NOT EXISTS site_area TEXT NOT NULL DEFAULT 'expansao'")
        else:
            cur.execute("ALTER TABLE kit_padrao_loja ADD COLUMN site_area TEXT NOT NULL DEFAULT 'expansao'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Kit personalizado por filial: quando existir, substitui o Kit padrão somente
    # para a filial informada na operação de Expedição.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kit_filial_personalizado (
                id SERIAL PRIMARY KEY,
                filial TEXT NOT NULL,
                codigo TEXT,
                descricao TEXT NOT NULL,
                quantidade INTEGER NOT NULL DEFAULT 1,
                criado_por TEXT,
                atualizado_em TEXT
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS kit_filial_personalizado (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                filial TEXT NOT NULL,
                codigo TEXT,
                descricao TEXT NOT NULL,
                quantidade INTEGER NOT NULL DEFAULT 1,
                criado_por TEXT,
                atualizado_em TEXT
            )
        """)
    try:
        cur.execute("CREATE INDEX IF NOT EXISTS idx_kit_filial_personalizado_filial ON kit_filial_personalizado (filial)")
    except Exception:
        pass
    conn.commit()

    # Auditoria de autenticação: registra sucesso, falha, bloqueio e troca de senha.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS login_eventos (
                id SERIAL PRIMARY KEY,
                username TEXT,
                ip TEXT,
                resultado TEXT NOT NULL,
                motivo TEXT,
                data_hora TEXT NOT NULL
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS login_eventos (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT,
                ip TEXT,
                resultado TEXT NOT NULL,
                motivo TEXT,
                data_hora TEXT NOT NULL
            )
        """)
    conn.commit()

    # Cadastro de filiais / destinos de equipamentos.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS filiais (
                id SERIAL PRIMARY KEY,
                codigo TEXT UNIQUE NOT NULL,
                nome TEXT,
                cidade TEXT,
                uf TEXT,
                bandeira TEXT,
                previsao_abertura TEXT,
                ativo TEXT NOT NULL DEFAULT '1',
                criado_por TEXT,
                criado_em TEXT
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS filiais (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE NOT NULL,
                nome TEXT,
                cidade TEXT,
                uf TEXT,
                bandeira TEXT,
                previsao_abertura TEXT,
                ativo TEXT NOT NULL DEFAULT '1',
                criado_por TEXT,
                criado_em TEXT
            )
        """)
    conn.commit()

    # Migração: identifica a bandeira da filial (DSP ou DPA).
    # O campo fica vazio nos registros antigos até que sejam classificados no cadastro.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE filiais ADD COLUMN IF NOT EXISTS bandeira TEXT")
        else:
            cur.execute("ALTER TABLE filiais ADD COLUMN bandeira TEXT")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração: data prevista de abertura da filial (opcional).
    try:
        if IS_PG:
            cur.execute("ALTER TABLE filiais ADD COLUMN IF NOT EXISTS previsao_abertura TEXT")
        else:
            cur.execute("ALTER TABLE filiais ADD COLUMN previsao_abertura TEXT")
        conn.commit()
    except Exception:
        conn.rollback()

    # Acompanhamento operacional de Expansão / Ampliação / Realocação.
    # A filial é a chave do acompanhamento e permite atualização por planilha.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS acompanhamento_expansao (
                id SERIAL PRIMARY KEY,
                filial TEXT UNIQUE NOT NULL,
                bandeira TEXT,
                descricao_filial TEXT,
                uf TEXT,
                projeto TEXT,
                status_filial TEXT,
                link_rede TEXT,
                mobiliario TEXT,
                enviada TEXT DEFAULT 'NAO',
                em_separacao TEXT DEFAULT 'NAO',
                equip_separado TEXT DEFAULT 'NAO',
                term_obra TEXT,
                entrada_ti TEXT,
                inauguracao TEXT,
                observacao_ti TEXT,
                atualizado_por TEXT,
                atualizado_em TEXT
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS acompanhamento_expansao (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                filial TEXT UNIQUE NOT NULL,
                bandeira TEXT,
                descricao_filial TEXT,
                uf TEXT,
                projeto TEXT,
                status_filial TEXT,
                link_rede TEXT,
                mobiliario TEXT,
                enviada TEXT DEFAULT 'NAO',
                em_separacao TEXT DEFAULT 'NAO',
                equip_separado TEXT DEFAULT 'NAO',
                term_obra TEXT,
                entrada_ti TEXT,
                inauguracao TEXT,
                observacao_ti TEXT,
                atualizado_por TEXT,
                atualizado_em TEXT
            )
        """)
    conn.commit()

    # Migração v93: flags operacionais do detalhamento do Acompanhamento.
    for coluna in ("enviada", "em_separacao", "equip_separado"):
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE acompanhamento_expansao ADD COLUMN IF NOT EXISTS {coluna} TEXT DEFAULT 'NAO'")
            else:
                cur.execute(f"ALTER TABLE acompanhamento_expansao ADD COLUMN {coluna} TEXT DEFAULT 'NAO'")
            conn.commit()
        except Exception:
            conn.rollback()

    # Migração v1.4.5: informação de Link/Rede no Acompanhamento.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE acompanhamento_expansao ADD COLUMN IF NOT EXISTS link_rede TEXT")
        else:
            cur.execute("ALTER TABLE acompanhamento_expansao ADD COLUMN link_rede TEXT")
        conn.commit()
    except Exception:
        conn.rollback()


    # Migração v1.4.6: data de Mobiliário no Acompanhamento.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE acompanhamento_expansao ADD COLUMN IF NOT EXISTS mobiliario TEXT")
        else:
            cur.execute("ALTER TABLE acompanhamento_expansao ADD COLUMN mobiliario TEXT")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração v1.4.7: renomeia o status operacional antigo.
    try:
        cur.execute("UPDATE acompanhamento_expansao SET status_filial='OBRA NÃO INICIADA' WHERE UPPER(COALESCE(status_filial,''))='OBRA NÃO PENDENTE'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Índices leves para os filtros e gráficos do dashboard.
    for nome_indice, coluna in (
        ("idx_acomp_exp_status", "status_filial"),
        ("idx_acomp_exp_projeto", "projeto"),
        ("idx_acomp_exp_bandeira", "bandeira"),
        ("idx_acomp_exp_uf", "uf"),
    ):
        try:
            cur.execute(f"CREATE INDEX IF NOT EXISTS {nome_indice} ON acompanhamento_expansao ({coluna})")
            conn.commit()
        except Exception:
            conn.rollback()

    # Base inicial enviada para o acompanhamento. A carga ocorre somente
    # quando a tabela está vazia; uploads posteriores nunca são sobrescritos.
    try:
        cur.execute("SELECT COUNT(*) FROM acompanhamento_expansao")
        qtd_acomp = cur.fetchone()[0]
        if int(qtd_acomp or 0) == 0:
            seed_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data", "acompanhamento_expansao_inicial.json")
            if os.path.exists(seed_path):
                with open(seed_path, "r", encoding="utf-8") as arq_seed:
                    seed = json.load(arq_seed)
                agora_seed = datetime.now().strftime("%Y-%m-%d %H:%M")
                valores = []
                for item in seed:
                    filial = str(item.get("FILIAL") or "").strip()
                    if not filial:
                        continue
                    valores.append((
                        filial,
                        str(item.get("BANDEIRA") or "").strip(),
                        str(item.get("DESCRIÇÃO FILIAL") or "").strip(),
                        str(item.get("UF") or "").strip(),
                        str(item.get("PROJETO") or "").strip(),
                        str(item.get("STATUS FILIAL") or "").strip(),
                        str(item.get("ENVIADA") or "NAO").strip().upper(),
                        str(item.get("EM SEPARAÇÃO") or item.get("EM SEPARACAO") or "NAO").strip().upper(),
                        str(item.get("EQUIP. SEPARADO") or item.get("EQUIP SEPARADO") or "NAO").strip().upper(),
                        str(item.get("TERM. OBRA") or "").strip(),
                        str(item.get("ENTRADA DE TI") or "").strip(),
                        str(item.get("INAUGURAÇÃO") or "").strip(),
                        str(item.get("OBSERVAÇÃO TI") or "").strip(),
                        "carga inicial",
                        agora_seed,
                    ))
                if valores:
                    cur.executemany(
                        q("INSERT INTO acompanhamento_expansao (filial,bandeira,descricao_filial,uf,projeto,status_filial,enviada,em_separacao,equip_separado,term_obra,entrada_ti,inauguracao,observacao_ti,atualizado_por,atualizado_em) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"),
                        valores,
                    )
                    conn.commit()
    except Exception:
        conn.rollback()

    # Central de Pendências e Ações — gestão operacional integrada ao Cockpit.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencias_acoes (
                id SERIAL PRIMARY KEY,
                filial TEXT,
                titulo TEXT NOT NULL,
                descricao TEXT,
                responsavel TEXT,
                prazo TEXT,
                prioridade TEXT NOT NULL DEFAULT 'MEDIA',
                status TEXT NOT NULL DEFAULT 'ABERTA',
                origem TEXT DEFAULT 'MANUAL',
                criado_por TEXT,
                criado_em TEXT NOT NULL,
                atualizado_por TEXT,
                atualizado_em TEXT NOT NULL,
                concluido_em TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencia_comentarios (
                id SERIAL PRIMARY KEY,
                pendencia_id INTEGER NOT NULL,
                comentario TEXT NOT NULL,
                usuario TEXT,
                data_hora TEXT NOT NULL
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencia_evidencias (
                id SERIAL PRIMARY KEY,
                pendencia_id INTEGER NOT NULL,
                titulo TEXT NOT NULL,
                referencia TEXT,
                arquivo_nome TEXT,
                mime_type TEXT,
                conteudo BYTEA,
                usuario TEXT,
                data_hora TEXT NOT NULL
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencias_acoes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                filial TEXT,
                titulo TEXT NOT NULL,
                descricao TEXT,
                responsavel TEXT,
                prazo TEXT,
                prioridade TEXT NOT NULL DEFAULT 'MEDIA',
                status TEXT NOT NULL DEFAULT 'ABERTA',
                origem TEXT DEFAULT 'MANUAL',
                criado_por TEXT,
                criado_em TEXT NOT NULL,
                atualizado_por TEXT,
                atualizado_em TEXT NOT NULL,
                concluido_em TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencia_comentarios (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                pendencia_id INTEGER NOT NULL,
                comentario TEXT NOT NULL,
                usuario TEXT,
                data_hora TEXT NOT NULL
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencia_evidencias (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                pendencia_id INTEGER NOT NULL,
                titulo TEXT NOT NULL,
                referencia TEXT,
                arquivo_nome TEXT,
                mime_type TEXT,
                conteudo BLOB,
                usuario TEXT,
                data_hora TEXT NOT NULL
            )
        """)
    # Auditoria de notificações automáticas. O fingerprint evita envio duplicado
    # do mesmo ciclo/canal/destinatário (inclusive resumo semanal).
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencia_notificacoes (
                id SERIAL PRIMARY KEY,
                pendencia_id INTEGER NOT NULL,
                canal TEXT NOT NULL,
                gatilho TEXT NOT NULL,
                destinatario TEXT NOT NULL,
                fingerprint TEXT UNIQUE NOT NULL,
                status TEXT NOT NULL,
                detalhe TEXT,
                enviado_em TEXT NOT NULL
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS pendencia_notificacoes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                pendencia_id INTEGER NOT NULL,
                canal TEXT NOT NULL,
                gatilho TEXT NOT NULL,
                destinatario TEXT NOT NULL,
                fingerprint TEXT UNIQUE NOT NULL,
                status TEXT NOT NULL,
                detalhe TEXT,
                enviado_em TEXT NOT NULL
            )
        """)
    conn.commit()
    for idx_sql in (
        "CREATE INDEX IF NOT EXISTS idx_pend_filial ON pendencias_acoes (filial)",
        "CREATE INDEX IF NOT EXISTS idx_pend_status ON pendencias_acoes (status)",
        "CREATE INDEX IF NOT EXISTS idx_pend_prazo ON pendencias_acoes (prazo)",
        "CREATE INDEX IF NOT EXISTS idx_pend_resp ON pendencias_acoes (responsavel)",
        "CREATE INDEX IF NOT EXISTS idx_pend_notif_pend ON pendencia_notificacoes (pendencia_id)",
        "CREATE INDEX IF NOT EXISTS idx_pend_notif_data ON pendencia_notificacoes (enviado_em)",
    ):
        try:
            cur.execute(idx_sql); conn.commit()
        except Exception:
            conn.rollback()

    # Auditoria de importações e validações de arquivos.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS importacoes (
                id SERIAL PRIMARY KEY,
                tipo TEXT NOT NULL,
                arquivo TEXT,
                total_linhas INTEGER DEFAULT 0,
                validas INTEGER DEFAULT 0,
                criadas INTEGER DEFAULT 0,
                atualizadas INTEGER DEFAULT 0,
                ignoradas INTEGER DEFAULT 0,
                usuario TEXT,
                status TEXT,
                detalhes TEXT,
                data_hora TEXT NOT NULL,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS importacoes (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tipo TEXT NOT NULL,
                arquivo TEXT,
                total_linhas INTEGER DEFAULT 0,
                validas INTEGER DEFAULT 0,
                criadas INTEGER DEFAULT 0,
                atualizadas INTEGER DEFAULT 0,
                ignoradas INTEGER DEFAULT 0,
                usuario TEXT,
                status TEXT,
                detalhes TEXT,
                data_hora TEXT NOT NULL,
                site_area TEXT NOT NULL DEFAULT 'expansao'
            )
        """)
    conn.commit()

    # Configurações persistentes do sistema. A meta de lojas usada na simulação
    # fica aqui para que Dashboard, relatórios e Loja 3D usem o mesmo valor.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS configuracoes (
                chave TEXT PRIMARY KEY,
                valor TEXT NOT NULL,
                atualizado_por TEXT,
                atualizado_em TEXT
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS configuracoes (
                chave TEXT PRIMARY KEY,
                valor TEXT NOT NULL,
                atualizado_por TEXT,
                atualizado_em TEXT
            )
        """)
    conn.commit()
    cur.execute(q("SELECT valor FROM configuracoes WHERE chave = ?"), ("meta_lojas_expansao",))
    if cur.fetchone() is None:
        cur.execute(
            q("INSERT INTO configuracoes (chave, valor, atualizado_por, atualizado_em) VALUES (?, ?, ?, ?)"),
            ("meta_lojas_expansao", "10", "sistema", datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        conn.commit()

    # Na primeira execução, carrega o kit padrão informado para uma loja.
    cur.execute("SELECT COUNT(*) FROM kit_padrao_loja")
    if cur.fetchone()[0] == 0:
        kit_inicial = [
            (None, "Micro Dell", 14),
            (None, "Monitores", 13),
            (None, "Scanner com fio", 12),
            (None, "Scanner sem fio", 1),
            (None, "Impressora Epson", 5),
            (None, "Impressora i9", 1),
            (None, "Impressora L42", 1),
            (None, "Impressora Lexmark", 1),
            (None, "Teclado", 9),
            (None, "Mouse", 9),
            (None, "Gaveta", 4),
            (None, "Pinpad", 4),
            (None, "Tira-teima", 1),
            (None, "Teclado TEC55", 4),
            (None, "Display tela cliente", 4),
            (None, "Kit coletor (coletor, bandoleira e capa)", 1),
            (None, "Kit AP (AP e POE)", 1),
            (None, "Firewall", 1),
            (None, "Headset", 1),
            (None, "Switch", 1),
            (None, "Rack", 1),
            (None, "ATA", 1),
            (None, "VOIP", 1),
            (None, "Telefone sem fio", 1),
        ]
        agora_kit = datetime.now().strftime("%Y-%m-%d %H:%M")
        cur.executemany(
            q("INSERT INTO kit_padrao_loja (codigo, descricao, quantidade, criado_por, criado_em, site_area) VALUES (?, ?, ?, ?, ?, ?)"),
            [(codigo, descricao, quantidade, "sistema", agora_kit, "expansao") for codigo, descricao, quantidade in kit_inicial],
        )
        conn.commit()

    # Migração: quantidade necessária de cada produto para montar uma loja completa.
    # Produtos existentes recebem 1 como padrão e podem ser ajustados no cadastro.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE produtos ADD COLUMN IF NOT EXISTS qtde_por_loja INTEGER NOT NULL DEFAULT 1")
        else:
            cur.execute("ALTER TABLE produtos ADD COLUMN qtde_por_loja INTEGER NOT NULL DEFAULT 1")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração: custo unitário de cada produto para o módulo de Orçamento.
    # Mantemos como texto decimal canônico para preservar centavos de forma igual
    # no SQLite local e no PostgreSQL/Neon.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE produtos ADD COLUMN IF NOT EXISTS custo TEXT NOT NULL DEFAULT '0.00'")
        else:
            cur.execute("ALTER TABLE produtos ADD COLUMN custo TEXT NOT NULL DEFAULT '0.00'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Valor consolidado disponível na PEPI. O orçamento começa zerado e somente
    # o Administrador pode informar/alterar esse valor pela aplicação.
    cur.execute(q("SELECT valor FROM configuracoes WHERE chave = ?"), ("orcamento_pepi_consolidado",))
    if cur.fetchone() is None:
        cur.execute(
            q("INSERT INTO configuracoes (chave, valor, atualizado_por, atualizado_em) VALUES (?, ?, ?, ?)"),
            ("orcamento_pepi_consolidado", "0.00", "sistema", datetime.now().strftime("%Y-%m-%d %H:%M")),
        )
        conn.commit()

    # Migração: adiciona as colunas novas em bancos que já existiam antes
    # (sem apagar nenhum dado já cadastrado).
    novas_colunas = [
        ("local", "TEXT"),
        ("armazenagem", "TEXT"),
        ("status", "TEXT"),
        ("nro_imobilizado", "TEXT"),
        ("nro_serie", "TEXT"),
        ("nro_patrimonio", "TEXT"),
        ("tipo_estoque", "TEXT"),
        ("criado_por", "TEXT"),
        ("atualizado_por", "TEXT"),
        ("atualizado_em", "TEXT"),
        ("pedido", "TEXT"),
        ("val_aquis", "TEXT"),
        ("chamado", "TEXT"),
        ("filial_destino", "TEXT"),
        # Estoque CD v1.8.0 — endereçamento e rastreabilidade operacional.
        ("endereco_rua", "TEXT"),
        ("endereco_corredor", "TEXT"),
        ("endereco_prateleira", "TEXT"),
        ("endereco_posicao", "TEXT"),
        ("fornecedor", "TEXT"),
        ("codigo_barras", "TEXT"),
        ("lote_recebimento", "TEXT"),
        ("recebimento_responsavel", "TEXT"),
    ]
    for coluna, tipo in novas_colunas:
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE itens ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
            else:
                cur.execute(f"ALTER TABLE itens ADD COLUMN {coluna} {tipo}")
            conn.commit()
        except Exception:
            conn.rollback()  # coluna já existe (comum no SQLite, que não tem "IF NOT EXISTS")

    # Migração: coluna que obriga o usuário a trocar a senha no primeiro acesso.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS precisa_trocar_senha TEXT DEFAULT '0'")
        else:
            cur.execute("ALTER TABLE usuarios ADD COLUMN precisa_trocar_senha TEXT DEFAULT '0'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração MFA/TOTP: compatível com Microsoft Authenticator e Google Authenticator.
    mfa_colunas = [
        ("mfa_enabled", "TEXT DEFAULT '0'"),
        ("mfa_secret", "TEXT"),
        ("mfa_recovery_codes", "TEXT"),
        ("mfa_configurado_em", "TEXT"),
    ]
    for coluna, tipo in mfa_colunas:
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
            else:
                cur.execute(f"ALTER TABLE usuarios ADD COLUMN {coluna} {tipo}")
            conn.commit()
        except Exception:
            conn.rollback()

    # Migração v1.6.0: ambiente de acesso do usuário. Usuários existentes
    # permanecem na Expansão; administradores passam a ter acesso aos dois.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS ambiente_acesso TEXT DEFAULT 'expansao'")
            cur.execute("UPDATE usuarios SET ambiente_acesso='ambos' WHERE role='admin' AND COALESCE(ambiente_acesso,'expansao')='expansao'")
        else:
            cur.execute("ALTER TABLE usuarios ADD COLUMN ambiente_acesso TEXT DEFAULT 'expansao'")
            cur.execute("UPDATE usuarios SET ambiente_acesso='ambos' WHERE role='admin' AND COALESCE(ambiente_acesso,'expansao')='expansao'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração v102: contatos utilizados pelos alertas automáticos de pendências.
    for coluna, tipo in (("email", "TEXT"), ("whatsapp", "TEXT")):
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
            else:
                cur.execute(f"ALTER TABLE usuarios ADD COLUMN {coluna} {tipo}")
            conn.commit()
        except Exception:
            conn.rollback()

    # Migração v1.6.0: isolamento lógico entre Expansão e Estoque CD.
    for tabela in ("itens", "imobilizados", "produtos", "importacoes"):
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE {tabela} ADD COLUMN IF NOT EXISTS site_area TEXT NOT NULL DEFAULT 'expansao'")
            else:
                cur.execute(f"ALTER TABLE {tabela} ADD COLUMN site_area TEXT NOT NULL DEFAULT 'expansao'")
            conn.commit()
        except Exception:
            conn.rollback()

    # Normalização v1.6.5: todo o legado anterior à separação pertence à Expansão.
    # Também corrige grafias antigas/alternativas para impedir que dados válidos
    # desapareçam quando as consultas usam o identificador canônico "expansao".
    for tabela in ("itens", "imobilizados", "produtos", "movimentacoes", "kit_padrao_loja", "importacoes"):
        try:
            cur.execute(f"UPDATE {tabela} SET site_area='expansao' WHERE site_area IS NULL OR TRIM(site_area)='' OR LOWER(TRIM(site_area)) IN ('expansao','expansão','expansion')")
            cur.execute(f"UPDATE {tabela} SET site_area='estoque_cd' WHERE LOWER(TRIM(site_area)) IN ('estoque cd','estoque-cd','cd','estoque_cd')")
            conn.commit()
        except Exception:
            conn.rollback()

    # O código do produto pode se repetir em ambientes diferentes.
    if IS_PG:
        try:
            cur.execute("ALTER TABLE produtos DROP CONSTRAINT IF EXISTS produtos_codigo_key")
            cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS ux_produtos_site_codigo ON produtos(site_area, codigo)")
            conn.commit()
        except Exception:
            conn.rollback()
    else:
        # SQLite: migra a UNIQUE global de codigo para UNIQUE (site_area, codigo),
        # permitindo que Expansão e CD tenham catálogos independentes.
        try:
            indices_prod = cur.execute("PRAGMA index_list('produtos')").fetchall()
            tem_unique_global = any((len(r) > 2 and int(r[2] or 0) == 1) for r in indices_prod)
            if tem_unique_global:
                cur.execute("ALTER TABLE produtos RENAME TO produtos_old_v160")
                cur.execute("""CREATE TABLE produtos (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    codigo TEXT NOT NULL,
                    descricao TEXT NOT NULL,
                    qtde_por_loja INTEGER NOT NULL DEFAULT 1,
                    custo TEXT NOT NULL DEFAULT '0.00',
                    criado_por TEXT,
                    criado_em TEXT,
                    site_area TEXT NOT NULL DEFAULT 'expansao'
                )""")
                cur.execute("""INSERT INTO produtos (id,codigo,descricao,qtde_por_loja,custo,criado_por,criado_em,site_area)
                               SELECT id,codigo,descricao,qtde_por_loja,custo,criado_por,criado_em,COALESCE(site_area,'expansao')
                               FROM produtos_old_v160""")
                cur.execute("DROP TABLE produtos_old_v160")
                cur.execute("CREATE UNIQUE INDEX IF NOT EXISTS ux_produtos_site_codigo ON produtos(site_area, codigo)")
                conn.commit()
        except Exception:
            conn.rollback()

    # Migração: as mesmas colunas extras dos itens, também na tabela de imobilizados.
    colunas_imobilizados = novas_colunas + [
        ("enviado_estoque_por", "TEXT"),
        ("enviado_estoque_em", "TEXT"),
    ]
    for coluna, tipo in colunas_imobilizados:
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE imobilizados ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
            else:
                cur.execute(f"ALTER TABLE imobilizados ADD COLUMN {coluna} {tipo}")
            conn.commit()
        except Exception:
            conn.rollback()

    # Migração v1.6.0: ambiente também na auditoria de movimentações.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE movimentacoes ADD COLUMN IF NOT EXISTS site_area TEXT NOT NULL DEFAULT 'expansao'")
        else:
            cur.execute("ALTER TABLE movimentacoes ADD COLUMN site_area TEXT NOT NULL DEFAULT 'expansao'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração: coluna que indica se a movimentação é do Estoque ou do Imobilizado.
    try:
        if IS_PG:
            cur.execute("ALTER TABLE movimentacoes ADD COLUMN IF NOT EXISTS tabela TEXT DEFAULT 'itens'")
        else:
            cur.execute("ALTER TABLE movimentacoes ADD COLUMN tabela TEXT DEFAULT 'itens'")
        conn.commit()
    except Exception:
        conn.rollback()

    # Migração v1.8.0 — metadados operacionais do Estoque CD.
    # Produtos passam a permitir estoque mínimo e código de barras. Movimentações
    # recebem origem/destino/documento para suportar recebimentos, transferências,
    # inventário e relatórios sem depender de texto livre.
    for coluna, tipo in (
        ("estoque_minimo", "INTEGER NOT NULL DEFAULT 0"),
        ("estoque_ideal", "INTEGER NOT NULL DEFAULT 0"),
        ("codigo_barras", "TEXT"),
    ):
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE produtos ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
            else:
                cur.execute(f"ALTER TABLE produtos ADD COLUMN {coluna} {tipo}")
            conn.commit()
        except Exception:
            conn.rollback()

    for coluna, tipo in (
        ("local_origem", "TEXT"),
        ("local_destino", "TEXT"),
        ("nf_documento", "TEXT"),
        ("fornecedor", "TEXT"),
        ("responsavel", "TEXT"),
        ("referencia", "TEXT"),
    ):
        try:
            if IS_PG:
                cur.execute(f"ALTER TABLE movimentacoes ADD COLUMN IF NOT EXISTS {coluna} {tipo}")
            else:
                cur.execute(f"ALTER TABLE movimentacoes ADD COLUMN {coluna} {tipo}")
            conn.commit()
        except Exception:
            conn.rollback()

    # Inventários do CD ficam em tabelas próprias e sempre carregam site_area,
    # preservando a separação lógica com a Expansão.
    if IS_PG:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS inventarios_cd (
                id SERIAL PRIMARY KEY,
                local TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'CONCLUIDO',
                iniciado_por TEXT,
                iniciado_em TEXT,
                concluido_por TEXT,
                concluido_em TEXT,
                observacao TEXT,
                divergencias INTEGER NOT NULL DEFAULT 0,
                ajustado TEXT NOT NULL DEFAULT '0',
                site_area TEXT NOT NULL DEFAULT 'estoque_cd'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS inventario_itens_cd (
                id SERIAL PRIMARY KEY,
                inventario_id INTEGER NOT NULL,
                codigo TEXT NOT NULL,
                descricao TEXT,
                esperado INTEGER NOT NULL DEFAULT 0,
                contado INTEGER NOT NULL DEFAULT 0,
                diferenca INTEGER NOT NULL DEFAULT 0,
                resultado TEXT,
                ajustado TEXT NOT NULL DEFAULT '0',
                atualizado_por TEXT,
                atualizado_em TEXT,
                site_area TEXT NOT NULL DEFAULT 'estoque_cd'
            )
        """)
    else:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS inventarios_cd (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                local TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'CONCLUIDO',
                iniciado_por TEXT,
                iniciado_em TEXT,
                concluido_por TEXT,
                concluido_em TEXT,
                observacao TEXT,
                divergencias INTEGER NOT NULL DEFAULT 0,
                ajustado TEXT NOT NULL DEFAULT '0',
                site_area TEXT NOT NULL DEFAULT 'estoque_cd'
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS inventario_itens_cd (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                inventario_id INTEGER NOT NULL,
                codigo TEXT NOT NULL,
                descricao TEXT,
                esperado INTEGER NOT NULL DEFAULT 0,
                contado INTEGER NOT NULL DEFAULT 0,
                diferenca INTEGER NOT NULL DEFAULT 0,
                resultado TEXT,
                ajustado TEXT NOT NULL DEFAULT '0',
                atualizado_por TEXT,
                atualizado_em TEXT,
                site_area TEXT NOT NULL DEFAULT 'estoque_cd'
            )
        """)
    conn.commit()
    for sql_idx in (
        "CREATE INDEX IF NOT EXISTS idx_itens_site_local_codigo ON itens(site_area, local, codigo)",
        "CREATE INDEX IF NOT EXISTS idx_mov_site_data_tipo ON movimentacoes(site_area, data_hora, tipo)",
        "CREATE INDEX IF NOT EXISTS idx_inv_cd_site_local ON inventarios_cd(site_area, local)",
    ):
        try:
            cur.execute(sql_idx)
            conn.commit()
        except Exception:
            conn.rollback()

    # Migração ÚNICA: na primeira vez que a tabela "imobilizados" é criada,
    # move para lá tudo o que já estava cadastrado em "itens" (Estoque) até
    # então — porque esses dados representam registros de Imobilizado, não
    # movimentações reais de estoque.
    if not imobilizados_ja_existia:
        cur.execute("SELECT COUNT(*) FROM itens")
        total_itens_existentes = cur.fetchone()[0]
        if total_itens_existentes > 0:
            campos_copia = ["id", "codigo", "descricao", "qtde", "localizacao", "nf_entrada",
                             "data_entrada", "nf_saida", "data_saida", "vd_loja",
                             "local", "armazenagem", "status", "nro_imobilizado",
                             "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
                             "atualizado_por", "atualizado_em", "pedido", "val_aquis", "chamado",
                             "filial_destino"]
            colunas_str = ", ".join(campos_copia)
            if IS_PG:
                cur.execute(f"INSERT INTO imobilizados ({colunas_str}) SELECT {colunas_str} FROM itens")
                cur.execute("SELECT setval(pg_get_serial_sequence('imobilizados','id'), "
                            "(SELECT COALESCE(MAX(id), 1) FROM imobilizados))")
            else:
                cur.execute(f"INSERT INTO imobilizados ({colunas_str}) SELECT {colunas_str} FROM itens")
            cur.execute(q("UPDATE movimentacoes SET tabela = 'imobilizados' WHERE item_id IN "
                          f"(SELECT id FROM itens)"))
            cur.execute(q("DELETE FROM itens WHERE site_area = ?"), (get_site_area(),))
            conn.commit()
            print(f"[migração] {total_itens_existentes} registro(s) movido(s) de Estoque para Imobilizados "
                  f"(cadastro único, executado automaticamente).")

    # Índices para acelerar filtros, buscas e dashboards em bases maiores.
    indices = [
        "CREATE INDEX IF NOT EXISTS idx_itens_codigo ON itens(codigo)",
        "CREATE INDEX IF NOT EXISTS idx_itens_site_codigo ON itens(site_area, codigo)",
        "CREATE INDEX IF NOT EXISTS idx_itens_tipo ON itens(tipo_estoque)",
        "CREATE INDEX IF NOT EXISTS idx_itens_filial ON itens(filial_destino)",
        "CREATE INDEX IF NOT EXISTS idx_itens_site_filial ON itens(site_area, filial_destino)",
        "CREATE INDEX IF NOT EXISTS idx_imob_codigo ON imobilizados(codigo)",
        "CREATE INDEX IF NOT EXISTS idx_imob_site_codigo ON imobilizados(site_area, codigo)",
        "CREATE INDEX IF NOT EXISTS idx_imob_filial ON imobilizados(filial_destino)",
        "CREATE INDEX IF NOT EXISTS idx_imob_site_filial ON imobilizados(site_area, filial_destino)",
        "CREATE INDEX IF NOT EXISTS idx_mov_site_data ON movimentacoes(site_area, data_hora)",
        "CREATE INDEX IF NOT EXISTS idx_filiais_status ON filiais(ativo)",
        "CREATE INDEX IF NOT EXISTS idx_filiais_uf ON filiais(uf)",
        "CREATE INDEX IF NOT EXISTS idx_filiais_previsao ON filiais(previsao_abertura)",
        "CREATE INDEX IF NOT EXISTS idx_mov_data ON movimentacoes(data_hora)",
        "CREATE INDEX IF NOT EXISTS idx_import_data ON importacoes(data_hora)",
        "CREATE INDEX IF NOT EXISTS idx_login_user_resultado ON login_eventos(username, resultado, data_hora)",
    ]
    for sql_idx in indices:
        try:
            cur.execute(sql_idx)
            conn.commit()
        except Exception:
            conn.rollback()

    # Cria o primeiro usuário administrador automaticamente, se ainda
    # não existir nenhum usuário cadastrado.
    cur.execute("SELECT COUNT(*) FROM usuarios")
    row = cur.fetchone()
    total = row[0]
    if total == 0:
        admin_user = os.environ.get("ADMIN_USER", "admin")
        admin_pass = os.environ.get("ADMIN_PASS", "").strip()
        if not admin_pass and IS_PG:
            cur.close()
            conn.close()
            raise RuntimeError(
                "Banco PostgreSQL vazio e ADMIN_PASS não foi definido. "
                "Cadastre uma senha inicial segura nas variáveis de ambiente antes do primeiro deploy."
            )
        if not admin_pass:
            admin_pass = "admin123"  # somente ambiente local/SQLite
        cur.execute(
            q("INSERT INTO usuarios (username, password_hash, role, criado_em, ambiente_acesso) VALUES (?, ?, ?, ?, ?)"),
            (admin_user, generate_password_hash(admin_pass), "admin", datetime.now().isoformat(), "ambos"),
        )
        conn.commit()
        print(f"[setup] Usuário administrador criado: '{admin_user}'. "
              f"{'(senha definida por ADMIN_PASS)' if os.environ.get('ADMIN_PASS') else '(senha local padrão admin123 — troque assim que possível!)'}")

    cur.close()
    conn.close()


# ---------------------------------------------------------------------
# Produtos (cadastro mestre)
# ---------------------------------------------------------------------

def _chave_codigo_natural(valor):
    """Ordena códigos como 1, 2, 3, 10 (e também códigos alfanuméricos)."""
    partes = re.split(r"(\d+)", str(valor or "").strip().lower())
    return [int(p) if p.isdigit() else p for p in partes]

def listar_produtos():
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM produtos WHERE site_area = ?"), (get_site_area(),))
    rows = cur.fetchall(); result = [dict(r) for r in rows]
    result.sort(key=lambda item: _chave_codigo_natural(item.get("codigo")))
    cur.close(); conn.close(); return result

def buscar_produto_por_codigo(codigo):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM produtos WHERE codigo = ? AND site_area = ?"), (codigo, get_site_area()))
    row = cur.fetchone(); result = dict(row) if row else None
    cur.close(); conn.close(); return result

def criar_produto(codigo, descricao, qtde_por_loja, custo, usuario, estoque_minimo=0, estoque_ideal=0, codigo_barras=""):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        campos="codigo, descricao, qtde_por_loja, custo, criado_por, criado_em, estoque_minimo, estoque_ideal, codigo_barras, site_area"
        vals=(codigo, descricao, qtde_por_loja, custo, usuario, agora, int(estoque_minimo or 0), int(estoque_ideal or 0), str(codigo_barras or "").strip(), get_site_area())
        if IS_PG:
            cur.execute(q(f"INSERT INTO produtos ({campos}) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?) RETURNING id"), vals)
            new_id = cur.fetchone()["id"]
        else:
            cur.execute(q(f"INSERT INTO produtos ({campos}) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"), vals)
            new_id = cur.lastrowid
        conn.commit(); return new_id
    except Exception:
        conn.rollback(); raise
    finally:
        cur.close(); conn.close()

def atualizar_produto(produto_id, codigo, descricao, qtde_por_loja, custo, estoque_minimo=None, estoque_ideal=None, codigo_barras=None):
    conn = get_conn(); cur = get_cursor(conn)
    if estoque_minimo is None and estoque_ideal is None and codigo_barras is None:
        cur.execute(q("UPDATE produtos SET codigo = ?, descricao = ?, qtde_por_loja = ?, custo = ? WHERE id = ? AND site_area = ?"),
                    (codigo, descricao, qtde_por_loja, custo, produto_id, get_site_area()))
    else:
        cur.execute(q("UPDATE produtos SET codigo = ?, descricao = ?, qtde_por_loja = ?, custo = ?, estoque_minimo = ?, estoque_ideal = ?, codigo_barras = ? WHERE id = ? AND site_area = ?"),
                    (codigo, descricao, qtde_por_loja, custo, int(estoque_minimo or 0), int(estoque_ideal or 0), str(codigo_barras or "").strip(), produto_id, get_site_area()))
    ok = cur.rowcount > 0; conn.commit(); cur.close(); conn.close(); return ok

def excluir_produto(produto_id):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("DELETE FROM produtos WHERE id = ? AND site_area = ?"), (produto_id, get_site_area()))
    ok = cur.rowcount > 0; conn.commit(); cur.close(); conn.close(); return ok


# ---------------------------------------------------------------------
# Configurações do sistema
# ---------------------------------------------------------------------

def obter_configuracao(chave, padrao=None):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT valor FROM configuracoes WHERE chave = ?"), (chave,))
    row = cur.fetchone()
    if row is None:
        valor = padrao
    elif isinstance(row, dict):
        valor = row.get("valor", padrao)
    else:
        try:
            valor = row["valor"]
        except Exception:
            valor = row[0]
    cur.close(); conn.close(); return valor

def salvar_configuracao(chave, valor, usuario=None):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    cur.execute(q("SELECT chave FROM configuracoes WHERE chave = ?"), (chave,))
    existe = cur.fetchone() is not None
    if existe:
        cur.execute(q("UPDATE configuracoes SET valor = ?, atualizado_por = ?, atualizado_em = ? WHERE chave = ?"),
                    (str(valor), usuario, agora, chave))
    else:
        cur.execute(q("INSERT INTO configuracoes (chave, valor, atualizado_por, atualizado_em) VALUES (?, ?, ?, ?)"),
                    (chave, str(valor), usuario, agora))
    conn.commit(); cur.close(); conn.close(); return True

def obter_meta_lojas_expansao():
    try:
        valor = int(obter_configuracao("meta_lojas_expansao", "10") or 10)
    except (TypeError, ValueError):
        valor = 10
    return max(1, min(valor, 999))

def salvar_meta_lojas_expansao(valor, usuario=None):
    valor = max(1, min(int(valor), 999))
    salvar_configuracao("meta_lojas_expansao", valor, usuario)
    return valor


def obter_orcamento_pepi_consolidado():
    return str(obter_configuracao("orcamento_pepi_consolidado", "0.00") or "0.00")

def salvar_orcamento_pepi_consolidado(valor, usuario=None):
    salvar_configuracao("orcamento_pepi_consolidado", valor, usuario)
    return str(valor)


# ---------------------------------------------------------------------
# Kit padrão de loja
# ---------------------------------------------------------------------

def listar_kit_padrao_loja():
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM kit_padrao_loja WHERE site_area = ? ORDER BY id"), (get_site_area(),))
    rows = [dict(r) for r in cur.fetchall()]
    cur.close(); conn.close(); return rows

def buscar_item_kit(item_id):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM kit_padrao_loja WHERE id = ? AND site_area = ?"), (item_id, get_site_area()))
    row = cur.fetchone(); result = dict(row) if row else None
    cur.close(); conn.close(); return result

def criar_item_kit(codigo, descricao, quantidade, usuario):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    vals=(codigo or None, descricao, quantidade, usuario, agora, get_site_area())
    if IS_PG:
        cur.execute(q("INSERT INTO kit_padrao_loja (codigo, descricao, quantidade, criado_por, criado_em, site_area) VALUES (?, ?, ?, ?, ?, ?) RETURNING id"), vals)
        novo_id = cur.fetchone()["id"]
    else:
        cur.execute(q("INSERT INTO kit_padrao_loja (codigo, descricao, quantidade, criado_por, criado_em, site_area) VALUES (?, ?, ?, ?, ?, ?)"), vals)
        novo_id = cur.lastrowid
    conn.commit(); cur.close(); conn.close(); return novo_id

def atualizar_item_kit(item_id, codigo, descricao, quantidade):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("UPDATE kit_padrao_loja SET codigo = ?, descricao = ?, quantidade = ? WHERE id = ? AND site_area = ?"),
                (codigo or None, descricao, quantidade, item_id, get_site_area()))
    ok = cur.rowcount > 0; conn.commit(); cur.close(); conn.close(); return ok

def excluir_item_kit(item_id):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("DELETE FROM kit_padrao_loja WHERE id = ? AND site_area = ?"), (item_id, get_site_area()))
    ok = cur.rowcount > 0; conn.commit(); cur.close(); conn.close(); return ok


def listar_kit_filial_personalizado(codigo_filial):
    codigo_filial = str(codigo_filial or "").strip()
    if not codigo_filial:
        return []
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM kit_filial_personalizado WHERE filial = ? ORDER BY id"), (codigo_filial,))
    rows = [dict(r) for r in cur.fetchall()]
    cur.close(); conn.close(); return rows

def listar_todos_kits_filiais_personalizados():
    """Carrega todas as personalizações de Kit em uma única consulta.

    Usado pela Central de Expedição para evitar abrir uma conexão/consulta por
    filial durante a montagem da fila.
    """
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM kit_filial_personalizado ORDER BY filial, id"))
    grupos = {}
    for row in cur.fetchall():
        item = dict(row)
        filial = str(item.get("filial") or "").strip()
        if filial:
            grupos.setdefault(filial, []).append(item)
    cur.close(); conn.close(); return grupos

def salvar_kit_filial_personalizado(codigo_filial, itens, usuario=None):
    codigo_filial = str(codigo_filial or "").strip()
    if not codigo_filial:
        raise ValueError("Filial não informada.")
    itens = list(itens or [])
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        cur.execute(q("DELETE FROM kit_filial_personalizado WHERE filial = ?"), (codigo_filial,))
        for item in itens:
            codigo = str((item or {}).get("codigo") or "").strip() or None
            descricao = str((item or {}).get("descricao") or "").strip()
            try:
                quantidade = int(float((item or {}).get("quantidade") or 0))
            except (TypeError, ValueError):
                quantidade = 0
            if not descricao or quantidade <= 0:
                continue
            cur.execute(q("INSERT INTO kit_filial_personalizado (filial, codigo, descricao, quantidade, criado_por, atualizado_em) VALUES (?, ?, ?, ?, ?, ?)"),
                        (codigo_filial, codigo, descricao, quantidade, usuario, agora))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()
    return listar_kit_filial_personalizado(codigo_filial)

def excluir_kit_filial_personalizado(codigo_filial):
    codigo_filial = str(codigo_filial or "").strip()
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("DELETE FROM kit_filial_personalizado WHERE filial = ?"), (codigo_filial,))
    removidos = cur.rowcount
    conn.commit(); cur.close(); conn.close(); return removidos


def obter_dashboard_compacto(limite_movs=20):
    """Retorna somente os dados necessários ao Dashboard.

    Agrupa o Estoque por código/descrição/finalidade para evitar enviar milhares
    de linhas individuais ao navegador e busca as referências das movimentações
    em lote. Funciona em SQLite e PostgreSQL.
    """
    def qtd_num(valor):
        try:
            return int(float(valor or 0))
        except (TypeError, ValueError):
            return 0

    conn = get_conn()
    cur = get_cursor(conn)
    try:
        # O agrupamento acontece no banco para não transferir milhares de linhas.
        if IS_PG:
            qtd_sql = ("CASE WHEN TRIM(COALESCE(qtde,'')) ~ '^[0-9]+([.][0-9]+){0,1}$' "
                       "THEN CAST(qtde AS NUMERIC) ELSE 0 END")
        else:
            qtd_sql = "CAST(COALESCE(NULLIF(TRIM(qtde),''),'0') AS NUMERIC)"
        cur.execute(
            q("SELECT codigo, descricao, tipo_estoque, "
              f"SUM({qtd_sql}) AS qtde FROM itens WHERE site_area = ? "
              "GROUP BY codigo, descricao, tipo_estoque"),
            (get_site_area(),)
        )
        itens = []
        total_estoque = 0
        for row in cur.fetchall():
            d = dict(row)
            qtd = qtd_num(d.get("qtde"))
            if qtd > 0:
                itens.append({
                    "codigo": str(d.get("codigo") or "").strip(),
                    "descricao": str(d.get("descricao") or "").strip(),
                    "tipo_estoque": str(d.get("tipo_estoque") or "").strip(),
                    "qtde": qtd,
                })
                total_estoque += qtd

        # Imobilizados: o Dashboard precisa somente do total de unidades.
        cur.execute(q(f"SELECT SUM({qtd_sql}) AS total FROM imobilizados WHERE site_area = ?"), (get_site_area(),))
        imobilizados_total = qtd_num(dict(cur.fetchone()).get("total"))

        # Produtos: somente código e descrição são usados nos tooltips/flyouts.
        cur.execute(q("SELECT codigo, descricao FROM produtos WHERE site_area = ? ORDER BY id"), (get_site_area(),))
        produtos = [dict(r) for r in cur.fetchall()]
        produtos_total = len(produtos)

        # Kit padrão usado na simulação da meta.
        cur.execute(q("SELECT id, codigo, descricao, quantidade FROM kit_padrao_loja WHERE site_area = ? ORDER BY id"), (get_site_area(),))
        kit = [dict(r) for r in cur.fetchall()]

        # Para a visão executiva bastam as filiais que ainda serão inauguradas.
        cur.execute("SELECT id, codigo, nome, uf, ativo, previsao_abertura FROM filiais WHERE ativo = 'inaugurar' ORDER BY codigo")
        filiais = [dict(r) for r in cur.fetchall()]
        cur.execute("SELECT COUNT(*) AS total FROM filiais WHERE ativo = '1'")
        filiais_ativas = int(dict(cur.fetchone()).get("total") or 0)

        # Meta e último backup. A Expansão preserva as chaves históricas; o CD
        # possui chaves próprias para não exibir backup de outro ambiente.
        if get_site_area() == "estoque_cd":
            backup_keys = ("ultimo_backup_usuario_estoque_cd", "ultimo_backup_datahora_estoque_cd", "ultimo_backup_arquivo_estoque_cd")
        else:
            backup_keys = ("ultimo_backup_usuario", "ultimo_backup_datahora", "ultimo_backup_arquivo")
        chaves = ("meta_lojas_expansao",) + backup_keys
        cur.execute(q("SELECT chave, valor FROM configuracoes WHERE chave IN (?, ?, ?, ?)"), chaves)
        configs = {str(dict(r).get("chave")): dict(r).get("valor") for r in cur.fetchall()}
        try:
            meta_lojas = max(1, min(int(configs.get("meta_lojas_expansao") or 10), 999))
        except (TypeError, ValueError):
            meta_lojas = 10
        ultimo_backup = None
        if configs.get(backup_keys[1]):
            ultimo_backup = {
                "usuario": configs.get(backup_keys[0]) or "-",
                "data_hora": configs.get(backup_keys[1]),
                "arquivo": configs.get(backup_keys[2]) or "",
            }

        # Últimas movimentações e referências somente dos IDs necessários.
        limite_movs = max(1, min(int(limite_movs or 20), 100))
        cur.execute(q("SELECT * FROM movimentacoes WHERE site_area = ? ORDER BY id DESC LIMIT ?"), (get_site_area(), limite_movs))
        movs = [dict(r) for r in cur.fetchall()]
        ids_itens = sorted({int(m.get("item_id")) for m in movs if (m.get("tabela") or "itens") == "itens" and m.get("item_id") is not None})
        ids_imob = sorted({int(m.get("item_id")) for m in movs if m.get("tabela") == "imobilizados" and m.get("item_id") is not None})

        refs_itens = {}
        refs_imob = {}
        if ids_itens:
            ph = ",".join(["?"] * len(ids_itens))
            cur.execute(q(f"SELECT id, codigo, descricao FROM itens WHERE id IN ({ph}) AND site_area = ?"), tuple(ids_itens) + (get_site_area(),))
            refs_itens = {str(dict(r).get("id")): dict(r) for r in cur.fetchall()}
        if ids_imob:
            ph = ",".join(["?"] * len(ids_imob))
            cur.execute(q(f"SELECT id, codigo, descricao FROM imobilizados WHERE id IN ({ph}) AND site_area = ?"), tuple(ids_imob) + (get_site_area(),))
            refs_imob = {str(dict(r).get("id")): dict(r) for r in cur.fetchall()}

        for m in movs:
            tabela = m.get("tabela") or "itens"
            if tabela == "sistema":
                m["codigo"] = "META LOJAS"
                m["descricao"] = "Meta do lote de inauguração"
            else:
                ref = (refs_imob if tabela == "imobilizados" else refs_itens).get(str(m.get("item_id")), {})
                m["codigo"] = ref.get("codigo", "")
                m["descricao"] = ref.get("descricao", "")

        return {
            "itens": itens,
            "estoque_total": total_estoque,
            "imobilizados_total": imobilizados_total,
            "produtos": produtos,
            "produtos_total": produtos_total,
            "kit": kit,
            "filiais": filiais,
            "filiais_ativas": filiais_ativas,
            "meta_lojas": meta_lojas,
            "movimentacoes": movs,
            "ultimo_backup": ultimo_backup,
        }
    finally:
        cur.close()
        conn.close()


# ---------------------------------------------------------------------
# Itens
# ---------------------------------------------------------------------

def listar_itens():
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM itens WHERE site_area = ? ORDER BY id"), (get_site_area(),))
    linhas = cur.fetchall()
    itens = [dict(r) for r in linhas]
    cur.close(); conn.close(); return itens


def criar_item(dados):
    conn = get_conn()
    cur = get_cursor(conn)
    campos = ["codigo", "descricao", "qtde", "localizacao", "nf_entrada",
              "data_entrada", "nf_saida", "data_saida", "vd_loja",
              "local", "armazenagem", "status", "nro_imobilizado",
              "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
              "pedido", "val_aquis", "chamado", "filial_destino",
              "endereco_rua", "endereco_corredor", "endereco_prateleira", "endereco_posicao",
              "fornecedor", "codigo_barras", "lote_recebimento", "recebimento_responsavel",
              "site_area"]
    valores = [dados.get(c, "") for c in campos[:-1]] + [get_site_area()]

    if IS_PG:
        cur.execute(
            q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))}) RETURNING id"),
            valores,
        )
        novo_id = cur.fetchone()["id"]
    else:
        cur.execute(
            q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})"),
            valores,
        )
        novo_id = cur.lastrowid

    conn.commit()
    cur.close()
    conn.close()
    return novo_id


def _ids_retornados_lote(rows):
    """Normaliza os IDs devolvidos pelo RETURNING do PostgreSQL."""
    ids = []
    for row in rows or []:
        try:
            ids.append(int(row["id"]))
        except (TypeError, KeyError, IndexError):
            ids.append(int(row[0]))
    return ids


def criar_itens_em_lote(lista_dados, usuario, observacao="Importado via planilha"):
    """Insere muitos itens em uma única transação.

    No PostgreSQL usa execute_values para reduzir milhares de round-trips ao banco
    em uploads grandes hospedados no Render/Koyeb.
    """
    campos = ["codigo", "descricao", "qtde", "localizacao", "nf_entrada",
              "data_entrada", "nf_saida", "data_saida", "vd_loja",
              "local", "armazenagem", "status", "nro_imobilizado",
              "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
              "pedido", "val_aquis", "chamado", "filial_destino",
              "endereco_rua", "endereco_corredor", "endereco_prateleira", "endereco_posicao",
              "fornecedor", "codigo_barras", "lote_recebimento", "recebimento_responsavel",
              "site_area"]
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        valores_lote = [[dados.get(c, "") for c in campos[:-1]] + [get_site_area()] for dados in lista_dados]
        ids_criados = []
        if IS_PG:
            retornos = psycopg2.extras.execute_values(
                cur,
                f"INSERT INTO itens ({', '.join(campos)}) VALUES %s RETURNING id",
                valores_lote,
                page_size=500,
                fetch=True,
            )
            ids_criados = _ids_retornados_lote(retornos)
        else:
            for valores in valores_lote:
                cur.execute(
                    q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})"),
                    valores,
                )
                ids_criados.append(cur.lastrowid)

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        mov_valores = []
        for i, item_id in enumerate(ids_criados):
            d = lista_dados[i]
            mov_valores.append((
                item_id, "entrada", str(d.get("qtde", "")), usuario, agora, observacao,
                "itens", get_site_area(), None, d.get("local") or None,
                d.get("nf_entrada") or None, d.get("fornecedor") or None,
                d.get("recebimento_responsavel") or usuario, d.get("lote_recebimento") or None,
            ))
        if mov_valores:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,"
                    "local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia) VALUES %s",
                    mov_valores,
                    page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,"
                      "local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia) "
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"),
                    mov_valores,
                )
        conn.commit()
        return len(ids_criados)
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()

def substituir_itens_em_lote(lista_dados, usuario, observacao="Substituição via planilha"):
    """Substitui atomicamente toda a base de Estoque pelos novos registros.

    A nova base e o histórico são gravados em lotes no PostgreSQL. Se qualquer
    etapa falhar, a transação é revertida e a base anterior permanece intacta.
    """
    campos = ["codigo", "descricao", "qtde", "localizacao", "nf_entrada",
              "data_entrada", "nf_saida", "data_saida", "vd_loja",
              "local", "armazenagem", "status", "nro_imobilizado",
              "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
              "pedido", "val_aquis", "chamado", "filial_destino",
              "endereco_rua", "endereco_corredor", "endereco_prateleira", "endereco_posicao",
              "fornecedor", "codigo_barras", "lote_recebimento", "recebimento_responsavel",
              "site_area"]
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        cur.execute(q("SELECT COUNT(*) AS total FROM itens WHERE site_area = ?"), (get_site_area(),))
        removidos = int(cur.fetchone()["total"] or 0)
        cur.execute(q("DELETE FROM itens WHERE site_area = ?"), (get_site_area(),))

        valores_lote = [[(get_site_area() if c == "site_area" else dados.get(c, "")) for c in campos] for dados in lista_dados]
        ids_criados = []
        if IS_PG:
            retornos = psycopg2.extras.execute_values(
                cur,
                f"INSERT INTO itens ({', '.join(campos)}) VALUES %s RETURNING id",
                valores_lote,
                page_size=500,
                fetch=True,
            )
            ids_criados = _ids_retornados_lote(retornos)
        else:
            for valores in valores_lote:
                cur.execute(
                    q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})"),
                    valores,
                )
                ids_criados.append(cur.lastrowid)

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        mov_valores = []
        for i, item_id in enumerate(ids_criados):
            d = lista_dados[i]
            mov_valores.append((
                item_id, "entrada", str(d.get("qtde", "")), usuario, agora, observacao,
                "itens", get_site_area(), None, d.get("local") or None,
                d.get("nf_entrada") or None, d.get("fornecedor") or None,
                d.get("recebimento_responsavel") or usuario, d.get("lote_recebimento") or None,
            ))
        if mov_valores:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,"
                    "local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia) VALUES %s",
                    mov_valores,
                    page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,"
                      "local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia) "
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"),
                    mov_valores,
                )
        conn.commit()
        return {"removidos": removidos, "criados": len(ids_criados)}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()

def atualizar_item(item_id, novos_dados):
    campos_permitidos = ["codigo", "descricao", "qtde", "localizacao", "nf_entrada",
                          "data_entrada", "nf_saida", "data_saida", "vd_loja",
                          "local", "armazenagem", "status", "nro_imobilizado",
                          "nro_serie", "nro_patrimonio", "tipo_estoque",
                          "atualizado_por", "atualizado_em",
                          "pedido", "val_aquis", "chamado", "filial_destino",
                          "endereco_rua", "endereco_corredor", "endereco_prateleira", "endereco_posicao",
                          "fornecedor", "codigo_barras", "lote_recebimento", "recebimento_responsavel",
                          "site_area"]
    sets = [c for c in campos_permitidos if c in novos_dados]
    if not sets:
        return False

    conn = get_conn()
    cur = get_cursor(conn)
    try:
        set_clause = ", ".join(f"{c} = ?" for c in sets)
        valores = [novos_dados[c] for c in sets] + [item_id]
        cur.execute(q(f"UPDATE itens SET {set_clause} WHERE id = ? AND site_area = ?"), valores + [get_site_area()])
        afetadas = cur.rowcount
        conn.commit()
        return afetadas > 0

    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def baixar_itens_para_filial_em_lote(lista_itens, filial_destino, nf_saida, data_saida, vd_loja, usuario, validar_lote=None, solicitacao=""):
    """Baixa várias unidades do Estoque em uma única transação.

    Cada item precisa existir, ainda possuir saldo e ter os três identificadores
    físicos. A atualização e o histórico são confirmados juntos; qualquer falha
    reverte o lote inteiro.
    """
    lista_itens = list(lista_itens or [])
    if not lista_itens:
        return {"atualizados": 0, "ids": []}

    payload_por_id = {}
    for item in lista_itens:
        try:
            item_id = int(item.get("id"))
        except (TypeError, ValueError):
            raise ValueError("Existe um equipamento inválido na seleção da baixa.")
        if item_id in payload_por_id:
            raise ValueError(f"O equipamento ID {item_id} foi selecionado mais de uma vez.")
        payload_por_id[item_id] = dict(item)

    ids = list(payload_por_id)
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        if not IS_PG:cur.execute('BEGIN IMMEDIATE')
        # Serializes saves for the same store, and follows reservation lock order.
        cur.execute(q('SELECT id FROM acompanhamento_expansao WHERE filial=? ORDER BY id'+(' FOR UPDATE' if IS_PG else '')),(filial_destino,))
        if not cur.fetchall():raise ValueError('A loja não está mais no Acompanhamento de Expansão.')
        if solicitacao:
            cur.execute(q('SELECT * FROM expedicao_confirmacoes WHERE chave=?'),(solicitacao,))
            recibo=cur.fetchone()
            if recibo:
                if recibo['filial']!=filial_destino or recibo['usuario']!=usuario:raise ValueError('Confirmação de outra operação. Reabra a expedição.')
                return {**json.loads(recibo['resultado']),'repetido':True}
        placeholders = ", ".join(["?"] * len(ids))
        sql = f"SELECT * FROM itens WHERE id IN ({placeholders}) AND site_area = ? ORDER BY id"
        if IS_PG:
            sql += " FOR UPDATE"
        cur.execute(q(sql), tuple(ids) + (get_site_area(),))
        encontrados = {int(dict(row)["id"]): dict(row) for row in cur.fetchall()}
        ausentes = [str(i) for i in ids if i not in encontrados]
        if ausentes:
            raise ValueError("Equipamento(s) não encontrado(s): " + ", ".join(ausentes) + ".")

        if validar_lote:validar_lote(cur,encontrados)
        reservas={int(r['item_id']):r for r in _reservas_dos_itens(cur,ids)}
        if any(str(r['filial'])!=str(filial_destino) for r in reservas.values()):raise ValueError('Um equipamento está reservado para outra loja. Atualize os dados.')
        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        atualizados = []
        for item_id in ids:
            atual = encontrados[item_id]
            try:
                saldo = float(atual.get("qtde") or 0)
            except (TypeError, ValueError):
                saldo = 0
            if saldo < 1 or str(atual.get("status") or "").strip().lower() == "enviado":
                raise ValueError(f"O equipamento ID {item_id} não está mais disponível no estoque.")

            enviado = payload_por_id[item_id]
            nro_imobilizado = str(enviado.get("nro_imobilizado") or atual.get("nro_imobilizado") or "").strip()
            nro_serie = str(enviado.get("nro_serie") or atual.get("nro_serie") or "").strip()
            nro_patrimonio = str(enviado.get("nro_patrimonio") or atual.get("nro_patrimonio") or "").strip()
            faltantes = []
            if not nro_imobilizado: faltantes.append("Nº imobilizado")
            if not nro_serie: faltantes.append("Nº série")
            if not nro_patrimonio: faltantes.append("Nº patrimônio")
            if faltantes:
                raise ValueError(
                    f"Equipamento ID {item_id}: preencha " + ", ".join(faltantes) + "."
                )

            # A stock row may contain a lot. Send one physical unit and keep its remainder.
            if saldo>1:
                reserva=reservas.get(item_id)
                if reserva:
                    cur.execute(q('DELETE FROM expansao_reservas WHERE item_id=?'),(item_id,))
                cur.execute(q('UPDATE itens SET qtde=?,atualizado_por=?,atualizado_em=? WHERE id=? AND site_area=?'),(str(saldo-1),usuario,agora,item_id,get_site_area()))
                if reserva:
                    cur.execute(q('INSERT INTO expansao_reservas(item_id,filial,quantidade,criado_por,criado_em) VALUES(?,?,?,?,?)'),(item_id,reserva['filial'],max(1,int(saldo-1)),reserva['criado_por'],reserva['criado_em']))
                    from expansao_gestao import evento
                    import sys
                    evento(sys.modules[__name__],cur,filial_destino,'reserva_consumida_parcial',reserva,{'item_id':item_id,'quantidade_restante':saldo-1},usuario)
                copia={k:v for k,v in atual.items() if k!='id'}
                copia.update(qtde='0',status='Enviado',filial_destino=filial_destino,nf_saida=nf_saida,data_saida=data_saida,nro_imobilizado=nro_imobilizado,nro_serie=nro_serie,nro_patrimonio=nro_patrimonio,atualizado_por=usuario,atualizado_em=agora)
                campos=list(copia);sql='INSERT INTO itens ('+','.join(campos)+') VALUES ('+','.join('?' for _ in campos)+')'
                cur.execute(q(sql+(' RETURNING id' if IS_PG else '')),tuple(copia.values()))
                item_id=cur.fetchone()['id'] if IS_PG else cur.lastrowid
            cur.execute(q("""
                UPDATE itens
                   SET qtde = ?, status = ?, nf_saida = ?, data_saida = ?,
                       filial_destino = ?, vd_loja = ?, nro_imobilizado = ?,
                       nro_serie = ?, nro_patrimonio = ?, atualizado_por = ?, atualizado_em = ?
                 WHERE id = ? AND site_area = ?
            """), (
                "0", "Enviado", str(nf_saida or "").strip(), str(data_saida or "").strip(),
                str(filial_destino or "").strip(), str(vd_loja or "").strip(), nro_imobilizado,
                nro_serie, nro_patrimonio, usuario, agora, item_id, get_site_area(),
            ))
            if cur.rowcount != 1:
                raise ValueError(f"Não foi possível atualizar o equipamento ID {item_id}.")

            obs = (
                f"Baixa rápida para filial {filial_destino} "
                f"(NF {nf_saida}, imobilizado: {nro_imobilizado}, série: {nro_serie}, "
                f"patrimônio: {nro_patrimonio})"
            )
            cur.execute(q(
                "INSERT INTO movimentacoes (item_id, tipo, quantidade, usuario, data_hora, observacao, tabela, site_area) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"
            ), (item_id, "saida", "1", usuario, agora, obs, "itens", get_site_area()))
            atualizados.append(item_id)

        resultado={"atualizados":len(atualizados),"ids":atualizados}
        if solicitacao:cur.execute(q('INSERT INTO expedicao_confirmacoes(chave,filial,usuario,resultado) VALUES(?,?,?,?)'),(solicitacao,filial_destino,usuario,json.dumps(resultado)))
        conn.commit()
        return resultado
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()


def excluir_item(item_id):
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        cur.execute(q("DELETE FROM itens WHERE id = ? AND site_area = ?"), (item_id, get_site_area()))
        afetadas = cur.rowcount
        conn.commit()
        return afetadas > 0

    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def buscar_item_por_id(item_id):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM itens WHERE id = ? AND site_area = ?"), (item_id, get_site_area()))
    row = cur.fetchone()
    item = dict(row) if row else None
    cur.close()
    conn.close()
    return item


def recriar_item(dados):
    """Recria um item (usado para 'desfazer' uma exclusão), preservando o ID original."""
    conn = get_conn()
    cur = get_cursor(conn)
    campos = ["id", "codigo", "descricao", "qtde", "localizacao", "nf_entrada",
              "data_entrada", "nf_saida", "data_saida", "vd_loja",
              "local", "armazenagem", "status", "nro_imobilizado",
              "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
              "atualizado_por", "atualizado_em", "pedido", "val_aquis", "chamado",
              "filial_destino", "endereco_rua", "endereco_corredor", "endereco_prateleira",
              "endereco_posicao", "fornecedor", "codigo_barras", "lote_recebimento",
              "recebimento_responsavel", "site_area"]
    valores = [dados.get(c) for c in campos[:-1]] + [get_site_area()]
    cur.execute(
        q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})"),
        valores,
    )
    conn.commit()
    cur.close()
    conn.close()


# ---------------------------------------------------------------------
# Movimentações (histórico)
# ---------------------------------------------------------------------

def registrar_movimentacao(item_id, tipo, quantidade=None, usuario=None, observacao=None, tabela="itens",
                           local_origem=None, local_destino=None, nf_documento=None, fornecedor=None,
                           responsavel=None, referencia=None):
    """Registra auditoria operacional sempre isolada pelo ambiente ativo."""
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("INSERT INTO movimentacoes (item_id, tipo, quantidade, usuario, data_hora, observacao, tabela, site_area, "
          "local_origem, local_destino, nf_documento, fornecedor, responsavel, referencia) "
          "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)"),
        (
            item_id, tipo, quantidade, usuario, datetime.now().strftime("%Y-%m-%d %H:%M"),
            observacao, tabela, get_site_area(), local_origem, local_destino,
            nf_documento, fornecedor, responsavel, referencia,
        ),
    )
    conn.commit()
    cur.close()
    conn.close()


def listar_movimentacoes(item_id, tabela="itens"):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("SELECT * FROM movimentacoes WHERE item_id = ? AND tabela = ? AND site_area = ? ORDER BY id DESC"),
        (item_id, tabela, get_site_area())
    )
    linhas = cur.fetchall()
    movs = [dict(r) for r in linhas]
    cur.close()
    conn.close()
    return movs


def listar_movimentacoes_recentes(limite=100, local=None):
    conn = get_conn()
    cur = get_cursor(conn)
    filtros = ["site_area = ?"]
    params = [get_site_area()]
    if local:
        filtros.append("(local_origem = ? OR local_destino = ? OR item_id IN (SELECT id FROM itens WHERE site_area = ? AND local = ?))")
        params.extend([local, local, get_site_area(), local])
    params.append(int(limite))
    cur.execute(q("SELECT * FROM movimentacoes WHERE " + " AND ".join(filtros) + " ORDER BY id DESC LIMIT ?"), tuple(params))
    linhas = [dict(r) for r in cur.fetchall()]
    cur.close()
    conn.close()
    return linhas


def listar_movimentacoes_periodo(inicio=None, fim=None, limite=10000, local=None):
    """Consulta o histórico diretamente no banco pela faixa YYYY-MM-DD."""
    conn = get_conn()
    cur = get_cursor(conn)
    filtros = ["site_area = ?", "data_hora IS NOT NULL", "LENGTH(data_hora) >= 10"]
    parametros = [get_site_area()]
    if inicio:
        filtros.append("SUBSTR(data_hora, 1, 10) >= ?")
        parametros.append(str(inicio))
    if fim:
        filtros.append("SUBSTR(data_hora, 1, 10) <= ?")
        parametros.append(str(fim))
    if local:
        filtros.append("(local_origem = ? OR local_destino = ? OR item_id IN (SELECT id FROM itens WHERE site_area = ? AND local = ?))")
        parametros.extend([local, local, get_site_area(), local])
    parametros.append(max(1, min(int(limite), 50000)))
    sql = "SELECT * FROM movimentacoes WHERE " + " AND ".join(filtros)
    sql += " ORDER BY id DESC LIMIT ?"
    cur.execute(q(sql), tuple(parametros))
    linhas = [dict(r) for r in cur.fetchall()]
    cur.close()
    conn.close()
    return linhas


def listar_todas_movimentacoes():
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM movimentacoes WHERE site_area = ? ORDER BY id DESC"), (get_site_area(),))
    linhas = [dict(r) for r in cur.fetchall()]
    cur.close()
    conn.close()
    return linhas


def _chave_retencao_movimentacoes():
    # Preserva a configuração histórica da Expansão e cria política independente
    # para o Estoque CD.
    return "retencao_movimentacoes_dias_estoque_cd" if get_site_area() == "estoque_cd" else "retencao_movimentacoes_dias"


def _chave_ultimo_expurgo_movimentacoes():
    return "ultimo_expurgo_movimentacoes_estoque_cd" if get_site_area() == "estoque_cd" else "ultimo_expurgo_movimentacoes"


def obter_retencao_movimentacoes():
    """Quantidade de dias mantida no histórico online do ambiente atual."""
    try:
        valor = int(obter_configuracao(_chave_retencao_movimentacoes(), "60") or 60)
    except (TypeError, ValueError):
        valor = 60
    return max(30, min(valor, 3650))


def salvar_retencao_movimentacoes(dias, usuario=None):
    dias = max(30, min(int(dias), 3650))
    salvar_configuracao(_chave_retencao_movimentacoes(), dias, usuario)
    return dias


def obter_ultimo_expurgo_movimentacoes():
    return str(obter_configuracao(_chave_ultimo_expurgo_movimentacoes(), "") or "")


def salvar_ultimo_expurgo_movimentacoes(valor, usuario=None):
    salvar_configuracao(_chave_ultimo_expurgo_movimentacoes(), valor, usuario)
    return str(valor or "")


def listar_movimentacoes_anteriores(data_limite):
    """Lista somente movimentações do ambiente atual anteriores a YYYY-MM-DD."""
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("SELECT * FROM movimentacoes "
          "WHERE site_area = ? AND data_hora IS NOT NULL AND LENGTH(data_hora) >= 10 "
          "AND SUBSTR(data_hora, 1, 10) < ? ORDER BY id ASC"),
        (get_site_area(), str(data_limite)),
    )
    linhas = [dict(r) for r in cur.fetchall()]
    cur.close()
    conn.close()
    return linhas


def excluir_movimentacoes_por_ids(ids):
    """Exclui os IDs auditados somente dentro do ambiente atualmente selecionado."""
    ids = [int(x) for x in ids]
    if not ids:
        return 0
    conn = get_conn()
    cur = get_cursor(conn)
    total = 0
    for inicio in range(0, len(ids), 500):
        lote = ids[inicio:inicio + 500]
        placeholders = ", ".join(["?"] * len(lote))
        params = tuple(lote) + (get_site_area(),)
        cur.execute(q(f"DELETE FROM movimentacoes WHERE id IN ({placeholders}) AND site_area = ?"), params)
        total += int(cur.rowcount or 0)
    conn.commit()
    cur.close()
    conn.close()
    return total


def excluir_itens_em_lote(ids):
    if not ids:
        return 0
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        placeholders = ", ".join(["?"] * len(ids))
        cur.execute(q(f"DELETE FROM itens WHERE id IN ({placeholders}) AND site_area = ?"), tuple(ids) + (get_site_area(),))
        afetadas = cur.rowcount
        conn.commit()
        return afetadas

    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


class ReservaEstoqueError(ValueError):
    def __init__(self,reservas):
        self.reservas=reservas
        filiais=', '.join(sorted({str(r['filial']) for r in reservas}))
        super().__init__('Equipamentos reservados para a(s) loja(s) '+filiais+'. Libere a reserva no Acompanhamento ou solicite a exclusão administrativa confirmada.')


def _reservas_dos_itens(cur,ids=None):
    params=[get_site_area()]
    filtro=''
    if ids is not None:
        if not ids:return []
        filtro=' AND i.id IN ('+','.join('?' for _ in ids)+')';params.extend(ids)
    cur.execute(q('SELECT r.* FROM expansao_reservas r JOIN itens i ON i.id=r.item_id WHERE i.site_area=?'+filtro+' ORDER BY r.item_id'),tuple(params))
    return [dict(r) for r in cur.fetchall()]


def _liberar_reservas_para_exclusao(cur,reservas,usuario,motivo):
    # Called within the same transaction as deletion, with affected stock locked.
    from expansao_gestao import evento
    from collections import defaultdict
    import sys
    por_filial=defaultdict(list)
    for reserva in reservas:
        cur.execute(q('DELETE FROM expansao_reservas WHERE item_id=?'),(reserva['item_id'],))
        por_filial[str(reserva['filial'])].append(reserva)
    for filial,antes in por_filial.items():
        evento(sys.modules[__name__],cur,filial,'liberacao_reserva_exclusao',antes,{'reservas':[],'motivo':motivo},usuario)


def excluir_itens_em_lote_auditado(ids, usuario, liberar_reservas=False):
    """Exclui vários itens em uma única transação e grava a auditoria em lote.

    Evita abrir uma conexão por item, o que causava timeout no Render quando o
    usuário selecionava centenas/milhares de registros.
    """
    ids_limpos = []
    for valor in ids or []:
        try:
            item_id = int(valor)
        except (TypeError, ValueError):
            continue
        if item_id > 0 and item_id not in ids_limpos:
            ids_limpos.append(item_id)
    if not ids_limpos:
        return [], []

    conn = get_conn(); cur = get_cursor(conn)
    try:
        if not IS_PG:cur.execute('BEGIN IMMEDIATE')
        placeholders = ", ".join(["?"] * len(ids_limpos))
        lock=' FOR UPDATE' if IS_PG else ''
        cur.execute(q(f"SELECT * FROM itens WHERE id IN ({placeholders}) AND site_area = ? ORDER BY id{lock}"), tuple(ids_limpos) + (get_site_area(),))
        encontrados = [dict(r) for r in cur.fetchall()]
        encontrados_ids = {int(r.get("id") or 0) for r in encontrados}
        nao_encontrados = [i for i in ids_limpos if i not in encontrados_ids]

        reservas=_reservas_dos_itens(cur,sorted(encontrados_ids))
        if reservas and not liberar_reservas:raise ReservaEstoqueError(reservas)
        if reservas:_liberar_reservas_para_exclusao(cur,reservas,usuario,'Exclusão administrativa de itens confirmada')

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        movimentos = [
            (int(item.get("id")), "exclusao", str(item.get("qtde") or ""), usuario, agora,
             f"Item {item.get('codigo') or ''} excluído (exclusão em massa)", "itens", get_site_area())
            for item in encontrados
        ]
        if movimentos:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area) VALUES %s",
                    movimentos, page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area) VALUES (?,?,?,?,?,?,?,?)"),
                    movimentos,
                )
            cur.execute(q(f"DELETE FROM itens WHERE id IN ({placeholders}) AND site_area = ?"), tuple(ids_limpos) + (get_site_area(),))
        conn.commit()
        return encontrados, nao_encontrados
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


# ---------------------------------------------------------------------
# Auditoria de autenticação
# ---------------------------------------------------------------------

def registrar_evento_login(username, ip, resultado, motivo=None):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("INSERT INTO login_eventos (username, ip, resultado, motivo, data_hora) VALUES (?, ?, ?, ?, ?)") ,
        (username or "", ip or "", resultado, motivo or "", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    )
    conn.commit()
    cur.close()
    conn.close()

def listar_eventos_login_recentes(limite=200):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM login_eventos ORDER BY id DESC LIMIT ?"), (int(limite),))
    linhas = [dict(r) for r in cur.fetchall()]
    cur.close()
    conn.close()
    return linhas


# ---------------------------------------------------------------------
# Imobilizados
# ---------------------------------------------------------------------

CAMPOS_IMOBILIZADO = ["codigo", "descricao", "qtde", "localizacao", "nf_entrada",
                       "data_entrada", "nf_saida", "data_saida", "vd_loja",
                       "local", "armazenagem", "status", "nro_imobilizado",
                       "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
                       "pedido", "val_aquis", "chamado", "filial_destino", "site_area"]


def listar_imobilizados():
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM imobilizados WHERE site_area = ? ORDER BY id"), (get_site_area(),))
    linhas = cur.fetchall()
    itens = [dict(r) for r in linhas]
    cur.close()
    conn.close()
    return itens


def criar_imobilizado(dados):
    conn = get_conn()
    cur = get_cursor(conn)
    valores = [dados.get(c, "") for c in CAMPOS_IMOBILIZADO[:-1]] + [get_site_area()]
    if IS_PG:
        cur.execute(
            q(f"INSERT INTO imobilizados ({', '.join(CAMPOS_IMOBILIZADO)}) "
              f"VALUES ({', '.join(['?'] * len(CAMPOS_IMOBILIZADO))}) RETURNING id"),
            valores,
        )
        novo_id = cur.fetchone()["id"]
    else:
        cur.execute(
            q(f"INSERT INTO imobilizados ({', '.join(CAMPOS_IMOBILIZADO)}) "
              f"VALUES ({', '.join(['?'] * len(CAMPOS_IMOBILIZADO))})"),
            valores,
        )
        novo_id = cur.lastrowid
    conn.commit()
    cur.close()
    conn.close()
    return novo_id


def criar_imobilizados_em_lote(lista_dados, usuario, observacao="Importado via planilha"):
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        valores_lote = [[dados.get(c, "") for c in CAMPOS_IMOBILIZADO[:-1]] + [get_site_area()] for dados in lista_dados]
        ids_criados = []
        if IS_PG:
            retornos = psycopg2.extras.execute_values(
                cur,
                f"INSERT INTO imobilizados ({', '.join(CAMPOS_IMOBILIZADO)}) VALUES %s RETURNING id",
                valores_lote,
                page_size=500,
                fetch=True,
            )
            ids_criados = _ids_retornados_lote(retornos)
        else:
            for valores in valores_lote:
                cur.execute(
                    q(f"INSERT INTO imobilizados ({', '.join(CAMPOS_IMOBILIZADO)}) "
                      f"VALUES ({', '.join(['?'] * len(CAMPOS_IMOBILIZADO))})"),
                    valores,
                )
                ids_criados.append(cur.lastrowid)

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        mov_valores = [(item_id, "entrada", str(lista_dados[i].get("qtde", "")), usuario, agora, observacao, "imobilizados", get_site_area())
                       for i, item_id in enumerate(ids_criados)]
        if mov_valores:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id, tipo, quantidade, usuario, data_hora, observacao, tabela, site_area) VALUES %s",
                    mov_valores,
                    page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id, tipo, quantidade, usuario, data_hora, observacao, tabela, site_area) "
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"),
                    mov_valores,
                )
        conn.commit()
        return len(ids_criados)
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()

def substituir_imobilizados_em_lote(lista_dados, usuario, observacao="Substituição via planilha"):
    """Substitui atomicamente toda a base de Imobilizados em lote."""
    conn = get_conn()
    cur = get_cursor(conn)
    try:
        cur.execute(q("SELECT COUNT(*) AS total FROM imobilizados WHERE site_area = ?"), (get_site_area(),))
        removidos = int(cur.fetchone()["total"] or 0)
        cur.execute(q("DELETE FROM imobilizados WHERE site_area = ?"), (get_site_area(),))

        valores_lote = [[dados.get(c, "") for c in CAMPOS_IMOBILIZADO] for dados in lista_dados]
        ids_criados = []
        if IS_PG:
            retornos = psycopg2.extras.execute_values(
                cur,
                f"INSERT INTO imobilizados ({', '.join(CAMPOS_IMOBILIZADO)}) VALUES %s RETURNING id",
                valores_lote,
                page_size=500,
                fetch=True,
            )
            ids_criados = _ids_retornados_lote(retornos)
        else:
            for valores in valores_lote:
                cur.execute(
                    q(f"INSERT INTO imobilizados ({', '.join(CAMPOS_IMOBILIZADO)}) "
                      f"VALUES ({', '.join(['?'] * len(CAMPOS_IMOBILIZADO))})"),
                    valores,
                )
                ids_criados.append(cur.lastrowid)

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        mov_valores = [(item_id, "entrada", str(lista_dados[i].get("qtde", "")), usuario, agora, observacao, "imobilizados", get_site_area())
                       for i, item_id in enumerate(ids_criados)]
        if mov_valores:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id, tipo, quantidade, usuario, data_hora, observacao, tabela, site_area) VALUES %s",
                    mov_valores,
                    page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id, tipo, quantidade, usuario, data_hora, observacao, tabela, site_area) "
                      "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"),
                    mov_valores,
                )
        conn.commit()
        return {"removidos": removidos, "criados": len(ids_criados)}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()

def atualizar_imobilizado(item_id, novos_dados):
    campos_permitidos = CAMPOS_IMOBILIZADO + ["atualizado_por", "atualizado_em",
                                               "filial_destino", "enviado_estoque_por", "enviado_estoque_em", "site_area"]
    sets = [c for c in campos_permitidos if c in novos_dados]
    if not sets:
        return False
    conn = get_conn()
    cur = get_cursor(conn)
    set_clause = ", ".join(f"{c} = ?" for c in sets)
    valores = [novos_dados[c] for c in sets] + [item_id]
    cur.execute(q(f"UPDATE imobilizados SET {set_clause} WHERE id = ? AND site_area = ?"), valores + [get_site_area()])
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def excluir_imobilizado(item_id):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("DELETE FROM imobilizados WHERE id = ? AND site_area = ?"), (item_id, get_site_area()))
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def excluir_imobilizados_em_lote(ids):
    if not ids:
        return 0
    conn = get_conn()
    cur = get_cursor(conn)
    placeholders = ", ".join(["?"] * len(ids))
    cur.execute(q(f"DELETE FROM imobilizados WHERE id IN ({placeholders}) AND site_area = ?"), tuple(ids) + (get_site_area(),))
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas


def excluir_imobilizados_em_lote_auditado(ids, usuario):
    """Exclui imobilizados e grava a auditoria em lote, na mesma transação."""
    ids_limpos = []
    for valor in ids or []:
        try:
            item_id = int(valor)
        except (TypeError, ValueError):
            continue
        if item_id > 0 and item_id not in ids_limpos:
            ids_limpos.append(item_id)
    if not ids_limpos:
        return [], []

    conn = get_conn(); cur = get_cursor(conn)
    try:
        placeholders = ", ".join(["?"] * len(ids_limpos))
        cur.execute(q(f"SELECT id, codigo, qtde FROM imobilizados WHERE id IN ({placeholders}) AND site_area = ?"), tuple(ids_limpos) + (get_site_area(),))
        encontrados = [dict(r) for r in cur.fetchall()]
        encontrados_ids = {int(r.get("id") or 0) for r in encontrados}
        nao_encontrados = [i for i in ids_limpos if i not in encontrados_ids]

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        movimentos = [
            (int(item.get("id")), "exclusao", str(item.get("qtde") or ""), usuario, agora,
             f"Imobilizado {item.get('codigo') or ''} excluído (exclusão em massa)", "imobilizados", get_site_area())
            for item in encontrados
        ]
        if movimentos:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area) VALUES %s",
                    movimentos, page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area) VALUES (?,?,?,?,?,?,?,?)"),
                    movimentos,
                )
            cur.execute(q(f"DELETE FROM imobilizados WHERE id IN ({placeholders}) AND site_area = ?"), tuple(ids_limpos) + (get_site_area(),))
        conn.commit()
        return encontrados, nao_encontrados
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def buscar_imobilizado_por_id(item_id):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM imobilizados WHERE id = ? AND site_area = ?"), (item_id, get_site_area()))
    row = cur.fetchone()
    item = dict(row) if row else None
    cur.close()
    conn.close()
    return item


def recriar_imobilizado(dados):
    """Recria um imobilizado (usado para 'desfazer' uma exclusão), preservando o ID original."""
    conn = get_conn()
    cur = get_cursor(conn)
    campos = ["id", "codigo", "descricao", "qtde", "localizacao", "nf_entrada",
              "data_entrada", "nf_saida", "data_saida", "vd_loja",
              "local", "armazenagem", "status", "nro_imobilizado",
              "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
              "atualizado_por", "atualizado_em", "pedido", "val_aquis", "chamado",
              "filial_destino", "enviado_estoque_por", "enviado_estoque_em", "site_area"]
    valores = [dados.get(c) for c in campos[:-1]] + [get_site_area()]
    cur.execute(
        q(f"INSERT INTO imobilizados ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})"),
        valores,
    )
    conn.commit()
    cur.close()
    conn.close()


def enviar_imobilizado_para_estoque(imobilizado_id, usuario):
    """Gera N linhas individuais no Estoque (uma por unidade, qtde=1 cada),
    a partir de um registro de Imobilizado — sem alterar o Imobilizado original."""
    imob = buscar_imobilizado_por_id(imobilizado_id)
    if not imob:
        return None

    try:
        qtde = int(float(imob.get("qtde") or 1))
    except (ValueError, TypeError):
        qtde = 1
    qtde = max(qtde, 1)

    base = {c: imob.get(c, "") for c in CAMPOS_IMOBILIZADO if c != "qtde"}
    base["qtde"] = "1"
    base["criado_por"] = usuario
    novos_itens = [dict(base) for _ in range(qtde)]

    total = criar_itens_em_lote(
        novos_itens, usuario,
        observacao=f"Enviado do Imobilizado (código {imob.get('codigo')})"
    )

    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("UPDATE imobilizados SET enviado_estoque_por = ?, enviado_estoque_em = ? WHERE id = ?"),
        (usuario, datetime.now().strftime("%Y-%m-%d %H:%M"), imobilizado_id),
    )
    conn.commit()
    cur.close()
    conn.close()

    return total


# ---------------------------------------------------------------------
# Filiais / destinos
# ---------------------------------------------------------------------

def listar_filiais(incluir_inativas=True):
    conn = get_conn(); cur = get_cursor(conn)
    if incluir_inativas:
        cur.execute("SELECT * FROM filiais ORDER BY codigo")
    else:
        cur.execute(q("SELECT * FROM filiais WHERE ativo = ? ORDER BY codigo"), ("1",))
    rows = [dict(r) for r in cur.fetchall()]
    rows.sort(key=lambda f: _chave_codigo_natural(f.get("codigo")))
    cur.close(); conn.close(); return rows

def buscar_filial_por_id(filial_id):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM filiais WHERE id = ?"), (filial_id,))
    row = cur.fetchone(); result = dict(row) if row else None
    cur.close(); conn.close(); return result

def buscar_filial_por_codigo(codigo):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM filiais WHERE codigo = ?"), (str(codigo or "").strip(),))
    row = cur.fetchone(); result = dict(row) if row else None
    cur.close(); conn.close(); return result

def importar_filiais_em_lote(linhas, usuario):
    """Cria/atualiza filiais em uma única transação.

    A rotina é otimizada para planilhas grandes e funciona tanto em SQLite
    quanto em PostgreSQL/Render. Antes de gravar, carrega as filiais atuais
    em memória para preservar campos vazios vindos da planilha.
    """
    linhas = list(linhas or [])
    if not linhas:
        return {"criadas": 0, "atualizadas": 0, "sem_alteracao": 0}

    conn = get_conn()
    cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        cur.execute("SELECT id, codigo, nome, cidade, uf, bandeira, previsao_abertura, ativo FROM filiais")
        existentes = {}
        for row in cur.fetchall():
            d = dict(row)
            existentes[str(d.get("codigo") or "").strip()] = d

        inserts = []
        updates = []
        criadas = 0
        atualizadas = 0
        sem_alteracao = 0

        for item in linhas:
            codigo = str(item.get("codigo") or "").strip()
            if not codigo:
                continue
            nome = str(item.get("nome") or "").strip()
            cidade = str(item.get("cidade") or "").strip()
            uf = str(item.get("uf") or "").strip().upper()
            bandeira = str(item.get("bandeira") or "").strip().upper()
            status = str(item.get("status") or "").strip()
            previsao_abertura = str(item.get("previsao_abertura") or "").strip()
            if bandeira not in ("", "DSP", "DPA"):
                bandeira = ""

            existente = existentes.get(codigo)
            if existente:
                novo_nome = nome if nome else str(existente.get("nome") or "")
                nova_cidade = cidade if cidade else str(existente.get("cidade") or "")
                nova_uf = uf if uf else str(existente.get("uf") or "").upper()
                nova_bandeira = bandeira if bandeira else str(existente.get("bandeira") or "").upper()
                novo_status = status if status else str(existente.get("ativo") or "1")
                nova_previsao = previsao_abertura if previsao_abertura else str(existente.get("previsao_abertura") or "")
                mudou = (
                    str(existente.get("nome") or "") != novo_nome
                    or str(existente.get("cidade") or "") != nova_cidade
                    or str(existente.get("uf") or "").upper() != nova_uf
                    or str(existente.get("bandeira") or "").upper() != nova_bandeira
                    or str(existente.get("ativo") or "") != novo_status
                    or str(existente.get("previsao_abertura") or "") != nova_previsao
                )
                if mudou:
                    updates.append((novo_nome, nova_cidade, nova_uf, nova_bandeira, nova_previsao, novo_status, existente["id"]))
                    atualizadas += 1
                else:
                    sem_alteracao += 1
            else:
                novo_status = status or "1"
                inserts.append((codigo, nome, cidade, uf, bandeira, previsao_abertura, novo_status, usuario, agora))
                criadas += 1

        # executemany é suportado de forma consistente pelo SQLite e pelo
        # psycopg2/RealDictCursor usado no Render. Para ~2 mil lojas é rápido
        # e evita incompatibilidades observadas com helpers de batch.
        if updates:
            cur.executemany(
                q("UPDATE filiais SET nome=?, cidade=?, uf=?, bandeira=?, previsao_abertura=?, ativo=? WHERE id=?"),
                updates,
            )
        if inserts:
            cur.executemany(
                q("INSERT INTO filiais (codigo,nome,cidade,uf,bandeira,previsao_abertura,ativo,criado_por,criado_em) VALUES (?,?,?,?,?,?,?,?,?)"),
                inserts,
            )

        conn.commit()
        return {"criadas": criadas, "atualizadas": atualizadas, "sem_alteracao": sem_alteracao}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()

def criar_filial(codigo, nome, cidade, uf, ativo, usuario, bandeira=None, previsao_abertura=None):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    bandeira = (str(bandeira or "").strip().upper() if bandeira else "")
    if bandeira not in ("DSP", "DPA"):
        bandeira = ""
    try:
        if IS_PG:
            cur.execute(q("INSERT INTO filiais (codigo,nome,cidade,uf,bandeira,previsao_abertura,ativo,criado_por,criado_em) VALUES (?,?,?,?,?,?,?,?,?) RETURNING id"),
                        (codigo,nome,cidade,uf,bandeira,previsao_abertura or "",ativo,usuario,agora))
            novo_id = cur.fetchone()["id"]
        else:
            cur.execute(q("INSERT INTO filiais (codigo,nome,cidade,uf,bandeira,previsao_abertura,ativo,criado_por,criado_em) VALUES (?,?,?,?,?,?,?,?,?)"),
                        (codigo,nome,cidade,uf,bandeira,previsao_abertura or "",ativo,usuario,agora))
            novo_id = cur.lastrowid
        conn.commit(); return novo_id
    except Exception:
        conn.rollback(); raise
    finally:
        cur.close(); conn.close()

def atualizar_filial(filial_id, codigo, nome, cidade, uf, ativo, bandeira=None, previsao_abertura=None):
    conn = get_conn(); cur = get_cursor(conn)
    bandeira = (str(bandeira or "").strip().upper() if bandeira else "")
    if bandeira not in ("DSP", "DPA"):
        bandeira = ""
    try:
        cur.execute(q("SELECT codigo FROM filiais WHERE id = ?"), (filial_id,))
        row = cur.fetchone()
        if not row:
            return False
        codigo_antigo = row["codigo"] if isinstance(row, dict) else row[0]
        cur.execute(q("UPDATE filiais SET codigo=?, nome=?, cidade=?, uf=?, bandeira=?, previsao_abertura=?, ativo=? WHERE id=?"),
                    (codigo,nome,cidade,uf,bandeira,previsao_abertura or "",ativo,filial_id))
        if str(codigo_antigo) != str(codigo):
            cur.execute(q("UPDATE itens SET filial_destino = ? WHERE filial_destino = ? AND site_area = ?"), (codigo, codigo_antigo, get_site_area()))
            cur.execute(q("UPDATE imobilizados SET filial_destino = ? WHERE filial_destino = ? AND site_area = ?"), (codigo, codigo_antigo, get_site_area()))
        conn.commit(); return True
    except Exception:
        conn.rollback(); raise
    finally:
        cur.close(); conn.close()

def _valor_escalar(row, chave=None, default=0):
    """Retorna um escalar de SQLite Row/tupla ou PostgreSQL RealDictRow."""
    if row is None:
        return default
    # RealDictRow herda comportamento de mapping; converter para dict evita
    # qualquer acesso posicional como row[0], que gera KeyError no Render.
    try:
        if hasattr(row, "keys"):
            dados = dict(row)
            if chave and chave in dados:
                return dados.get(chave, default)
            return next(iter(dados.values()), default)
    except Exception:
        pass
    try:
        return row[0]
    except (KeyError, IndexError, TypeError):
        return default


def contar_referencias_filial(codigo):
    """Conta vínculos da filial de forma segura em SQLite e PostgreSQL."""
    conn = get_conn(); cur = get_cursor(conn)
    try:
        cur.execute(q("SELECT COUNT(*) AS total FROM itens WHERE filial_destino = ? AND site_area = ?"), (codigo, get_site_area()))
        row_itens = cur.fetchone()
        a = int(_valor_escalar(row_itens, "total", 0) or 0)
        cur.execute(q("SELECT COUNT(*) AS total FROM imobilizados WHERE filial_destino = ? AND site_area = ?"), (codigo, get_site_area()))
        row_imob = cur.fetchone()
        b = int(_valor_escalar(row_imob, "total", 0) or 0)
        return a + b
    finally:
        cur.close(); conn.close()


def excluir_filiais_em_lote(ids, desvincular_equipamentos=True):
    """Exclui várias filiais em uma única transação.

    Os equipamentos permanecem cadastrados. Quando solicitado, apenas o campo
    filial_destino é limpo antes da exclusão. A implementação é compatível com
    SQLite e PostgreSQL/RealDictCursor e evita abrir uma conexão por filial.
    """
    ids_limpos = []
    for valor in ids or []:
        try:
            filial_id = int(valor)
        except (TypeError, ValueError):
            continue
        if filial_id > 0 and filial_id not in ids_limpos:
            ids_limpos.append(filial_id)
    if not ids_limpos:
        return [], []

    conn = get_conn(); cur = get_cursor(conn)
    try:
        ph_ids = ",".join(["?"] * len(ids_limpos))
        cur.execute(q(f"SELECT id, codigo FROM filiais WHERE id IN ({ph_ids})"), ids_limpos)
        rows = [dict(r) for r in cur.fetchall()]
        por_id = {int(r["id"]): r for r in rows}
        encontradas = [por_id[i] for i in ids_limpos if i in por_id]
        nao_encontradas = [i for i in ids_limpos if i not in por_id]
        if not encontradas:
            return [], nao_encontradas

        codigos = [str(r.get("codigo") or "").strip() for r in encontradas]
        codigos_validos = [c for c in codigos if c]
        refs_por_codigo = {c: 0 for c in codigos_validos}

        if codigos_validos:
            ph_cod = ",".join(["?"] * len(codigos_validos))
            for tabela in ("itens", "imobilizados"):
                cur.execute(q(f"SELECT filial_destino, COUNT(*) AS total FROM {tabela} WHERE filial_destino IN ({ph_cod}) GROUP BY filial_destino"), codigos_validos)
                for row in cur.fetchall():
                    d = dict(row)
                    codigo = str(d.get("filial_destino") or "").strip()
                    refs_por_codigo[codigo] = refs_por_codigo.get(codigo, 0) + int(d.get("total") or 0)

            total_refs = sum(refs_por_codigo.values())
            if total_refs and not desvincular_equipamentos:
                return [], nao_encontradas
            if desvincular_equipamentos:
                cur.execute(q(f"UPDATE itens SET filial_destino = NULL WHERE filial_destino IN ({ph_cod}) AND site_area = ?"), tuple(codigos_validos) + (get_site_area(),))
                cur.execute(q(f"UPDATE imobilizados SET filial_destino = NULL WHERE filial_destino IN ({ph_cod}) AND site_area = ?"), tuple(codigos_validos) + (get_site_area(),))

        cur.execute(q(f"DELETE FROM filiais WHERE id IN ({ph_ids})"), ids_limpos)
        conn.commit()
        excluidas = [{
            "id": int(r["id"]),
            "codigo": r.get("codigo") or str(r["id"]),
            "desvinculados": int(refs_por_codigo.get(str(r.get("codigo") or "").strip(), 0)),
        } for r in encontradas]
        return excluidas, nao_encontradas
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def excluir_filial(filial_id, desvincular_equipamentos=False):
    filial = buscar_filial_por_id(filial_id)
    if not filial:
        return False, 0
    if not desvincular_equipamentos:
        refs = contar_referencias_filial(str(filial.get("codigo") or "").strip())
        if refs:
            return False, refs
    excluidas, _ = excluir_filiais_em_lote([filial_id], desvincular_equipamentos=desvincular_equipamentos)
    if not excluidas:
        return False, 0
    return True, int(excluidas[0].get("desvinculados") or 0)


# ---------------------------------------------------------------------
# Acompanhamento de Expansão
# ---------------------------------------------------------------------

def listar_acompanhamento_expansao():
    conn = get_conn(); cur = get_cursor(conn)
    try:
        cur.execute("""
            SELECT id, filial, bandeira, descricao_filial, uf, projeto, status_filial, link_rede, mobiliario,
                   enviada, em_separacao, equip_separado, term_obra, entrada_ti, inauguracao, observacao_ti, atualizado_por, atualizado_em
            FROM acompanhamento_expansao
            ORDER BY CASE WHEN UPPER(COALESCE(status_filial,'')) IN ('PENDENTE','EM ANDAMENTO','OBRA NÃO INICIADA') THEN 0 ELSE 1 END,
                     filial
        """)
        return [dict(r) for r in cur.fetchall()]
    finally:
        cur.close(); conn.close()


def buscar_acompanhamento_expansao_por_id(registro_id):
    conn = get_conn(); cur = get_cursor(conn)
    try:
        cur.execute(q("""
            SELECT id, filial, bandeira, descricao_filial, uf, projeto, status_filial, link_rede, mobiliario,
                   enviada, em_separacao, equip_separado, term_obra, entrada_ti, inauguracao, observacao_ti, atualizado_por, atualizado_em
            FROM acompanhamento_expansao WHERE id=?
        """), (registro_id,))
        row = cur.fetchone()
        return dict(row) if row else None
    finally:
        cur.close(); conn.close()


def criar_acompanhamento_expansao(dados, usuario):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    filial = str(dados.get("filial") or "").strip()
    if not filial:
        cur.close(); conn.close()
        raise ValueError("O campo Filial é obrigatório.")
    try:
        cur.execute(q("SELECT id FROM acompanhamento_expansao WHERE filial=?"), (filial,))
        if cur.fetchone():
            raise ValueError(f"Já existe um acompanhamento cadastrado para a filial {filial}.")
        cur.execute(
            q("""INSERT INTO acompanhamento_expansao
                 (filial,bandeira,descricao_filial,uf,projeto,status_filial,link_rede,mobiliario,enviada,em_separacao,equip_separado,term_obra,entrada_ti,inauguracao,observacao_ti,atualizado_por,atualizado_em)
                 VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"""),
            (
                filial,
                str(dados.get("bandeira") or "").strip(),
                str(dados.get("descricao_filial") or "").strip(),
                str(dados.get("uf") or "").strip(),
                str(dados.get("projeto") or "").strip(),
                str(dados.get("status_filial") or "").strip(),
                str(dados.get("link_rede") or "").strip(),
                str(dados.get("mobiliario") or "").strip(),
                str(dados.get("enviada") or "NAO").strip().upper(),
                str(dados.get("em_separacao") or "NAO").strip().upper(),
                str(dados.get("equip_separado") or "NAO").strip().upper(),
                str(dados.get("term_obra") or "").strip(),
                str(dados.get("entrada_ti") or "").strip(),
                str(dados.get("inauguracao") or "").strip(),
                str(dados.get("observacao_ti") or "").strip(),
                usuario,
                agora,
            ),
        )
        conn.commit()
        try:
            registro_id = cur.lastrowid
        except Exception:
            registro_id = None
        if not registro_id:
            cur.execute(q("SELECT id FROM acompanhamento_expansao WHERE filial=?"), (filial,))
            row = cur.fetchone()
            registro_id = dict(row).get("id") if row else None
        return buscar_acompanhamento_expansao_por_id(registro_id) if registro_id else None
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def atualizar_acompanhamento_expansao(registro_id, dados, usuario):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        cur.execute(
            q("""UPDATE acompanhamento_expansao
                 SET filial=?, bandeira=?, descricao_filial=?, uf=?, projeto=?, status_filial=?, link_rede=?, mobiliario=?,
                     enviada=?, em_separacao=?, equip_separado=?, term_obra=?, entrada_ti=?, inauguracao=?, observacao_ti=?, atualizado_por=?, atualizado_em=?
                 WHERE id=?"""),
            (
                str(dados.get("filial") or "").strip(),
                str(dados.get("bandeira") or "").strip(),
                str(dados.get("descricao_filial") or "").strip(),
                str(dados.get("uf") or "").strip(),
                str(dados.get("projeto") or "").strip(),
                str(dados.get("status_filial") or "").strip(),
                str(dados.get("link_rede") or "").strip(),
                str(dados.get("mobiliario") or "").strip(),
                str(dados.get("enviada") or "NAO").strip().upper(),
                str(dados.get("em_separacao") or "NAO").strip().upper(),
                str(dados.get("equip_separado") or "NAO").strip().upper(),
                str(dados.get("term_obra") or "").strip(),
                str(dados.get("entrada_ti") or "").strip(),
                str(dados.get("inauguracao") or "").strip(),
                str(dados.get("observacao_ti") or "").strip(),
                usuario, agora, registro_id,
            ),
        )
        if cur.rowcount == 0:
            conn.rollback()
            return False
        conn.commit()
        return True
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def importar_acompanhamento_expansao_em_lote(linhas, usuario):
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        cur.execute("""
            SELECT id, filial, bandeira, descricao_filial, uf, projeto, status_filial, link_rede, mobiliario,
                   enviada, em_separacao, equip_separado, term_obra, entrada_ti, inauguracao, observacao_ti
            FROM acompanhamento_expansao
        """)
        existentes = {str(dict(r).get("filial") or "").strip(): dict(r) for r in cur.fetchall()}
        inserts, updates = [], []
        criadas = atualizadas = sem_alteracao = 0
        campos = ("bandeira","descricao_filial","uf","projeto","status_filial","enviada","em_separacao","equip_separado","term_obra","entrada_ti","inauguracao","observacao_ti")

        for item in linhas:
            filial = str(item.get("filial") or "").strip()
            if not filial:
                continue
            dados = {campo: str(item.get(campo) or "").strip() for campo in campos}
            atual = existentes.get(filial)
            if atual:
                mudou = any(str(atual.get(campo) or "").strip() != dados[campo] for campo in campos)
                if mudou:
                    updates.append((
                        dados["bandeira"], dados["descricao_filial"], dados["uf"], dados["projeto"],
                        dados["status_filial"], dados["enviada"], dados["em_separacao"], dados["equip_separado"],
                        dados["term_obra"], dados["entrada_ti"], dados["inauguracao"], dados["observacao_ti"], usuario, agora, atual["id"],
                    ))
                    atualizadas += 1
                else:
                    sem_alteracao += 1
            else:
                inserts.append((
                    filial, dados["bandeira"], dados["descricao_filial"], dados["uf"], dados["projeto"],
                    dados["status_filial"], dados["enviada"], dados["em_separacao"], dados["equip_separado"],
                    dados["term_obra"], dados["entrada_ti"], dados["inauguracao"], dados["observacao_ti"], usuario, agora,
                ))
                criadas += 1

        if updates:
            cur.executemany(
                q("UPDATE acompanhamento_expansao SET bandeira=?, descricao_filial=?, uf=?, projeto=?, status_filial=?, enviada=?, em_separacao=?, equip_separado=?, term_obra=?, entrada_ti=?, inauguracao=?, observacao_ti=?, atualizado_por=?, atualizado_em=? WHERE id=?"),
                updates,
            )
        if inserts:
            cur.executemany(
                q("INSERT INTO acompanhamento_expansao (filial,bandeira,descricao_filial,uf,projeto,status_filial,enviada,em_separacao,equip_separado,term_obra,entrada_ti,inauguracao,observacao_ti,atualizado_por,atualizado_em) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"),
                inserts,
            )
        conn.commit()
        return {"criadas": criadas, "atualizadas": atualizadas, "sem_alteracao": sem_alteracao}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def substituir_acompanhamento_expansao_em_lote(linhas, usuario):
    """Substitui toda a base do Acompanhamento de Expansão atomicamente.

    A planilha deve ser validada pela camada da aplicação antes desta função.
    """
    conn = get_conn(); cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        cur.execute("SELECT filial FROM acompanhamento_expansao")
        anteriores = [str(dict(r).get("filial") or "").strip() for r in cur.fetchall()]
        cur.execute("DELETE FROM acompanhamento_expansao")
        valores = []
        for item in linhas or []:
            valores.append((
                str(item.get("filial") or "").strip(),
                str(item.get("bandeira") or "").strip(),
                str(item.get("descricao_filial") or "").strip(),
                str(item.get("uf") or "").strip(),
                str(item.get("projeto") or "").strip(),
                str(item.get("status_filial") or "").strip(),
                str(item.get("enviada") or "NAO").strip(),
                str(item.get("em_separacao") or "NAO").strip(),
                str(item.get("equip_separado") or "NAO").strip(),
                str(item.get("term_obra") or "").strip(),
                str(item.get("entrada_ti") or "").strip(),
                str(item.get("inauguracao") or "").strip(),
                str(item.get("observacao_ti") or "").strip(),
                usuario, agora,
            ))
        if valores:
            sql = ("INSERT INTO acompanhamento_expansao "
                   "(filial,bandeira,descricao_filial,uf,projeto,status_filial,enviada,em_separacao,equip_separado,term_obra,entrada_ti,inauguracao,observacao_ti,atualizado_por,atualizado_em) VALUES ")
            if IS_PG:
                psycopg2.extras.execute_values(cur, sql + "%s", valores, page_size=500)
            else:
                cur.executemany(q(sql + "(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"), valores)
        conn.commit()
        return {"removidos": len(anteriores), "criados": len(valores), "filiais_anteriores": anteriores}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def inativar_filiais_por_codigos(codigos):
    """Inativa várias filiais em uma única transação, preservando os cadastros."""
    limpos = []
    for codigo in codigos or []:
        c = str(codigo or "").strip()
        if c and c not in limpos:
            limpos.append(c)
    if not limpos:
        return 0
    conn = get_conn(); cur = get_cursor(conn)
    try:
        placeholders = ", ".join(["?"] * len(limpos))
        cur.execute(q(f"UPDATE filiais SET ativo = ? WHERE codigo IN ({placeholders})"), tuple(["0"] + limpos))
        afetadas = max(0, int(cur.rowcount or 0))
        conn.commit()
        return afetadas
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def excluir_acompanhamento_expansao(registro_id):
    conn = get_conn(); cur = get_cursor(conn)
    try:
        cur.execute(q("SELECT id, filial FROM acompanhamento_expansao WHERE id=?"), (registro_id,))
        row = cur.fetchone()
        if not row:
            return None
        registro = dict(row)
        cur.execute(q("DELETE FROM acompanhamento_expansao WHERE id=?"), (registro_id,))
        if cur.rowcount == 0:
            conn.rollback()
            return None
        conn.commit()
        return registro
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def excluir_acompanhamento_expansao_em_lote(ids):
    ids_limpos = []
    for valor in ids or []:
        try:
            registro_id = int(valor)
        except (TypeError, ValueError):
            continue
        if registro_id > 0 and registro_id not in ids_limpos:
            ids_limpos.append(registro_id)
    if not ids_limpos:
        return [], []

    conn = get_conn(); cur = get_cursor(conn)
    try:
        placeholders = ",".join(["?"] * len(ids_limpos))
        cur.execute(q(f"SELECT id, filial FROM acompanhamento_expansao WHERE id IN ({placeholders})"), tuple(ids_limpos))
        encontrados = [dict(r) for r in cur.fetchall()]
        encontrados_ids = {int(r.get('id') or 0) for r in encontrados}
        nao_encontrados = [i for i in ids_limpos if i not in encontrados_ids]
        if encontrados:
            cur.execute(q(f"DELETE FROM acompanhamento_expansao WHERE id IN ({placeholders})"), tuple(ids_limpos))
        conn.commit()
        return encontrados, nao_encontrados
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


# ---------------------------------------------------------------------
# Auditoria de importações / saúde do sistema
# ---------------------------------------------------------------------

def registrar_importacao(tipo, arquivo, total_linhas=0, validas=0, criadas=0, atualizadas=0, ignoradas=0, usuario=None, status="concluida", detalhes=None):
    conn=get_conn(); cur=get_cursor(conn)
    try:
        cur.execute(q("INSERT INTO importacoes (tipo,arquivo,total_linhas,validas,criadas,atualizadas,ignoradas,usuario,status,detalhes,data_hora,site_area) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)"),
                    (tipo,arquivo,int(total_linhas or 0),int(validas or 0),int(criadas or 0),int(atualizadas or 0),int(ignoradas or 0),usuario,status,detalhes,datetime.now().strftime("%Y-%m-%d %H:%M:%S"),get_site_area()))
        conn.commit()
    except Exception:
        conn.rollback(); raise
    finally:
        cur.close(); conn.close()

def listar_importacoes_recentes(limite=20):
    conn=get_conn(); cur=get_cursor(conn)
    try:
        cur.execute(q("SELECT * FROM importacoes WHERE site_area = ? ORDER BY id DESC LIMIT ?"), (get_site_area(), int(limite or 20)))
        return [dict(r) for r in cur.fetchall()]
    finally:
        cur.close(); conn.close()

def obter_saude_sistema():
    """Resumo de saúde e integridade respeitando o ambiente operacional atual."""
    conn=get_conn(); cur=get_cursor(conn)
    try:
        site = get_site_area()
        cur.execute("SELECT 1 AS ok")
        _=cur.fetchone()

        contagens={}
        # Filiais são uma base compartilhada; os demais domínios são isolados por site_area.
        cur.execute(q("SELECT COUNT(*) AS total FROM itens WHERE site_area = ?"), (site,))
        contagens["itens"] = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
        cur.execute(q("SELECT COUNT(*) AS total FROM produtos WHERE site_area = ?"), (site,))
        contagens["produtos"] = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
        cur.execute(q("SELECT COUNT(*) AS total FROM movimentacoes WHERE site_area = ?"), (site,))
        contagens["movimentacoes"] = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
        cur.execute("SELECT COUNT(*) AS total FROM filiais")
        contagens["filiais"] = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)

        if site == "estoque_cd":
            # Imobilizados e inauguração não fazem parte do escopo atual do CD.
            contagens["imobilizados"] = 0
            cur.execute("SELECT COUNT(*) AS total FROM filiais WHERE COALESCE(TRIM(uf),'') = ''")
            filiais_sem_uf = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            cur.execute("SELECT COUNT(*) AS total FROM filiais WHERE ativo IN ('1','inaugurar','pendente') AND COALESCE(TRIM(bandeira),'') = ''")
            filiais_sem_bandeira = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            cur.execute(q("SELECT COUNT(*) AS total FROM itens WHERE site_area = ? AND COALESCE(TRIM(local),'') = ''"), (site,))
            itens_sem_local = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            cur.execute(q("SELECT COUNT(*) AS total FROM itens WHERE site_area = ? AND (COALESCE(TRIM(armazenagem),'') = '' OR UPPER(TRIM(armazenagem)) <> 'CD')"), (site,))
            armazenamento_invalido = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            inconsistencias = {
                "filiais_sem_uf": filiais_sem_uf,
                "filiais_sem_bandeira": filiais_sem_bandeira,
                "inauguracoes_sem_data": 0,
                "itens_sem_local": itens_sem_local,
                "armazenamento_invalido": armazenamento_invalido,
                "total": filiais_sem_uf + filiais_sem_bandeira + itens_sem_local + armazenamento_invalido,
            }
        else:
            cur.execute(q("SELECT COUNT(*) AS total FROM imobilizados WHERE site_area = ?"), (site,))
            contagens["imobilizados"] = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            cur.execute("SELECT COUNT(*) AS total FROM filiais WHERE COALESCE(TRIM(uf),'') = ''")
            filiais_sem_uf = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            cur.execute("SELECT COUNT(*) AS total FROM filiais WHERE ativo IN ('1','inaugurar','pendente') AND COALESCE(TRIM(bandeira),'') = ''")
            filiais_sem_bandeira = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            cur.execute("SELECT COUNT(*) AS total FROM filiais WHERE ativo = 'inaugurar' AND COALESCE(TRIM(previsao_abertura),'') = ''")
            inaug_sem_data = int(_valor_escalar(cur.fetchone(), "total", 0) or 0)
            inconsistencias = {
                "filiais_sem_uf": filiais_sem_uf,
                "filiais_sem_bandeira": filiais_sem_bandeira,
                "inauguracoes_sem_data": inaug_sem_data,
                "total": filiais_sem_uf + filiais_sem_bandeira + inaug_sem_data,
            }

        cur.execute(q("SELECT data_hora FROM movimentacoes WHERE site_area = ? ORDER BY id DESC LIMIT 1"), (site,))
        row=cur.fetchone(); ultima_mov=(dict(row).get('data_hora') if row and hasattr(row,'keys') else (row[0] if row else None))
        cur.execute(q("SELECT data_hora, tipo, arquivo, status FROM importacoes WHERE site_area = ? ORDER BY id DESC LIMIT 1"), (site,))
        row=cur.fetchone(); ultima_importacao=dict(row) if row else None
        return {
            "database":"PostgreSQL" if IS_PG else "SQLite",
            "database_ok":True,
            "site_area":site,
            "contagens":contagens,
            "inconsistencias":inconsistencias,
            "ultima_movimentacao":ultima_mov,
            "ultima_importacao":ultima_importacao,
        }
    finally:
        cur.close(); conn.close()

# ---------------------------------------------------------------------
# Usuários
# ---------------------------------------------------------------------

def listar_usuarios():
    conn = get_conn()
    cur = get_cursor(conn)
    # O último acesso considera somente autenticações efetivamente concluídas.
    # Falhas, bloqueios e etapas pendentes de MFA não contam como login.
    cur.execute(
        "SELECT u.id, u.username, u.role, u.criado_em, u.precisa_trocar_senha, u.email, u.whatsapp, "
        "COALESCE(u.mfa_enabled, '0') AS mfa_enabled, u.mfa_configurado_em, COALESCE(u.ambiente_acesso, 'expansao') AS ambiente_acesso, "
        "(SELECT MAX(le.data_hora) FROM login_eventos le "
        " WHERE LOWER(le.username) = LOWER(u.username) AND le.resultado = 'sucesso') AS ultimo_login "
        "FROM usuarios u ORDER BY u.id"
    )
    linhas = cur.fetchall()
    usuarios = [dict(r) for r in linhas]
    cur.close()
    conn.close()
    return usuarios


def buscar_usuario_por_username(username):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM usuarios WHERE username = ?"), (username,))
    row = cur.fetchone()
    usuario = dict(row) if row else None
    cur.close()
    conn.close()
    return usuario


def buscar_usuario_por_id(user_id):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM usuarios WHERE id = ?"), (user_id,))
    row = cur.fetchone()
    usuario = dict(row) if row else None
    cur.close()
    conn.close()
    return usuario


def criar_usuario(username, password, role="user", email=None, whatsapp=None, ambiente_acesso="expansao"):
    conn = get_conn()
    cur = get_cursor(conn)
    if role == "admin":
        ambiente_acesso = "ambos"
    elif ambiente_acesso not in ("expansao", "estoque_cd"):
        ambiente_acesso = "expansao"
    cur.execute(
        q("INSERT INTO usuarios (username, password_hash, role, criado_em, precisa_trocar_senha, email, whatsapp, ambiente_acesso) "
          "VALUES (?, ?, ?, ?, ?, ?, ?, ?)"),
        (username, generate_password_hash(password), role, datetime.now().isoformat(), "1", str(email or '').strip() or None, str(whatsapp or '').strip() or None, ambiente_acesso),
    )
    conn.commit()
    cur.close()
    conn.close()


def atualizar_contato_usuario(user_id, email=None, whatsapp=None):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("UPDATE usuarios SET email=?, whatsapp=? WHERE id=?"),
                (str(email or '').strip() or None, str(whatsapp or '').strip() or None, int(user_id)))
    ok = cur.rowcount > 0
    conn.commit(); cur.close(); conn.close()
    return ok


def salvar_mfa_usuario(user_id, secret_protegido, recovery_codes_json):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("UPDATE usuarios SET mfa_enabled = '1', mfa_secret = ?, mfa_recovery_codes = ?, mfa_configurado_em = ? WHERE id = ?"),
        (secret_protegido, recovery_codes_json, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), user_id),
    )
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def desativar_mfa_usuario(user_id):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("UPDATE usuarios SET mfa_enabled = '0', mfa_secret = NULL, mfa_recovery_codes = NULL, mfa_configurado_em = NULL WHERE id = ?"),
        (user_id,),
    )
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def atualizar_codigos_recuperacao_mfa(user_id, recovery_codes_json):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("UPDATE usuarios SET mfa_recovery_codes = ? WHERE id = ?"),
        (recovery_codes_json, user_id),
    )
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def trocar_senha(user_id, nova_senha):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(
        q("UPDATE usuarios SET password_hash = ?, precisa_trocar_senha = '0' WHERE id = ?"),
        (generate_password_hash(nova_senha), user_id),
    )
    conn.commit()
    cur.close()
    conn.close()


def forcar_troca_senha(user_id):
    """Marca um usuário já existente para ser obrigado a trocar a senha no próximo login."""
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("UPDATE usuarios SET precisa_trocar_senha = '1' WHERE id = ?"), (user_id,))
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def excluir_usuario(user_id):
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("DELETE FROM usuarios WHERE id = ?"), (user_id,))
    afetadas = cur.rowcount
    conn.commit()
    cur.close()
    conn.close()
    return afetadas > 0


def contar_admins():
    conn = get_conn()
    cur = get_cursor(conn)
    cur.execute(q("SELECT COUNT(*) as total FROM usuarios WHERE role = ?"), ("admin",))
    row = cur.fetchone()
    total = row["total"] if IS_PG or isinstance(row, dict) else row[0]
    cur.close()
    conn.close()
    return total


# ---------------------------------------------------------------------
# Central de Pendências e Ações
# ---------------------------------------------------------------------

def listar_pendencias_acoes():
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute("SELECT * FROM pendencias_acoes ORDER BY CASE prioridade WHEN 'CRITICA' THEN 1 WHEN 'ALTA' THEN 2 WHEN 'MEDIA' THEN 3 ELSE 4 END, CASE WHEN prazo IS NULL OR prazo='' THEN 1 ELSE 0 END, prazo, id DESC")
    linhas=[dict(x) for x in cur.fetchall()]
    cur.close(); conn.close()
    return linhas


def buscar_pendencia_acao(pendencia_id):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("SELECT * FROM pendencias_acoes WHERE id=?"),(int(pendencia_id),))
    row=cur.fetchone(); out=dict(row) if row else None
    cur.close(); conn.close(); return out


def criar_pendencia_acao(dados, usuario):
    agora=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    status=str(dados.get('status') or 'ABERTA').strip().upper()
    prioridade=str(dados.get('prioridade') or 'MEDIA').strip().upper()
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("""INSERT INTO pendencias_acoes
        (filial,titulo,descricao,responsavel,prazo,prioridade,status,origem,criado_por,criado_em,atualizado_por,atualizado_em,concluido_em)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)"""),(
        str(dados.get('filial') or '').strip(), str(dados.get('titulo') or '').strip(),
        str(dados.get('descricao') or '').strip(), str(dados.get('responsavel') or '').strip(),
        str(dados.get('prazo') or '').strip(), prioridade, status,
        str(dados.get('origem') or 'MANUAL').strip().upper(), usuario, agora, usuario, agora,
        agora if status=='CONCLUIDA' else None,
    ))
    pid=cur.lastrowid
    if IS_PG and not pid:
        cur.execute("SELECT currval(pg_get_serial_sequence('pendencias_acoes','id')) AS id"); pid=cur.fetchone()['id']
    conn.commit(); cur.close(); conn.close(); return buscar_pendencia_acao(pid)


def atualizar_pendencia_acao(pendencia_id, dados, usuario):
    atual=buscar_pendencia_acao(pendencia_id)
    if not atual: return None
    agora=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    valores={}
    for campo in ('filial','titulo','descricao','responsavel','prazo','prioridade','status'):
        if campo in dados:
            valores[campo]=str(dados.get(campo) or '').strip()
    if 'prioridade' in valores: valores['prioridade']=valores['prioridade'].upper()
    if 'status' in valores: valores['status']=valores['status'].upper()
    if not valores: return atual
    sets=[]; params=[]
    for k,v in valores.items(): sets.append(f"{k}=?"); params.append(v)
    sets += ['atualizado_por=?','atualizado_em=?']; params += [usuario,agora]
    novo_status=valores.get('status',str(atual.get('status') or '').upper())
    if novo_status=='CONCLUIDA' and str(atual.get('status') or '').upper()!='CONCLUIDA':
        sets.append('concluido_em=?'); params.append(agora)
    elif novo_status!='CONCLUIDA' and str(atual.get('status') or '').upper()=='CONCLUIDA':
        sets.append('concluido_em=?'); params.append(None)
    params.append(int(pendencia_id))
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q(f"UPDATE pendencias_acoes SET {', '.join(sets)} WHERE id=?"),tuple(params))
    conn.commit(); cur.close(); conn.close(); return buscar_pendencia_acao(pendencia_id)


def excluir_pendencia_acao(pendencia_id):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("DELETE FROM pendencia_comentarios WHERE pendencia_id=?"),(int(pendencia_id),))
    cur.execute(q("DELETE FROM pendencia_evidencias WHERE pendencia_id=?"),(int(pendencia_id),))
    cur.execute(q("DELETE FROM pendencias_acoes WHERE id=?"),(int(pendencia_id),))
    n=cur.rowcount; conn.commit(); cur.close(); conn.close(); return n>0


def listar_comentarios_pendencia(pendencia_id):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("SELECT * FROM pendencia_comentarios WHERE pendencia_id=? ORDER BY id DESC"),(int(pendencia_id),))
    out=[dict(x) for x in cur.fetchall()]; cur.close(); conn.close(); return out


def adicionar_comentario_pendencia(pendencia_id, comentario, usuario):
    agora=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("INSERT INTO pendencia_comentarios (pendencia_id,comentario,usuario,data_hora) VALUES (?,?,?,?)"),(int(pendencia_id),str(comentario).strip(),usuario,agora))
    conn.commit(); cur.close(); conn.close(); return listar_comentarios_pendencia(pendencia_id)


def listar_evidencias_pendencia(pendencia_id):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("SELECT id,pendencia_id,titulo,referencia,arquivo_nome,mime_type,usuario,data_hora FROM pendencia_evidencias WHERE pendencia_id=? ORDER BY id DESC"),(int(pendencia_id),))
    out=[dict(x) for x in cur.fetchall()]; cur.close(); conn.close(); return out


def adicionar_evidencia_pendencia(pendencia_id, titulo, referencia, usuario, arquivo_nome=None, mime_type=None, conteudo=None):
    agora=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("INSERT INTO pendencia_evidencias (pendencia_id,titulo,referencia,arquivo_nome,mime_type,conteudo,usuario,data_hora) VALUES (?,?,?,?,?,?,?,?)"),(int(pendencia_id),str(titulo).strip(),str(referencia or '').strip(),arquivo_nome,mime_type,conteudo,usuario,agora))
    conn.commit(); cur.close(); conn.close(); return listar_evidencias_pendencia(pendencia_id)


def obter_arquivo_evidencia(evidencia_id):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("SELECT id,pendencia_id,titulo,arquivo_nome,mime_type,conteudo FROM pendencia_evidencias WHERE id=?"),(int(evidencia_id),))
    row=cur.fetchone(); out=dict(row) if row else None
    cur.close(); conn.close(); return out


def excluir_evidencia_pendencia(evidencia_id):
    conn=get_conn(); cur=get_cursor(conn); cur.execute(q("DELETE FROM pendencia_evidencias WHERE id=?"),(int(evidencia_id),)); n=cur.rowcount
    conn.commit(); cur.close(); conn.close(); return n>0


def reservar_notificacao_pendencia(pendencia_id, canal, gatilho, destinatario, fingerprint):
    """Reserva um envio de forma atômica. False significa que já foi processado."""
    conn=get_conn(); cur=get_cursor(conn); agora=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    try:
        cur.execute(q("INSERT INTO pendencia_notificacoes (pendencia_id,canal,gatilho,destinatario,fingerprint,status,detalhe,enviado_em) VALUES (?,?,?,?,?,?,?,?)"),
                    (int(pendencia_id),str(canal),str(gatilho),str(destinatario),str(fingerprint),'PROCESSANDO','',agora))
        conn.commit(); ok=True
    except Exception:
        conn.rollback(); ok=False
    cur.close(); conn.close(); return ok


def concluir_notificacao_pendencia(fingerprint, status, detalhe=''):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("UPDATE pendencia_notificacoes SET status=?, detalhe=?, enviado_em=? WHERE fingerprint=?"),
                (str(status),str(detalhe or '')[:2000],datetime.now().strftime('%Y-%m-%d %H:%M:%S'),str(fingerprint)))
    conn.commit(); cur.close(); conn.close()


def liberar_notificacao_pendencia(fingerprint):
    conn=get_conn(); cur=get_cursor(conn)
    cur.execute(q("DELETE FROM pendencia_notificacoes WHERE fingerprint=? AND status='PROCESSANDO'"),(str(fingerprint),))
    conn.commit(); cur.close(); conn.close()


def listar_notificacoes_pendencias(limit=250, pendencia_id=None):
    conn=get_conn(); cur=get_cursor(conn)
    if pendencia_id is None:
        cur.execute(q("SELECT * FROM pendencia_notificacoes ORDER BY id DESC LIMIT ?"),(int(limit),))
    else:
        cur.execute(q("SELECT * FROM pendencia_notificacoes WHERE pendencia_id=? ORDER BY id DESC LIMIT ?"),(int(pendencia_id),int(limit)))
    rows=[dict(r) for r in cur.fetchall()]; cur.close(); conn.close(); return rows


# ---------------------------------------------------------------------
# Estoque CD — operação, recebimento, transferências e inventário (v1.8.0)
# ---------------------------------------------------------------------

def _qtd_inteira(valor):
    try:
        return int(float(valor or 0))
    except (TypeError, ValueError):
        return 0


def listar_estoque_cd_agrupado(local=None, somente_saldo=True):
    """Consolida o estoque CD por Centro de Distribuição e código."""
    if get_site_area() != "estoque_cd":
        return []
    itens = listar_itens()
    grupos = {}
    for item in itens:
        if local and str(item.get("local") or "").strip() != str(local).strip():
            continue
        qtd = _qtd_inteira(item.get("qtde"))
        if somente_saldo and qtd <= 0:
            continue
        chave = (str(item.get("local") or "").strip(), str(item.get("codigo") or "").strip())
        if not chave[1]:
            continue
        g = grupos.setdefault(chave, {
            "local": chave[0],
            "codigo": chave[1],
            "descricao": str(item.get("descricao") or "").strip(),
            "qtde": 0,
            "uf": str(item.get("localizacao") or "").strip(),
            "endereco_rua": str(item.get("endereco_rua") or "").strip(),
            "endereco_corredor": str(item.get("endereco_corredor") or "").strip(),
            "endereco_prateleira": str(item.get("endereco_prateleira") or "").strip(),
            "endereco_posicao": str(item.get("endereco_posicao") or "").strip(),
        })
        g["qtde"] += qtd
        if not g["descricao"] and item.get("descricao"):
            g["descricao"] = str(item.get("descricao") or "").strip()
    return sorted(grupos.values(), key=lambda x: (x.get("local") or "", _chave_codigo_natural(x.get("codigo"))))


def receber_itens_cd(dados, usuario):
    """Registra um recebimento físico no CD e cria uma linha por unidade."""
    if get_site_area() != "estoque_cd":
        raise ValueError("Operação disponível apenas no ambiente Estoque CD.")
    dados = dict(dados or {})
    codigo = str(dados.get("codigo") or "").strip()
    descricao = str(dados.get("descricao") or "").strip()
    local = str(dados.get("local") or "").strip()
    uf = str(dados.get("localizacao") or "").strip().upper()
    nf = str(dados.get("nf_entrada") or "").strip()
    fornecedor = str(dados.get("fornecedor") or "").strip()
    responsavel = str(dados.get("responsavel") or usuario or "").strip()
    data_entrada = str(dados.get("data_entrada") or datetime.now().strftime("%Y-%m-%d")).strip()
    codigo_barras = str(dados.get("codigo_barras") or "").strip()
    lote = str(dados.get("lote_recebimento") or datetime.now().strftime("REC-%Y%m%d%H%M%S")).strip()

    # Quantidade precisa ser inteira e positiva. A implementação anterior
    # transformava 0 em 1 e truncava decimais, o que podia criar saldo indevido.
    bruto_quantidade = dados.get("quantidade") if dados.get("quantidade") is not None else dados.get("qtde")
    try:
        numero_quantidade = float(str(bruto_quantidade or "").strip().replace(",", "."))
    except (TypeError, ValueError):
        raise ValueError("Informe uma quantidade inteira maior que zero.")
    if numero_quantidade <= 0 or not numero_quantidade.is_integer():
        raise ValueError("Informe uma quantidade inteira maior que zero.")
    quantidade = int(numero_quantidade)

    if not codigo or not descricao or not local or not uf:
        raise ValueError("Código, descrição, Centro de Distribuição e UF são obrigatórios.")
    if not responsavel:
        raise ValueError("Informe o responsável pelo recebimento.")

    try:
        data_recebimento = datetime.strptime(data_entrada, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        raise ValueError("Informe uma data de entrada válida.")
    if data_recebimento > datetime.now().date():
        raise ValueError("A data de entrada não pode ser futura.")

    campos = [
        "codigo", "descricao", "qtde", "localizacao", "nf_entrada", "data_entrada",
        "nf_saida", "data_saida", "vd_loja", "local", "armazenagem", "status",
        "nro_imobilizado", "nro_serie", "nro_patrimonio", "tipo_estoque", "criado_por",
        "pedido", "val_aquis", "chamado", "filial_destino",
        "endereco_rua", "endereco_corredor", "endereco_prateleira", "endereco_posicao",
        "fornecedor", "codigo_barras", "lote_recebimento", "recebimento_responsavel",
        "site_area",
    ]
    base = {
        "codigo": codigo, "descricao": descricao, "qtde": "1", "localizacao": uf,
        "nf_entrada": nf, "data_entrada": data_entrada, "nf_saida": "", "data_saida": "",
        "vd_loja": "", "local": local, "armazenagem": "CD", "status": "Disponível",
        "nro_imobilizado": "", "nro_serie": "", "nro_patrimonio": "",
        "tipo_estoque": "Estoque CD", "criado_por": usuario,
        "pedido": str(dados.get("pedido") or "").strip(),
        "val_aquis": str(dados.get("val_aquis") or "").strip(),
        "chamado": str(dados.get("chamado") or "").strip(),
        "filial_destino": "",
        "endereco_rua": str(dados.get("endereco_rua") or "").strip(),
        "endereco_corredor": str(dados.get("endereco_corredor") or "").strip(),
        "endereco_prateleira": str(dados.get("endereco_prateleira") or "").strip(),
        "endereco_posicao": str(dados.get("endereco_posicao") or "").strip(),
        "fornecedor": fornecedor, "codigo_barras": codigo_barras,
        "lote_recebimento": lote, "recebimento_responsavel": responsavel,
        "site_area": get_site_area(),
    }

    conn = get_conn()
    cur = get_cursor(conn)
    try:
        valores = [[base.get(c, "") for c in campos] for _ in range(quantidade)]
        if IS_PG:
            retornos = psycopg2.extras.execute_values(
                cur,
                f"INSERT INTO itens ({', '.join(campos)}) VALUES %s RETURNING id",
                valores, page_size=500, fetch=True,
            )
            ids = _ids_retornados_lote(retornos)
        else:
            ids = []
            sql = q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})")
            for valores_item in valores:
                cur.execute(sql, valores_item)
                ids.append(cur.lastrowid)

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        endereco = " / ".join(
            str(base.get(c) or "").strip()
            for c in ("endereco_rua", "endereco_corredor", "endereco_prateleira", "endereco_posicao")
            if str(base.get(c) or "").strip()
        )
        obs = (
            f"Recebimento no {local} · lote {lote}"
            + (f" · NF/documento {nf}" if nf else " · sem NF/documento")
            + (f" · fornecedor {fornecedor}" if fornecedor else "")
            + (f" · endereço {endereco}" if endereco else "")
        )
        movs = [
            (item_id, "recebimento", "1", usuario, agora, obs, "itens", get_site_area(),
             None, local, nf, fornecedor, responsavel, lote)
            for item_id in ids
        ]
        if movs:
            if IS_PG:
                psycopg2.extras.execute_values(
                    cur,
                    "INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,"
                    "local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia) VALUES %s",
                    movs, page_size=1000,
                )
            else:
                cur.executemany(
                    q("INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,"
                      "local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia) "
                      "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)"),
                    movs,
                )
        conn.commit()
        return {"criados": len(ids), "ids": ids, "lote": lote, "local": local, "codigo": codigo}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()


def movimentar_itens_cd(codigo, quantidade, local_origem, destino_tipo, destino, usuario,
                        nf_documento="", data_movimento=None, responsavel="", referencia="",
                        endereco_destino=None, uf_destino=""):
    """Movimenta unidades do CD para outro CD ou para uma filial."""
    if get_site_area() != "estoque_cd":
        raise ValueError("Operação disponível apenas no ambiente Estoque CD.")
    codigo = str(codigo or "").strip()
    local_origem = str(local_origem or "").strip()
    destino_tipo = str(destino_tipo or "").strip().lower()
    destino = str(destino or "").strip()
    nf_documento = str(nf_documento or "").strip()
    responsavel = str(responsavel or usuario or "").strip()
    referencia = str(referencia or "").strip()
    data_movimento = str(data_movimento or datetime.now().strftime("%Y-%m-%d")).strip()
    try:
        quantidade = int(quantidade)
    except (TypeError, ValueError):
        quantidade = 0
    if quantidade <= 0:
        raise ValueError("Informe uma quantidade maior que zero.")
    if not codigo or not local_origem or not destino:
        raise ValueError("Código, CD de origem e destino são obrigatórios.")
    if destino_tipo not in {"cd", "filial"}:
        raise ValueError("Tipo de destino inválido.")
    if destino_tipo == "cd" and destino == local_origem:
        raise ValueError("O CD de destino deve ser diferente do CD de origem.")

    conn = get_conn()
    cur = get_cursor(conn)
    try:
        sql = "SELECT * FROM itens WHERE site_area = ? AND local = ? AND codigo = ? ORDER BY id"
        if IS_PG:
            sql += " FOR UPDATE"
        cur.execute(q(sql), (get_site_area(), local_origem, codigo))
        disponiveis = []
        for row in cur.fetchall():
            item = dict(row)
            if _qtd_inteira(item.get("qtde")) > 0 and str(item.get("status") or "").strip().lower() != "enviado":
                disponiveis.append(item)
            if len(disponiveis) >= quantidade:
                break
        if len(disponiveis) < quantidade:
            raise ValueError(
                f"Saldo insuficiente no CD de origem. Disponível: {len(disponiveis)} unidade(s); solicitado: {quantidade}."
            )

        agora = datetime.now().strftime("%Y-%m-%d %H:%M")
        ids = []
        for item in disponiveis[:quantidade]:
            item_id = int(item["id"])
            ids.append(item_id)
            if destino_tipo == "cd":
                end = dict(endereco_destino or {})
                cur.execute(q("""
                    UPDATE itens
                       SET local=?, localizacao=?, status='Disponível', armazenagem='CD',
                           endereco_rua=?, endereco_corredor=?, endereco_prateleira=?, endereco_posicao=?,
                           atualizado_por=?, atualizado_em=?
                     WHERE id=? AND site_area=?
                """), (
                    destino, str(uf_destino or "").strip().upper(),
                    str(end.get("rua") or "").strip(), str(end.get("corredor") or "").strip(),
                    str(end.get("prateleira") or "").strip(), str(end.get("posicao") or "").strip(),
                    usuario, agora, item_id, get_site_area(),
                ))
                tipo = "transferencia_cd"
                obs = f"Transferência de {local_origem} para {destino}"
                local_destino = destino
            else:
                cur.execute(q("""
                    UPDATE itens
                       SET qtde='0', status='Enviado', nf_saida=?, data_saida=?, filial_destino=?,
                           vd_loja=?, atualizado_por=?, atualizado_em=?
                     WHERE id=? AND site_area=?
                """), (
                    nf_documento, data_movimento, destino, responsavel,
                    usuario, agora, item_id, get_site_area(),
                ))
                tipo = "saida_filial"
                obs = f"Saída do {local_origem} para filial {destino}"
                local_destino = f"Filial {destino}"

            cur.execute(q("""
                INSERT INTO movimentacoes
                    (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,
                     local_origem,local_destino,nf_documento,fornecedor,responsavel,referencia)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """), (
                item_id, tipo, "1", usuario, agora, obs, "itens", get_site_area(),
                local_origem, local_destino, nf_documento, None, responsavel, referencia,
            ))
        conn.commit()
        return {"movimentados": len(ids), "ids": ids, "destino_tipo": destino_tipo, "destino": destino}
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()


def preparar_inventario_cd(local):
    if get_site_area() != "estoque_cd":
        return []
    return listar_estoque_cd_agrupado(local=local, somente_saldo=True)


def salvar_inventario_cd(local, contagens, usuario, ajustar=False, observacao="", uf=""):
    """Conclui um inventário e, opcionalmente, ajusta o saldo físico."""
    if get_site_area() != "estoque_cd":
        raise ValueError("Inventário disponível apenas no ambiente Estoque CD.")
    local = str(local or "").strip()
    if not local:
        raise ValueError("Selecione o Centro de Distribuição.")
    contagens = list(contagens or [])
    esperado_rows = {x["codigo"]: x for x in preparar_inventario_cd(local)}
    enviados = {}
    for row in contagens:
        codigo = str(row.get("codigo") or "").strip()
        if not codigo:
            continue
        try:
            contado = max(0, int(float(row.get("contado") or 0)))
        except (TypeError, ValueError):
            raise ValueError(f"Contagem inválida para o código {codigo}.")
        enviados[codigo] = {
            "codigo": codigo,
            "descricao": str(row.get("descricao") or esperado_rows.get(codigo, {}).get("descricao") or "").strip(),
            "contado": contado,
        }
    codigos = sorted(set(esperado_rows) | set(enviados), key=_chave_codigo_natural)
    if not codigos:
        raise ValueError("Não existem itens para inventariar neste CD.")

    conn = get_conn()
    cur = get_cursor(conn)
    agora = datetime.now().strftime("%Y-%m-%d %H:%M")
    try:
        if IS_PG:
            cur.execute(q("""
                INSERT INTO inventarios_cd
                    (local,status,iniciado_por,iniciado_em,concluido_por,concluido_em,observacao,divergencias,ajustado,site_area)
                VALUES (?,?,?,?,?,?,?,?,?,?) RETURNING id
            """), (local, "CONCLUIDO", usuario, agora, usuario, agora, str(observacao or "").strip(), 0, "1" if ajustar else "0", get_site_area()))
            inventario_id = int(cur.fetchone()["id"])
        else:
            cur.execute(q("""
                INSERT INTO inventarios_cd
                    (local,status,iniciado_por,iniciado_em,concluido_por,concluido_em,observacao,divergencias,ajustado,site_area)
                VALUES (?,?,?,?,?,?,?,?,?,?)
            """), (local, "CONCLUIDO", usuario, agora, usuario, agora, str(observacao or "").strip(), 0, "1" if ajustar else "0", get_site_area()))
            inventario_id = int(cur.lastrowid)

        divergencias = 0
        resultados = []
        for codigo in codigos:
            ref = esperado_rows.get(codigo, {})
            esperado = int(ref.get("qtde") or 0)
            contado = int(enviados.get(codigo, {}).get("contado", 0))
            descricao = str(enviados.get(codigo, {}).get("descricao") or ref.get("descricao") or "").strip()
            diferenca = contado - esperado
            resultado = "OK" if diferenca == 0 else ("SOBRA" if diferenca > 0 else "FALTA")
            if diferenca:
                divergencias += 1

            if ajustar and diferenca != 0:
                if diferenca > 0:
                    # Ajuste positivo: cria unidades físicas adicionais.
                    campos = [
                        "codigo","descricao","qtde","localizacao","nf_entrada","data_entrada","nf_saida","data_saida",
                        "vd_loja","local","armazenagem","status","nro_imobilizado","nro_serie","nro_patrimonio",
                        "tipo_estoque","criado_por","pedido","val_aquis","chamado","filial_destino",
                        "endereco_rua","endereco_corredor","endereco_prateleira","endereco_posicao","fornecedor",
                        "codigo_barras","lote_recebimento","recebimento_responsavel","site_area"
                    ]
                    base = {
                        "codigo": codigo, "descricao": descricao, "qtde": "1", "localizacao": str(uf or ref.get("uf") or "").strip().upper(),
                        "nf_entrada": "", "data_entrada": datetime.now().strftime("%Y-%m-%d"), "nf_saida": "", "data_saida": "",
                        "vd_loja": "", "local": local, "armazenagem": "CD", "status": "Disponível",
                        "nro_imobilizado": "", "nro_serie": "", "nro_patrimonio": "", "tipo_estoque": "Estoque CD",
                        "criado_por": usuario, "pedido": "", "val_aquis": "", "chamado": "", "filial_destino": "",
                        "endereco_rua": str(ref.get("endereco_rua") or ""), "endereco_corredor": str(ref.get("endereco_corredor") or ""),
                        "endereco_prateleira": str(ref.get("endereco_prateleira") or ""), "endereco_posicao": str(ref.get("endereco_posicao") or ""),
                        "fornecedor": "", "codigo_barras": "", "lote_recebimento": f"INV-{inventario_id}",
                        "recebimento_responsavel": usuario, "site_area": get_site_area(),
                    }
                    for _ in range(diferenca):
                        valores = [base.get(c, "") for c in campos]
                        if IS_PG:
                            cur.execute(q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))}) RETURNING id"), valores)
                            item_id = int(cur.fetchone()["id"])
                        else:
                            cur.execute(q(f"INSERT INTO itens ({', '.join(campos)}) VALUES ({', '.join(['?'] * len(campos))})"), valores)
                            item_id = int(cur.lastrowid)
                        cur.execute(q("""
                            INSERT INTO movimentacoes
                                (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,local_origem,local_destino,responsavel,referencia)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
                        """), (item_id, "inventario_ajuste_entrada", "1", usuario, agora,
                               f"Ajuste positivo do inventário #{inventario_id}", "itens", get_site_area(),
                               None, local, usuario, f"Inventário #{inventario_id}"))
                else:
                    necessario = abs(diferenca)
                    sql = "SELECT * FROM itens WHERE site_area=? AND local=? AND codigo=? ORDER BY id DESC"
                    if IS_PG:
                        sql += " FOR UPDATE"
                    cur.execute(q(sql), (get_site_area(), local, codigo))
                    disponiveis = [dict(r) for r in cur.fetchall() if _qtd_inteira(dict(r).get("qtde")) > 0]
                    for item in disponiveis[:necessario]:
                        cur.execute(q("UPDATE itens SET qtde='0', status='Ajuste inventário', atualizado_por=?, atualizado_em=? WHERE id=? AND site_area=?"),
                                    (usuario, agora, int(item["id"]), get_site_area()))
                        cur.execute(q("""
                            INSERT INTO movimentacoes
                                (item_id,tipo,quantidade,usuario,data_hora,observacao,tabela,site_area,local_origem,local_destino,responsavel,referencia)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
                        """), (int(item["id"]), "inventario_ajuste_saida", "1", usuario, agora,
                               f"Ajuste negativo do inventário #{inventario_id}", "itens", get_site_area(),
                               local, None, usuario, f"Inventário #{inventario_id}"))

            cur.execute(q("""
                INSERT INTO inventario_itens_cd
                    (inventario_id,codigo,descricao,esperado,contado,diferenca,resultado,ajustado,atualizado_por,atualizado_em,site_area)
                VALUES (?,?,?,?,?,?,?,?,?,?,?)
            """), (
                inventario_id, codigo, descricao, esperado, contado, diferenca, resultado,
                "1" if ajustar and diferenca != 0 else "0", usuario, agora, get_site_area(),
            ))
            resultados.append({
                "codigo": codigo, "descricao": descricao, "esperado": esperado,
                "contado": contado, "diferenca": diferenca, "resultado": resultado,
            })

        cur.execute(q("UPDATE inventarios_cd SET divergencias=? WHERE id=? AND site_area=?"),
                    (divergencias, inventario_id, get_site_area()))
        conn.commit()
        return {
            "id": inventario_id, "local": local, "divergencias": divergencias,
            "ajustado": bool(ajustar), "itens": resultados,
        }
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close()
        conn.close()


def listar_inventarios_cd(local=None, limite=100):
    if get_site_area() != "estoque_cd":
        return []
    conn = get_conn()
    cur = get_cursor(conn)
    filtros = ["site_area = ?"]
    params = [get_site_area()]
    if local:
        filtros.append("local = ?")
        params.append(str(local))
    params.append(max(1, min(int(limite), 1000)))
    cur.execute(q("SELECT * FROM inventarios_cd WHERE " + " AND ".join(filtros) + " ORDER BY id DESC LIMIT ?"), tuple(params))
    out = [dict(r) for r in cur.fetchall()]
    cur.close(); conn.close()
    return out


def listar_itens_inventario_cd(inventario_id):
    conn = get_conn(); cur = get_cursor(conn)
    cur.execute(q("SELECT * FROM inventario_itens_cd WHERE inventario_id=? AND site_area=? ORDER BY codigo"),
                (int(inventario_id), get_site_area()))
    out = [dict(r) for r in cur.fetchall()]
    cur.close(); conn.close()
    return out


def resumo_operacional_cd(local=None, dias_parado=90):
    """Resumo operacional usado pelo Dashboard do Estoque CD."""
    if get_site_area() != "estoque_cd":
        return {}
    local = str(local or "").strip()
    itens = listar_itens()
    if local:
        itens_scope = [i for i in itens if str(i.get("local") or "").strip() == local]
    else:
        itens_scope = list(itens)

    saldo = [i for i in itens_scope if _qtd_inteira(i.get("qtde")) > 0]
    total = sum(_qtd_inteira(i.get("qtde")) for i in saldo)
    codigos = sorted({str(i.get("codigo") or "").strip() for i in saldo if str(i.get("codigo") or "").strip()}, key=_chave_codigo_natural)
    produtos = {str(p.get("codigo") or "").strip(): p for p in listar_produtos()}

    por_cd = {}
    por_codigo_cd = {}
    sem_cd = 0
    for i in itens_scope:
        qtd = max(0, _qtd_inteira(i.get("qtde")))
        if qtd <= 0:
            continue
        cd = str(i.get("local") or "").strip()
        codigo = str(i.get("codigo") or "").strip()
        if not cd:
            sem_cd += qtd
        por_cd[cd or "Não informado"] = por_cd.get(cd or "Não informado", 0) + qtd
        por_codigo_cd[(cd, codigo)] = por_codigo_cd.get((cd, codigo), 0) + qtd

    # Estoque mínimo é considerado por CD. Quando há filtro, avalia apenas o CD
    # selecionado; em "Todos", mostra cada combinação CD/código abaixo do mínimo.
    cds_avaliados = [local] if local else sorted({cd for cd, _ in por_codigo_cd if cd})
    baixos = []
    for cd in cds_avaliados:
        for codigo, prod in produtos.items():
            minimo = max(0, _qtd_inteira(prod.get("estoque_minimo")))
            if minimo <= 0:
                continue
            atual = por_codigo_cd.get((cd, codigo), 0)
            if atual < minimo:
                baixos.append({
                    "local": cd, "codigo": codigo, "descricao": prod.get("descricao") or "",
                    "saldo": atual, "minimo": minimo, "faltam": minimo - atual,
                })
    baixos.sort(key=lambda x: (-x["faltam"], x["local"], _chave_codigo_natural(x["codigo"])))

    movimentos = listar_movimentacoes_recentes(5000, local=local or None)
    hoje = datetime.now().strftime("%Y-%m-%d")
    entradas_hoje = sum(_qtd_inteira(m.get("quantidade")) for m in movimentos
                        if str(m.get("data_hora") or "")[:10] == hoje and str(m.get("tipo") or "") in {"recebimento", "entrada", "inventario_ajuste_entrada"})
    saidas_hoje = sum(_qtd_inteira(m.get("quantidade")) for m in movimentos
                      if str(m.get("data_hora") or "")[:10] == hoje and str(m.get("tipo") or "") in {"saida", "saida_filial", "transferencia_cd", "inventario_ajuste_saida"})

    # Última movimentação por item para detectar estoque parado.
    ultima_por_item = {}
    for m in movimentos:
        item_id = str(m.get("item_id") or "")
        if item_id and item_id not in ultima_por_item:
            ultima_por_item[item_id] = str(m.get("data_hora") or "")[:10]
    limite_data = datetime.now() - timedelta(days=max(1, int(dias_parado)))
    parados = []
    for i in saldo:
        data_txt = ultima_por_item.get(str(i.get("id") or "")) or str(i.get("atualizado_em") or "")[:10] or str(i.get("data_entrada") or "")[:10]
        try:
            dt = datetime.strptime(data_txt, "%Y-%m-%d")
        except Exception:
            continue
        if dt <= limite_data:
            parados.append(i)

    sem_nf = sum(1 for m in movimentos if str(m.get("tipo") or "") in {"recebimento", "saida_filial", "transferencia_cd"}
                 and not str(m.get("nf_documento") or "").strip())

    inventarios = listar_inventarios_cd(local=local or None, limite=20)
    divergencias_inv = sum(int(x.get("divergencias") or 0) for x in inventarios[:1]) if inventarios else 0

    # Últimos recebimentos com dados do item atual quando possível.
    mapa_itens = {str(i.get("id")): i for i in itens}
    recebimentos = []
    for m in movimentos:
        if str(m.get("tipo") or "") not in {"recebimento", "entrada"}:
            continue
        ref = mapa_itens.get(str(m.get("item_id")), {})
        recebimentos.append({
            "data_hora": m.get("data_hora"), "codigo": ref.get("codigo") or "",
            "descricao": ref.get("descricao") or "", "local": m.get("local_destino") or ref.get("local") or "",
            "nf": m.get("nf_documento") or ref.get("nf_entrada") or "",
            "fornecedor": m.get("fornecedor") or ref.get("fornecedor") or "",
            "lote": m.get("referencia") or ref.get("lote_recebimento") or "",
            "responsavel": m.get("responsavel") or m.get("usuario") or "",
        })
        if len(recebimentos) >= 12:
            break

    alertas = []
    if baixos:
        alertas.append({"tipo": "danger", "titulo": f"{len(baixos)} item(ns) abaixo do mínimo", "detalhe": "Revise reposição ou transferência entre CDs."})
    if parados:
        alertas.append({"tipo": "warn", "titulo": f"{len(parados)} unidade(s) sem movimentação há {dias_parado}+ dias", "detalhe": "Avalie reaproveitamento, redistribuição ou inventário físico."})
    if sem_cd:
        alertas.append({"tipo": "danger", "titulo": f"{sem_cd} unidade(s) sem Centro de Distribuição", "detalhe": "Corrija o campo Local para manter o saldo confiável."})
    if sem_nf:
        alertas.append({"tipo": "warn", "titulo": f"{sem_nf} movimentação(ões) sem NF/documento", "detalhe": "Complete a rastreabilidade documental."})
    if divergencias_inv:
        alertas.append({"tipo": "danger", "titulo": f"{divergencias_inv} divergência(s) no último inventário", "detalhe": "Abra o relatório de inventário para conferir as diferenças."})
    if not alertas:
        alertas.append({"tipo": "ok", "titulo": "Operação sem alertas críticos", "detalhe": "Os principais controles do CD estão dentro das regras cadastradas."})

    return {
        "local_filtro": local,
        "estoque_total": total,
        "codigos_com_saldo": len(codigos),
        "produtos_total": len(produtos),
        "entradas_hoje": entradas_hoje,
        "saidas_hoje": saidas_hoje,
        "estoque_baixo": len(baixos),
        "itens_parados": len(parados),
        "sem_cd": sem_cd,
        "mov_sem_nf": sem_nf,
        "divergencias_inventario": divergencias_inv,
        "por_cd": [{"local": k, "qtde": v} for k, v in sorted(por_cd.items(), key=lambda kv: (-kv[1], kv[0]))],
        "baixos": baixos,
        "alertas": alertas,
        "parados_detalhe": parados,
        "ultimos_recebimentos": recebimentos,
        "inventarios_recentes": inventarios[:8],
    }


# v11 — exclusões apenas da fila de Expedição; a loja e seus ativos permanecem intactos.
def _garantir_exclusoes_expedicao(cur):
    cur.execute("""CREATE TABLE IF NOT EXISTS expedicao_fila_excluida (
        site_area TEXT NOT NULL DEFAULT 'expansao',
        filial TEXT NOT NULL,
        excluido_por TEXT,
        excluido_em TEXT,
        PRIMARY KEY (site_area, filial)
    )""")


def listar_exclusoes_expedicao():
    conn = get_conn(); cur = get_cursor(conn)
    try:
        _garantir_exclusoes_expedicao(cur)
        cur.execute(q("SELECT filial, excluido_por, excluido_em FROM expedicao_fila_excluida WHERE site_area=? ORDER BY filial"), (get_site_area(),))
        linhas = [dict(row) for row in cur.fetchall()]
        conn.commit()
        return linhas
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


def definir_exclusao_expedicao(filial, excluir, usuario):
    codigo = str(filial or '').strip()
    if not codigo or len(codigo)>64:
        raise ValueError('Código de filial inválido.')
    conn = get_conn(); cur = get_cursor(conn)
    try:
        _garantir_exclusoes_expedicao(cur)
        if excluir:
            # Repetir a exclusão é inofensivo e mantém o autor original da ação.
            cur.execute(q('SELECT filial FROM expedicao_fila_excluida WHERE site_area=? AND filial=?'), (get_site_area(),codigo))
            if cur.fetchone() is None:
                cur.execute(q('INSERT INTO expedicao_fila_excluida (site_area,filial,excluido_por,excluido_em) VALUES (?,?,?,?)'),
                            (get_site_area(),codigo,str(usuario or 'sistema'),datetime.now().strftime('%Y-%m-%d %H:%M:%S')))
        else:
            cur.execute(q('DELETE FROM expedicao_fila_excluida WHERE site_area=? AND filial=?'), (get_site_area(),codigo))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        cur.close(); conn.close()


# v12 · Limpeza administrativa controlada, restrita ao ambiente Expansão.
def previa_limpeza_expansao():
    if get_site_area() != 'expansao':
        raise ValueError('Esta limpeza existe somente no ambiente Expansão.')
    conn=get_conn(); cur=get_cursor(conn)
    try:
        _garantir_exclusoes_expedicao(cur)
        cur.execute(q("SELECT COUNT(*) AS total FROM itens WHERE site_area=?"), ('expansao',))
        total=int(cur.fetchone()['total'] or 0)
        cur.execute(q("SELECT COUNT(*) AS total FROM acompanhamento_expansao WHERE TRIM(COALESCE(filial,''))<>''"))
        acomp=int(cur.fetchone()['total'] or 0)
        cur.execute(q("SELECT COUNT(*) AS total FROM expedicao_fila_excluida WHERE site_area=?"), ('expansao',))
        excl=int(cur.fetchone()['total'] or 0)
        reservas=_reservas_dos_itens(cur)
        cur.execute(q('SELECT codigo,descricao,qtde,status FROM itens WHERE site_area=? ORDER BY codigo,descricao'),('expansao',))
        grupos={}
        for row in cur.fetchall():
            chave=(row['codigo'],row['descricao'])
            grupo=grupos.setdefault(chave,{'codigo':chave[0],'descricao':chave[1],'registros':0,'unidades':0})
            grupo['registros']+=1
            if str(row['status'] or '').strip().lower()!='enviado':
                try:grupo['unidades']+=max(0,float(str(row['qtde'] or 0).replace(',','.')))
                except (ValueError,TypeError):pass
        produtos=list(grupos.values())
        conn.commit()
        return {'itens_estoque_expansao':total,'registros_acompanhamento':acomp,'filiais_ja_ocultas':excl,'reservas_vinculadas':len(reservas),'produtos':produtos}
    except Exception:
        conn.rollback(); raise
    finally:
        cur.close(); conn.close()


def zerar_fila_e_estoque_expansao(usuario):
    """Operação atômica: oculta todas as filiais atuais da fila e exclui
    somente itens.site_area='expansao'. Não altera CD, imobilizados,
    produtos, cadastro de filiais, acompanhamento nem históricos anteriores.
    """
    if get_site_area() != 'expansao':
        raise ValueError('Não é permitido executar fora de Expansão.')
    conn=get_conn(); cur=get_cursor(conn)
    try:
        if IS_PG:cur.execute('LOCK TABLE itens IN SHARE ROW EXCLUSIVE MODE')
        else:cur.execute('BEGIN IMMEDIATE')
        _garantir_exclusoes_expedicao(cur)
        cur.execute(q("SELECT DISTINCT TRIM(filial) AS filial FROM acompanhamento_expansao WHERE filial IS NOT NULL AND TRIM(filial)<>''"))
        codigos=[str(row['filial']) for row in cur.fetchall()]
        cur.execute(q('SELECT filial FROM expedicao_fila_excluida WHERE site_area=?'), ('expansao',))
        excluidas={str(row['filial']) for row in cur.fetchall()}
        novos=[c for c in codigos if c not in excluidas]
        agora=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        for codigo in novos:
            cur.execute(q('INSERT INTO expedicao_fila_excluida (site_area, filial, excluido_por, excluido_em) VALUES (?,?,?,?)'),
                        ('expansao',codigo,str(usuario or 'administrador'),agora))
        cur.execute(q('SELECT COUNT(*) AS total FROM itens WHERE site_area=?'), ('expansao',))
        total=int(cur.fetchone()['total'] or 0)
        reservas=_reservas_dos_itens(cur)
        _liberar_reservas_para_exclusao(cur,reservas,usuario,'Limpeza administrativa de Expansão confirmada')
        cur.execute(q('DELETE FROM itens WHERE site_area=?'), ('expansao',))
        observacao=f'Limpeza administrativa: {total} registros do Estoque Expansão excluídos e {len(novos)} filiais removidas da fila de Expedição ({len(codigos)} filiais no Acompanhamento). Cadastros e Estoque CD preservados.'
        cur.execute(q('INSERT INTO movimentacoes (item_id,tipo,quantidade,usuario,data_hora,observacao,site_area) VALUES (?,?,?,?,?,?,?)'),
                    (0,'limpeza_administrativa_expansao',str(total),str(usuario or 'administrador'),agora,observacao,'expansao'))
        conn.commit()
        return {'ok':True,'itens_excluidos':total,'reservas_liberadas':len(reservas),'filiais_ocultadas_agora':len(novos),'filiais_ocultadas_total':len(codigos)}
    except Exception:
        conn.rollback(); raise
    finally:
        cur.close(); conn.close()
