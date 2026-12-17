"""
Encaminhador 2F Services -> Arkos
Roda a cada execucao (agendada no GitHub Actions):
  1. Le a caixa de entrada do e-mail antigo (IMAP)
  2. Encaminha 100% dos e-mails para o e-mail da Arkos (Responder = remetente original)
  3. Move o e-mail para a pasta "Encaminhados" (nada e apagado)
  4. Envia a resposta padrao (mensagem.txt) ao remetente original
Nao imprime enderecos nem assuntos no log (o log do GitHub pode ser publico).
"""
import email
import imaplib
import os
import re
import smtplib
import ssl
import sys
import time
from datetime import datetime, timedelta, timezone
from email import policy
from email.header import decode_header, make_header
from email.message import EmailMessage
from email.utils import formataddr, formatdate, getaddresses, make_msgid, parseaddr

# ---------------- Configuracao (vem do GitHub: Secrets e arquivo .yml) ----------------
USUARIO = os.environ["EMAIL_USUARIO"].strip()
SENHA = os.environ["EMAIL_SENHA"]
IMAP_HOST = os.environ["IMAP_SERVIDOR"].strip()
SMTP_HOST = os.environ["SMTP_SERVIDOR"].strip()
DESTINO = os.environ["EMAIL_DESTINO"].strip()
IMAP_PORTA = int(os.environ.get("IMAP_PORTA", "993"))
SMTP_PORTA = int(os.environ.get("SMTP_PORTA", "465"))
INICIO = os.environ.get("INICIO", "").strip()            # dd/mm/aaaa
DIAS_ENTRE_RESPOSTAS = int(os.environ.get("DIAS_ENTRE_RESPOSTAS", "7"))
MODO_TESTE = os.environ.get("MODO_TESTE", "0").strip() == "1"
PREFIXO_ASSUNTO = os.environ.get("PREFIXO_ASSUNTO", "[2F]")
PASTA_ENCAMINHADOS = "Encaminhados"
PASTA_RESPOSTAS = "AutoRespostas"
MAX_POR_EXECUCAO = 200
RESPONDER = os.environ.get("RESPONDER", "1").strip() == "1"   # 0 = nao envia resposta automatica
LOOP_MINUTOS = int(os.environ.get("LOOP_MINUTOS", "0"))         # quanto tempo cada execucao fica ligada
INTERVALO_SEGUNDOS = int(os.environ.get("INTERVALO_SEGUNDOS", "180"))
SOMENTE_REMETENTE = os.environ.get("SOMENTE_REMETENTE", "").strip()  # teste: trata so e-mails deste remetente

MESES = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]

NAO_RESPONDER = re.compile(
    r"(no-?reply|do-?not-?reply|nao-?responda|mailer-daemon|postmaster|bounce|notifica)",
    re.I,
)


def data_imap(d: datetime) -> str:
    return f"{d.day:02d}-{MESES[d.month - 1]}-{d.year}"


def texto(valor) -> str:
    if valor is None:
        return ""
    try:
        return str(make_header(decode_header(str(valor))))
    except Exception:
        return str(valor)


# ---------------- IMAP ----------------
def conectar_imap():
    imap = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORTA, ssl_context=ssl.create_default_context())
    imap.login(USUARIO, SENHA)
    return imap


def nome_pasta(imap, nome):
    """Descobre se o servidor exige prefixo (ex.: 'INBOX.Encaminhados')."""
    prefixo, sep = "", "/"
    try:
        typ, dados = imap.namespace()
        if typ == "OK" and dados and dados[0]:
            m = re.search(rb'\(\("([^"]*)" "([^"]*)"\)', dados[0])
            if m:
                prefixo, sep = m.group(1).decode(), m.group(2).decode()
    except Exception:
        pass
    if prefixo and not prefixo.endswith(sep):
        prefixo += sep
    return prefixo + nome


def garantir_pasta(imap, pasta):
    typ, dados = imap.list('""', pasta)
    if typ == "OK" and dados and dados[0]:
        return
    imap.create(pasta)
    try:
        imap.subscribe(pasta)
    except Exception:
        pass


def mover(imap, uid, pasta, caps):
    if "MOVE" in caps:
        typ, _ = imap.uid("MOVE", uid, pasta)
        if typ == "OK":
            return
    imap.uid("COPY", uid, pasta)
    imap.uid("STORE", uid, "+FLAGS", r"(\Deleted)")
    if "UIDPLUS" in caps:
        imap.uid("EXPUNGE", uid)
    else:
        imap.expunge()


def ja_respondidos(imap, pasta):
    """Enderecos que ja receberam resposta automatica nos ultimos N dias."""
    if DIAS_ENTRE_RESPOSTAS <= 0:
        return set()
    enderecos = set()
    typ, _ = imap.select(pasta, readonly=True)
    if typ != "OK":
        return enderecos
    desde = data_imap(datetime.now() - timedelta(days=DIAS_ENTRE_RESPOSTAS))
    typ, dados = imap.uid("SEARCH", None, "SINCE", desde)
    uids = dados[0].split() if typ == "OK" and dados and dados[0] else []
    for i in range(0, len(uids), 100):
        lote = b",".join(uids[i:i + 100]).decode()
        typ, resp = imap.uid("FETCH", lote, "(BODY.PEEK[HEADER.FIELDS (TO)])")
        for parte in resp or []:
            if isinstance(parte, tuple):
                cab = email.message_from_bytes(parte[1])
                for _, end in getaddresses(cab.get_all("To", [])):
                    if end:
                        enderecos.add(end.lower())
    return enderecos


# ---------------- Montagem das mensagens ----------------
def montar_encaminhamento(bruto: bytes) -> bytes:
    msg = email.message_from_bytes(bruto, policy=policy.compat32)
    de_original = msg.get("From", "")
    nome, end = parseaddr(texto(de_original))
    responder_para = msg.get("Reply-To") or de_original

    for h in ["Return-Path", "Sender", "Reply-To", "Delivered-To", "Bcc",
              "DKIM-Signature", "ARC-Seal", "ARC-Message-Signature",
              "ARC-Authentication-Results", "Authentication-Results"]:
        while h in msg:
            del msg[h]

    msg["X-Original-From"] = de_original
    for h in ["To", "Cc", "Message-ID"]:
        if h in msg:
            msg["X-Original-" + h] = msg[h]
            del msg[h]
    del msg["From"]

    rotulo = f"{nome or end or 'Remetente'} via 2F"
    msg["From"] = formataddr((rotulo, USUARIO), charset="utf-8")
    msg["Reply-To"] = responder_para
    msg["To"] = DESTINO
    msg["Message-ID"] = make_msgid(domain=USUARIO.split("@")[-1])
    msg["X-2F-Encaminhado"] = "sim"

    assunto = msg.get("Subject", "")
    del msg["Subject"]
    msg["Subject"] = f"{PREFIXO_ASSUNTO} {assunto}".strip() if assunto else f"{PREFIXO_ASSUNTO} (sem assunto)"

    return msg.as_bytes(policy=policy.compat32.clone(linesep="\r\n"))


def montar_encaminhamento_seguro(bruto: bytes) -> bytes:
    """Se o e-mail original estiver mal formatado, envia-o como anexo."""
    try:
        return montar_encaminhamento(bruto)
    except Exception:
        orig = email.message_from_bytes(bruto, policy=policy.compat32)
        m = EmailMessage()
        m["From"] = USUARIO
        m["To"] = DESTINO
        m["Reply-To"] = orig.get("Reply-To") or orig.get("From", USUARIO)
        m["Subject"] = f"{PREFIXO_ASSUNTO} {texto(orig.get('Subject', '(sem assunto)'))}"
        m["Date"] = formatdate(localtime=True)
        m.set_content("E-mail recebido em " + USUARIO + " (original em anexo).")
        m.add_attachment(bruto, maintype="message", subtype="rfc822", filename="original.eml")
        return m.as_bytes(policy=policy.SMTP)


def deve_responder(msg) -> str:
    """Devolve o endereco a responder, ou '' se nao deve responder (evita loops/spam)."""
    auto = (msg.get("Auto-Submitted") or "no").strip().lower()
    if auto != "no":
        return ""
    if (msg.get("Precedence") or "").strip().lower() in ("bulk", "list", "junk"):
        return ""
    for h in ("List-Id", "List-Unsubscribe", "X-Autoreply", "X-Autorespond", "X-Auto-Response-Suppress"):
        if msg.get(h):
            return ""
    if (msg.get("Return-Path") or "").strip() == "<>":
        return ""
    _, end = parseaddr(texto(msg.get("Reply-To") or msg.get("From")))
    end = end.lower()
    if not end or "@" not in end:
        return ""
    if end in (USUARIO.lower(), DESTINO.lower()) or NAO_RESPONDER.search(end):
        return ""
    return end


def montar_resposta(msg_original, para: str, corpo: str, assunto_fixo: str = "") -> EmailMessage:
    r = EmailMessage()
    r["From"] = USUARIO
    r["To"] = para
    if assunto_fixo:
        r["Subject"] = assunto_fixo
    else:
        assunto = texto(msg_original.get("Subject", "")).strip()
        r["Subject"] = assunto if assunto.lower().startswith("re:") else f"Re: {assunto}".strip()
    r["Date"] = formatdate(localtime=True)
    r["Message-ID"] = make_msgid(domain=USUARIO.split("@")[-1])
    r["Auto-Submitted"] = "auto-replied"          # padrao RFC 3834: evita loop de respostas
    r["X-Auto-Response-Suppress"] = "All"
    mid = msg_original.get("Message-ID")
    if mid:
        r["In-Reply-To"] = mid
        r["References"] = (msg_original.get("References", "") + " " + mid).strip()
    r.set_content(corpo)
    return r


def diagnostico(msg) -> str:
    """Resumo da estrutura do e-mail (sem enderecos nem conteudo)."""
    partes = imgs_cid = anexos = img_url = img_cid_ref = 0
    for p in msg.walk():
        if p.is_multipart():
            continue
        partes += 1
        ct = p.get_content_type()
        disp = (p.get("Content-Disposition") or "").lower()
        if "attachment" in disp:
            anexos += 1
        elif ct.startswith("image/"):
            imgs_cid += 1
        if ct == "text/html":
            try:
                html = (p.get_payload(decode=True) or b"").decode(p.get_content_charset() or "utf-8", "replace")
            except Exception:
                html = ""
            img_url += len(re.findall(r'<img[^>]+src=["\']?https?:', html, re.I))
            img_cid_ref += len(re.findall(r'<img[^>]+src=["\']?cid:', html, re.I))
    return (f"partes={partes} imagens_embutidas={imgs_cid} anexos={anexos} "
            f"img_link_externo={img_url} img_ref_cid={img_cid_ref}")


def filtrar_por_horario(imap, uids, corte):
    """Mantem so os e-mails recebidos a partir do horario de corte (fuso de Brasilia)."""
    ok = []
    for i in range(0, len(uids), 200):
        lote = b",".join(uids[i:i + 200]).decode()
        typ, resp = imap.uid("FETCH", lote, "(INTERNALDATE)")
        for linha in resp or []:
            if isinstance(linha, tuple):
                linha = linha[0]
            if not isinstance(linha, bytes):
                continue
            m = re.search(rb"UID (\d+)", linha)
            d = re.search(rb'INTERNALDATE "([^"]+)"', linha)
            if not (m and d):
                continue
            try:
                recebido = datetime.strptime(d.group(1).decode().strip(), "%d-%b-%Y %H:%M:%S %z")
            except ValueError:
                continue
            if recebido >= corte:
                ok.append(m.group(1))
    return sorted(set(ok), key=int)


# ---------------- Execucao ----------------
def processar():
    if not INICIO:
        print("ERRO: defina INICIO (dd/mm/aaaa) no arquivo .yml")
        sys.exit(1)
    inicio = datetime.strptime(INICIO, "%d/%m/%Y")
    corte = inicio.replace(tzinfo=timezone(timedelta(hours=-3)))  # 00:00 de Brasilia

    corpo_resposta = assunto_resposta = ""
    if RESPONDER:
        pasta_msg = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mensagem.txt")
        with open(pasta_msg, encoding="utf-8") as f:
            corpo_resposta = f.read().strip()
        primeira, _, resto = corpo_resposta.partition("\n")
        if primeira.lower().startswith("assunto:"):
            assunto_resposta = primeira.split(":", 1)[1].strip()
            corpo_resposta = resto.strip()
        if not corpo_resposta:
            print("ERRO: mensagem.txt esta vazio")
            sys.exit(1)

    imap = conectar_imap()
    caps = {(c if isinstance(c, str) else c.decode()).upper() for c in imap.capabilities}
    pasta_enc = nome_pasta(imap, PASTA_ENCAMINHADOS)
    pasta_resp = nome_pasta(imap, PASTA_RESPOSTAS)
    if not MODO_TESTE:
        garantir_pasta(imap, pasta_enc)
        garantir_pasta(imap, pasta_resp)

    respondidos = ja_respondidos(imap, pasta_resp) if RESPONDER else set()

    imap.select("INBOX")
    criterios = ["SINCE", data_imap(inicio - timedelta(days=1))]
    if SOMENTE_REMETENTE:
        criterios += ["FROM", SOMENTE_REMETENTE]
        print("Filtro de teste ativo: tratando apenas um remetente")
    typ, dados = imap.uid("SEARCH", None, *criterios)
    uids = dados[0].split() if typ == "OK" and dados and dados[0] else []
    uids = filtrar_por_horario(imap, uids, corte) if uids else []
    uids = uids[:MAX_POR_EXECUCAO]
    if not uids:
        imap.logout()
        return
    print(time.strftime("%d/%m %H:%M UTC") + f" - {len(uids)} e-mail(s) novo(s) na caixa de entrada" + (" [MODO TESTE: nada sera enviado]" if MODO_TESTE else ""))

    smtp = None
    if not MODO_TESTE:
        smtp = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORTA, context=ssl.create_default_context()) \
            if SMTP_PORTA == 465 else smtplib.SMTP(SMTP_HOST, SMTP_PORTA)
        if SMTP_PORTA != 465:
            smtp.starttls(context=ssl.create_default_context())
        smtp.login(USUARIO, SENHA)

    enc = resp = pulou_resp = falhas = 0
    for uid in uids:
        u = uid.decode()
        try:
            typ, d = imap.uid("FETCH", u, "(BODY.PEEK[])")
            bruto = next((p[1] for p in d if isinstance(p, tuple)), None)
            if not bruto:
                continue
            original = email.message_from_bytes(bruto, policy=policy.compat32)
            para = deve_responder(original)
            responder = RESPONDER and bool(para) and para not in respondidos
            if SOMENTE_REMETENTE:
                print("Estrutura do e-mail:", diagnostico(original))

            if MODO_TESTE:
                enc += 1
                resp += int(responder)
                pulou_resp += int(not responder)
                continue

            # 1) encaminha (se falhar, o e-mail fica na caixa e tenta de novo na proxima)
            recusados = smtp.sendmail(USUARIO, [DESTINO], montar_encaminhamento_seguro(bruto))
            if recusados:
                print("Aviso: servidor recusou o encaminhamento")
            enc += 1
            # 2) tira da caixa de entrada (vai para "Encaminhados", nada e apagado)
            mover(imap, u, pasta_enc, caps)
            # 3) resposta padrao
            if responder:
                r = montar_resposta(original, para, corpo_resposta, assunto_resposta)
                recusados = smtp.send_message(r)
                if recusados:
                    print("Aviso: servidor recusou a resposta automatica")
                imap.append(pasta_resp, r"(\Seen)", imaplib.Time2Internaldate(time.time()),
                            r.as_bytes(policy=policy.SMTP))
                respondidos.add(para)
                resp += 1
            else:
                pulou_resp += 1
        except Exception as e:
            falhas += 1
            print(f"Falha em um e-mail: {type(e).__name__}")

    print(f"Encaminhados: {enc} | Respostas enviadas: {resp} | Sem resposta (automaticos/repetidos): {pulou_resp} | Falhas: {falhas}")
    if smtp:
        smtp.quit()
    imap.logout()


def main():
    fim = time.time() + LOOP_MINUTOS * 60
    rodadas = 0
    while True:
        rodadas += 1
        try:
            processar()
        except imaplib.IMAP4.error as e:
            if "AUTHENTICATIONFAILED" in str(e).upper():
                print("ERRO: o servidor recusou usuario/senha. Atualize EMAIL_SENHA no GitHub.")
                sys.exit(1)
            print(f"Falha na rodada: {type(e).__name__}")
        except smtplib.SMTPAuthenticationError:
            print("ERRO: o servidor de envio recusou usuario/senha. Atualize EMAIL_SENHA no GitHub.")
            sys.exit(1)
        except Exception as e:
            print(f"Falha na rodada (tenta de novo na proxima): {type(e).__name__}")
        if time.time() + INTERVALO_SEGUNDOS > fim:
            break
        time.sleep(INTERVALO_SEGUNDOS)
    print(f"Fim desta execucao: {rodadas} verificacao(oes).")


if __name__ == "__main__":
    main()
