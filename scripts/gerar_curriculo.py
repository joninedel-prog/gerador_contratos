"""Gera o material de currículo da turma (apoio da última aula / kit do técnico).

Saídas em /home/nedel/curso:
  - "Apoio - Como fazer o curriculo.docx": guia do aluno (o que vai em cada parte,
    como colocar o curso FIC, primeiro emprego, modelo pronto, rascunho, envio).
  - "Modelo - Curriculo - Tecnico de informatica.docx": currículo editável, de uma
    página, com o curso já escrito. O aluno troca os dados e apaga o que não fez.
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from common import (
    COR_PRIMARIA, COR_ALERTA, COR_DESTAQUE, COR_CINZA,
    add_heading, add_para, add_bullet, add_table, add_hr,
    setup_page, cabecalho_documento, set_cell_shading,
)
from gerar_servidores1 import small_table, campo, linha

OUTDIR = "/home/nedel/curso"
ARQ_GUIA = "Apoio - Como fazer o curriculo.docx"
ARQ_MODELO = "Modelo - Curriculo - Tecnico de informatica.docx"

CURSO = "Curso FIC Montador e Reparador de Computadores"
ESCOLA = "CEJA Itapiranga – SC"
ANO = "2026"

# O que a turma fez no curso, já em linguagem de currículo (verbo de ação no início)
FEITOS = [
    "Montei e testei cabos de rede (crimpagem padrão T568A/T568B) e identifiquei cabos com defeito",
    "Configurei roteadores Wi-Fi do zero: nome da rede, senha WPA2, rede de convidados, DHCP e reserva de IP, com ficha de entrega ao cliente",
    "Diagnostiquei problemas de conexão conferindo IP, gateway, DNS e teste de ping",
    "Instalei o Linux (Ubuntu Server) em computador e publiquei o site da equipe com o Nginx",
    "Acessei e administrei o servidor de longe pelo PuTTY (SSH), com comandos básicos do Linux",
    "Coloquei no site um formulário de cadastro com banco de dados (PHP e SQLite), cuidando dos dados dos visitantes (LGPD)",
    "Orientei sobre golpes na internet: links falsos, sites sem cadeado e senhas fracas",
]

HABILIDADES_TEC = [
    "Cabeamento de rede: crimpagem e teste",
    "Instalação e configuração de roteadores Wi-Fi",
    "Endereçamento de rede: IP, MAC, gateway, DHCP, DNS",
    "Linux (Ubuntu Server): instalação e terminal",
    "Servidor web (Nginx) e acesso remoto (SSH/PuTTY)",
    "Pacote Office / Google Docs, e-mail e internet",
]

HABILIDADES_COMP = [
    "Trabalho em equipe (bancadas de 3 a 4 pessoas durante todo o curso)",
    "Atendimento e explicação de problemas técnicos em linguagem simples",
    "Organização e documentação do serviço (fichas técnicas de entrega)",
]


# ============================================================
# Helpers do modelo de currículo
# ============================================================
def borda_inferior(p, cor="0B5C5C", tam="8"):
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    b = OxmlElement('w:bottom')
    b.set(qn('w:val'), 'single')
    b.set(qn('w:sz'), tam)
    b.set(qn('w:space'), '1')
    b.set(qn('w:color'), cor)
    pBdr.append(b)
    pPr.append(pBdr)


def cv_secao(doc, titulo, size=11):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    r = p.add_run(titulo.upper())
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = COR_PRIMARIA
    borda_inferior(p)
    return p


def cv_linha(doc, texto, negrito="", size=10, after=2, italic=False, color=None):
    """Parágrafo com um trecho inicial em negrito (opcional) e o resto normal."""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(after)
    if negrito:
        r = p.add_run(negrito)
        r.bold = True
        r.font.size = Pt(size)
    r = p.add_run(texto)
    r.font.size = Pt(size)
    r.italic = italic
    if color is not None:
        r.font.color.rgb = color
    return p


def cv_bullet(doc, texto, size=10):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(texto)
    r.font.size = Pt(size)
    return p


def montar_curriculo(doc, size=10):
    """O currículo-modelo (aluno fictício). Usado no guia e no arquivo editável."""
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run("LUCAS FERNANDO SCHNEIDER")
    r.bold = True
    r.font.size = Pt(size + 10)
    r.font.color.rgb = COR_PRIMARIA
    cv_linha(doc, "19 anos · Itapiranga – SC, bairro Centro", size=size, after=0)
    cv_linha(doc, "(49) 9 0000-0000 (WhatsApp) · lucas.schneider@email.com", size=size, after=0)
    cv_linha(doc, "CNH categoria B · Disponível para início imediato", size=size, after=2)

    cv_secao(doc, "Objetivo", size=size + 1)
    cv_linha(doc, "Vaga de auxiliar técnico em informática, suporte técnico ou instalação de redes.", size=size)

    cv_secao(doc, "Resumo", size=size + 1)
    cv_linha(doc, "Formado no " + CURSO + " (" + ESCOLA + "), com prática em bancada: "
             "cabos de rede, configuração de roteadores, Linux e servidor de site. "
             "Gosto de resolver problemas e de explicar a solução de um jeito que o cliente entende.", size=size)

    cv_secao(doc, "Formação", size=size + 1)
    cv_linha(doc, " — " + ESCOLA + " · " + ANO + " · ___ horas", negrito=CURSO, size=size, after=1)
    cv_linha(doc, " — " + ESCOLA + " · em andamento (conclusão prevista em ____)", negrito="Ensino Médio (EJA)", size=size)

    cv_secao(doc, "O que fiz no curso (prática em bancada)", size=size + 1)
    for f in FEITOS:
        cv_bullet(doc, f, size=size)

    cv_secao(doc, "Habilidades", size=size + 1)
    cv_linha(doc, "; ".join(HABILIDADES_TEC) + ".", negrito="Técnicas: ", size=size, after=2)
    cv_linha(doc, "; ".join(h.split(" (")[0] for h in HABILIDADES_COMP) + ".", negrito="Pessoais: ", size=size)

    cv_secao(doc, "Experiência", size=size + 1)
    cv_linha(doc, " — Mercado Exemplo, Itapiranga · mar/2025 a dez/2025", negrito="Repositor", size=size, after=1)
    cv_bullet(doc, "Reposição e organização de mercadorias; atendimento a clientes no corredor", size=size)
    cv_linha(doc, " — por conta própria · desde 2024", negrito="Serviços de informática para vizinhos e família", size=size, after=1)
    cv_bullet(doc, "Formatação de computadores, instalação de impressoras e configuração de Wi-Fi", size=size)

    cv_secao(doc, "Informações adicionais", size=size + 1)
    cv_linha(doc, "Disponibilidade de horário: manhã e tarde · Moto própria", size=size)


# ============================================================
# GUIA DO ALUNO
# ============================================================
def gerar_guia():
    doc = Document()
    setup_page(doc, margem=Cm(1.8))
    st = doc.styles['Normal']
    st.font.name = 'Calibri'
    st.font.size = Pt(11)

    # ---------- PÁGINA 1 ----------
    cabecalho_documento(doc, "COMO FAZER O SEU CURRÍCULO",
                        "Kit do técnico · " + CURSO + " · " + ESCOLA + " · " + ANO)

    add_para(doc, "O currículo é o seu anúncio. Quem contrata recebe dezenas e olha cada um por menos de "
             "um minuto: lê o nome, o objetivo e procura alguma coisa que combine com a vaga. Por isso o "
             "currículo bom é curto, limpo e mostra o que você SABE FAZER, não só onde você estudou.")
    add_para(doc, "A regra de ouro: uma página, nada inventado e tudo que você escreveu, você consegue "
             "explicar numa entrevista.", bold=True, color=COR_PRIMARIA)

    add_heading(doc, "As partes, nesta ordem")
    tbl = add_table(doc, [
        ["Parte", "O que vai", "Dica"],
        ["1. Cabeçalho", "Nome completo, idade, cidade e bairro, telefone com WhatsApp, e-mail", "Nome grande, em cima. Confira o telefone duas vezes"],
        ["2. Objetivo", "Uma frase com o tipo de vaga que você quer", "Mude o objetivo para cada vaga"],
        ["3. Resumo", "Duas ou três linhas: quem você é e o que faz bem", "Opcional, mas ajuda muito quem não tem experiência"],
        ["4. Formação", "Escolaridade e o curso FIC, com escola, ano e carga horária", "Do mais recente para o mais antigo"],
        ["5. O que fiz no curso", "As práticas do curso, começando com verbo: instalei, configurei, montei", "É aqui que você se destaca"],
        ["6. Habilidades", "Técnicas (o que você faz) e pessoais (como você trabalha)", "Só o que você faz de verdade"],
        ["7. Experiência", "Empregos, bicos, ajuda no negócio da família, serviços para vizinhos", "Cargo, lugar, período e o que você fazia"],
        ["8. Adicionais", "CNH, veículo próprio, horário disponível, idiomas", "Só o que interessa para a vaga"],
    ], col_widths=[3.2, 7.6, 6.6])
    small_table(tbl, size=9.5)

    add_heading(doc, "O que NÃO vai no currículo")
    for t in [
        "CPF, RG, número da carteira de trabalho: só quando a empresa contratar",
        "Endereço completo com número da casa: basta cidade e bairro",
        "Estado civil, religião, time de futebol, foto de festa ou selfie. Foto só se a vaga pedir, e séria, com fundo liso",
        "Pretensão salarial, a não ser que o anúncio peça",
        "E-mail de apelido (gatinho2007@…). Crie um com nome e sobrenome",
        "Mentira. Se escrever que sabe, vão perguntar ou pedir para fazer na hora",
    ]:
        add_bullet(doc, t, size=10.5)

    # ---------- PÁGINA 2 ----------
    doc.add_page_break()
    add_heading(doc, "Como colocar o curso no currículo")
    add_para(doc, "O curso aparece em três lugares. Isso não é repetição: cada parte responde a uma pergunta diferente de quem lê.")

    add_heading(doc, "1. Na formação: onde e quando você estudou", level=2)
    add_para(doc, CURSO + " — " + ESCOLA + " · " + ANO + " · ___ horas", bold=True, size=10.5)
    add_para(doc, "A carga horária está no certificado. Copie igual.", italic=True, size=10, color=COR_CINZA)

    add_heading(doc, "2. Em \"O que fiz no curso\": o que você sabe fazer", level=2)
    add_para(doc, "Curso de informática muita gente tem. O que pesa é a prática. Escolha as frases que são "
             "verdade para você (risque as outras) e use do seu jeito:", size=10.5)
    for f in FEITOS:
        add_bullet(doc, f, size=10)

    add_heading(doc, "3. Nas habilidades: as palavras que o recrutador procura", level=2)
    add_para(doc, "Técnicas: " + "; ".join(HABILIDADES_TEC) + ".", size=10)
    add_para(doc, "Pessoais: " + "; ".join(HABILIDADES_COMP) + ".", size=10)

    add_heading(doc, "Frase fraca × frase forte", level=2)
    tbl = add_table(doc, [
        ["Fraca (diz pouco)", "Forte (mostra o que você faz)"],
        ["Fiz curso de redes", "Configurei roteadores Wi-Fi do zero e entreguei com ficha técnica"],
        ["Sei mexer em Linux", "Instalei o Ubuntu Server e publiquei um site com o Nginx"],
        ["Tenho conhecimento em cabos", "Montei e testei cabos de rede no padrão T568A/T568B"],
        ["Sou esforçado", "Trabalhei em equipe de bancada durante todo o curso"],
    ], col_widths=[7, 10.4])
    small_table(tbl, size=10)

    add_heading(doc, "Nunca trabalhou com carteira assinada?")
    add_para(doc, "Quase todo mundo começa assim. Experiência não é só emprego registrado:", size=10.5)
    for t in [
        "Ajudou no negócio da família (mercado, lavoura, oficina, loja)? É experiência: escreva o que fazia",
        "Arrumou computador, celular ou Wi-Fi de vizinho, parente, igreja? \"Serviços de informática por conta própria\"",
        "Bico, safra, entrega, trabalho voluntário: tudo conta, com o período",
        "Se não tiver nada disso, a parte \"O que fiz no curso\" vira a sua experiência. Coloque ela logo depois do objetivo",
    ]:
        add_bullet(doc, t, size=10.5)

    # ---------- PÁGINA 3: modelo pronto ----------
    doc.add_page_break()
    add_para(doc, "MODELO PRONTO (pessoa e dados inventados)", bold=True, size=9, color=COR_CINZA)
    add_para(doc, "Este modelo está no arquivo \"" + ARQ_MODELO + "\": abra no Word ou no Google Docs, troque os dados e apague o que não é seu.",
             italic=True, size=9, color=COR_CINZA)
    montar_curriculo(doc, size=9.5)

    # ---------- PÁGINA 4: rascunho ----------
    doc.add_page_break()
    cabecalho_documento(doc, "RASCUNHO DO MEU CURRÍCULO", "Preencha à mão antes de passar para o computador")
    add_para(doc, "CPF, endereço e telefone você digita direto no documento. Nunca cole esses dados no ChatGPT.",
             italic=True, size=9, color=COR_ALERTA)

    campo(doc, "Nome completo: ____________________________________________________ Idade: _______", size=10.5)
    campo(doc, "Cidade e bairro: __________________________________________________________________", size=10.5)
    campo(doc, "WhatsApp: ( ___ ) _________________   E-mail: _____________________________________", size=10.5)
    campo(doc, "Objetivo (uma frase): ______________________________________________________________", size=10.5)
    linha(doc)
    campo(doc, "Escolaridade: ______________________________________ conclusão: ____________________", size=10.5)
    campo(doc, "Curso: " + CURSO + " — " + ESCOLA + " · " + ANO + " · ______ horas", size=10.5)

    add_para(doc, "O que eu fiz no curso: marque só o que você faz sozinho hoje.", bold=True, size=10.5)
    tbl = add_table(doc, [["Prática", "✓"]] + [[f, "☐"] for f in FEITOS], col_widths=[16, 1.4])
    small_table(tbl, size=9)

    campo(doc, "Experiência (emprego, bico, família, por conta própria): o quê, onde, quando, o que eu fazia", bold=True, size=10.5)
    linha(doc)
    linha(doc)
    linha(doc)
    campo(doc, "Adicionais (CNH, moto/carro, horário, outro curso): ________________________________", size=10.5)

    # ---------- PÁGINA 5: passar a limpo e enviar ----------
    doc.add_page_break()
    add_heading(doc, "Passando para o computador")
    for t in [
        "Abra o arquivo modelo (\"" + ARQ_MODELO + "\") no Word ou no Google Docs (Arquivo → Fazer uma cópia)",
        "Troque os dados do Lucas pelos seus. Apague as linhas que não combinam com você",
        "Letra simples (Calibri ou Arial), tamanho 10 a 12, sem cores fortes nem desenhos",
        "Cabe em UMA página. Se passou, corte frases, não diminua a letra até ficar ilegível",
        "Peça para alguém ler e procurar erro de português. Erro de digitação elimina candidato",
    ]:
        add_bullet(doc, t, size=10.5)

    add_heading(doc, "Usando o ChatGPT sem se expor", level=2)
    add_para(doc, "Ele ajuda a melhorar as frases, mas não sabe o que você fez: confira tudo que ele escrever. "
             "Mande só a parte do texto, sem nome completo, telefone, CPF ou endereço. Pedido pronto:", size=10.5)
    add_para(doc, "\"Melhore estas frases de currículo para uma vaga de auxiliar técnico em informática. "
             "Use verbos no passado, linguagem simples, sem exagerar nem inventar nada: [cole aqui as suas frases]\"",
             italic=True, size=10, color=COR_PRIMARIA)

    add_heading(doc, "Salvando e enviando")
    for t in [
        "Salve em PDF (Word: Arquivo → Salvar como → PDF · Google Docs: Arquivo → Fazer download → PDF). PDF não desconfigura no celular de quem recebe",
        "Nome do arquivo: Curriculo - Nome Sobrenome.pdf (nunca \"documento1.pdf\")",
        "Guarde no celular e no e-mail: a vaga pode aparecer quando você não estiver em casa",
        "Imprima algumas cópias para entregar em mãos nas lojas e empresas da região. Vá arrumado e peça para falar com o responsável",
    ]:
        add_bullet(doc, t, size=10.5)

    add_heading(doc, "Mensagem pronta (e-mail ou WhatsApp)", level=2)
    add_para(doc, "Assunto: Currículo – Auxiliar técnico em informática – Nome Sobrenome", bold=True, size=10)
    add_para(doc, "Boa tarde! Meu nome é ______, tenho ___ anos e moro em Itapiranga. Concluí o " + CURSO +
             " no CEJA, com prática em redes, roteadores e Linux. Vi a vaga de ______ e envio meu currículo em anexo. "
             "Fico à disposição para uma conversa. Obrigado(a)!", size=10)

    add_heading(doc, "Confira antes de mandar")
    tbl = add_table(doc, [["Item", "✓"]] + [[t, "☐"] for t in [
        "Cabe em uma página",
        "Telefone e e-mail estão certos (ligue e mande um e-mail para você mesmo para testar)",
        "O curso está na formação, com carga horária, e nas práticas",
        "Toda frase das práticas começa com verbo e é verdade",
        "Sem CPF, RG, endereço completo, estado civil",
        "Sem erro de português (alguém leu)",
        "Salvo em PDF com o meu nome no arquivo",
        "Objetivo combina com a vaga para onde vou mandar",
    ]], col_widths=[16, 1.4])
    small_table(tbl, size=10)

    path = os.path.join(OUTDIR, ARQ_GUIA)
    doc.save(path)
    return path


# ============================================================
# MODELO EDITÁVEL
# ============================================================
def gerar_modelo():
    doc = Document()
    setup_page(doc, margem=Cm(1.5))
    st = doc.styles['Normal']
    st.font.name = 'Calibri'
    st.font.size = Pt(10)
    montar_curriculo(doc, size=10)
    path = os.path.join(OUTDIR, ARQ_MODELO)
    doc.save(path)
    return path


if __name__ == "__main__":
    print(gerar_guia())
    print(gerar_modelo())
