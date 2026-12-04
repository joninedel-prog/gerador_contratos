"""Gera o Plano Mensal 5 de Informática (curso de Redes) — 15/12/2026 a 18/12/2026.

Mesmo conteúdo do Plano Mensal 4, só com as datas deste período (pedido do professor).

Mesmo layout do modelo SED/CEJA do Plano Mensal 3. Conteúdo: servidores Linux
(Ubuntu Server 24.04) instalados pelos próprios estudantes nas máquinas antigas, ligados à
rede montada com os roteadores configurados nas noites anteriores. Encontros às
sexta: 18/12.
"""
import os

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

OUTDIR = "/home/nedel/curso"
BRASAO = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "brasao_sc.jpeg")
FONTE = "Arial"
ARQUIVO = "Plano Mensal 5 - Informatica - DEZEMBRO 2026.docx"

CAMPOS = [
    ("COMPONENTE CURRICULAR:", "Informática — Curso FIC em Montador e Reparador de Computadores"),
    ("PROFESSOR:", "Joni César Eidt"),
    ("TEMA GERADOR:", "Projeto de Vida: Construindo o Futuro"),
    ("RECORTE DO COMPONENTE:", "Servir — o computador que trabalha para a rede: servidores com Linux"),
    ("TURMA:", "Ensino Médio – Noturno (Multisseriado)"),
    ("QUESTÃO MOTRIZ:", "Um escritório pequeno quer guardar os arquivos num lugar só, acessar de qualquer "
                        "computador e ter uma página interna para os funcionários. Como transformar um "
                        "computador antigo no servidor que resolve isso?"),
]

OBJETIVOS = [
    "Diferenciar o computador que usa a rede (cliente) do computador que oferece serviços a ela (servidor), "
    "reconhecendo exemplos no cotidiano;",
    "Reconhecer o sistema operacional Linux e a distribuição Ubuntu Server como opção gratuita para "
    "reaproveitar computadores antigos;",
    "Instalar o Ubuntu Server a partir de pendrive, interpretando as telas do instalador e registrando "
    "cada escolha (rede, disco, usuário e acesso remoto);",
    "Operar o servidor pelo terminal: entrar no sistema, navegar entre pastas, criar, copiar, mover e "
    "apagar arquivos e consultar a ajuda dos comandos;",
    "Criar usuários e grupos e aplicar permissões, entendendo quem pode ler, alterar ou executar cada arquivo;",
    "Identificar e fixar o endereço de rede do servidor, relacionando-o à reserva de endereço feita no "
    "roteador, e testar a comunicação entre as máquinas;",
    "Instalar e atualizar programas pelo gerenciador de pacotes;",
    "Acessar e administrar o servidor a distância por conexão segura (SSH) a partir de um computador com "
    "Windows, distinguindo os comandos que se digitam dos blocos de configuração que se copiam e "
    "conferindo cada linha antes de executar;",
    "Configurar uma pasta compartilhada na rede, acessível a partir de computadores com Windows e de celulares;",
    "Publicar uma página interna em servidor web, incluindo o site de um negócio fictício gerado com "
    "ferramenta de inteligência artificial e conferido pela equipe, e acessá-la pelos aparelhos da rede local;",
    "Documentar o servidor entregue em ficha técnica validada por outra equipe e reconhecer a administração de pequenos servidores "
    "como frente de prestação de serviço.",
]

INTERACAO_INTRO = ("O componente segue integrado ao tema gerador pelo viés do trabalho como projeto de "
                   "vida, e dialoga com as demais áreas nos seguintes pontos:")

INTERACAO = [
    ("LINGUAGENS — ", "leitura de comandos e de mensagens do sistema em inglês técnico, escrita de "
                      "instruções passo a passo para outra pessoa executar, elaboração de pedido a uma "
                      "ferramenta de inteligência artificial com leitura crítica do texto produzido e "
                      "produção da página interna e da ficha técnica do servidor (EM13LGG701 e EM13LGG703)."),
    ("MATEMÁTICA — ", "unidades de armazenamento, cálculo de espaço em disco ocupado e livre, e leitura "
                      "do sistema de permissões por combinação de números, nas permissões das pastas e "
                      "nas máscaras dos arquivos criados pela rede (EM13MAT101 e EM13MAT405)."),
    ("CIÊNCIAS HUMANAS — ", "software livre e trabalho colaborativo, reaproveitamento de equipamentos e "
                            "lixo eletrônico, responsabilidade de quem administra dados de outras "
                            "pessoas e cuidado com dados pessoais no uso de ferramentas de inteligência "
                            "artificial (EM13CHS106 e EM13CHS304)."),
    ("CIÊNCIAS DA NATUREZA — ", "consumo de energia de um computador ligado o tempo todo e descarte "
                                "adequado de componentes eletrônicos (EM13CNT309)."),
]

HABILIDADE_IF = ("(EMIFFTP05) Selecionar e mobilizar intencionalmente recursos criativos para resolver "
                 "problemas reais relacionados à produtividade, à colaboração e/ou à comunicação.")

CONTEUDOS = [
    "Cliente e servidor: o que é um serviço de rede; exemplos do cotidiano; por que um computador antigo "
    "serve de servidor; Linux, software livre e Ubuntu Server 24.04.",
    "Instalação do sistema: requisitos da máquina; inicialização por pendrive; telas do instalador "
    "(idioma, teclado, rede, disco, perfil e SSH); cuidado com o apagamento do disco e cópia de segurança.",
    "Terminal do Linux: entrada no sistema; estrutura de pastas; comandos de navegação e de manipulação "
    "de arquivos (pwd, ls, cd, mkdir, cp, mv, rm, cat, nano); ajuda dos comandos; desligar e reiniciar "
    "com segurança.",
    "Usuários e permissões: administrador (sudo); criação de usuários e grupos; dono do arquivo; "
    "permissões de leitura, escrita e execução.",
    "Servidor na rede: endereço de rede do servidor (ip a); endereço fixo e reserva por MAC no roteador; "
    "teste de comunicação (ping); instalação e atualização de programas (apt).",
    "Acesso remoto: conexão segura (SSH) a partir do Windows com o PuTTY; impressão digital do servidor; "
    "copiar e colar no terminal com conferência linha a linha; senha forte para o servidor.",
    "Serviços: pasta compartilhada na rede (Samba) por setor, com grupos, senha de rede e permissões dos "
    "arquivos criados; acesso pelo Windows (endereço de rede e unidade mapeada) e pelo celular; servidor "
    "web (Nginx) com página interna gerada com inteligência artificial e conferida pela equipe; "
    "verificação das conexões ativas e do funcionamento a partir de outros aparelhos.",
    "Registro do serviço: ficha técnica do servidor (endereço, usuários, serviços ativos e como acessar), "
    "validada em conferência cruzada com laudo.",
]

METODOLOGIA = [
    "Predominância de atividade prática (mais de sessenta por cento do encontro) e exposição dialogada "
    "em blocos curtos, sempre seguidos de prática no terminal;",
    "A situação-problema antecede o conteúdo: cada encontro parte de uma demanda de cliente — guardar "
    "arquivos num lugar só, acessar sem ir até a máquina, ter uma página interna;",
    "Trabalho em equipes, uma por servidor, com rodízio de quem digita e de quem confere, usando "
    "máquinas antigas nas quais as próprias equipes instalam o Ubuntu Server, ligadas aos roteadores "
    "configurados na unidade anterior; a partir do segundo encontro, cada equipe monta uma bancada com o "
    "servidor e um computador com Windows no mesmo roteador e administra o servidor somente a distância;",
    "Página de comandos digital por encontro, ajustada ao número da equipe, que separa o que se digita "
    "(comandos do dia a dia) do que se copia (blocos longos de configuração), com a explicação de cada "
    "linha copiada registrada na folha do aluno, que traz espaço para anotar o resultado obtido;",
    "Verificação objetiva permanente: o comando funciona ou devolve erro, a pasta aparece ou não aparece "
    "no outro computador, a página abre ou não abre no celular;",
    "Leitura guiada das mensagens de erro como parte do método de diagnóstico;",
    "Conferência cruzada entre equipes: uma equipe acessa a pasta e a página do servidor da outra apenas "
    "com a ficha técnica entregue;",
    "Retomada nos minutos iniciais de cada encontro e atendimento individual nos minutos finais;",
    "Período de 15/12 a 18/12, com encontro previsto na sexta-feira, 18/12, dando sequência às etapas do "
    "módulo: instalação do Ubuntu Server pelas equipes, primeiros comandos e primeira página no Nginx; "
    "bancada com acesso remoto (PuTTY), endereço fixo, pastas e arquivos, usuários, grupos e permissões, e "
    "site gerado com inteligência artificial; pasta compartilhada (Samba) no Windows e no celular, ficha "
    "técnica, conferência cruzada e apresentação do servidor da equipe.",
]

RECURSOS = [
    "Laboratório de informática e projetor;",
    "Computadores antigos reaproveitados, conferidos pelo professor, e pendrives com o instalador do "
    "Ubuntu Server 24.04;",
    "Roteadores configurados nas unidades anteriores, cabos de rede e régua de tomadas;",
    "Computadores do laboratório com Windows e o programa PuTTY, ligados por cabo ao roteador de cada "
    "equipe, e celulares dos estudantes como clientes da rede (navegador e aplicativo de arquivos);",
    "Acesso à internet pelos roteadores das equipes e ferramenta gratuita de inteligência artificial "
    "(ChatGPT) no navegador;",
    "Material produzido pelo professor: roteiros, slides, folhas do aluno, resumos, páginas de comandos "
    "digitais por encontro e modelo de ficha técnica do servidor.",
]

AVALIACAO = [
    "Portfólio profissional: ficha técnica do servidor entregue pela equipe;",
    "Produto verificável: servidor em funcionamento com acesso remoto, pasta compartilhada com "
    "permissões corretas e página interna, validado por outra equipe somente com a ficha técnica;",
    "Atividades práticas de aula, registradas na folha do aluno de cada encontro (resultados dos "
    "comandos, explicação das linhas de configuração copiadas, testes de acesso de cada usuário);",
    "Avaliação prática integradora no encontro de 18/12: entrega e apresentação do servidor da equipe, "
    "com critérios de funcionamento, permissões corretas, ficha técnica, laudo da conferência cruzada, "
    "apresentação e participação no rodízio de funções;",
    "Autoavaliação do estudante ao final do módulo;",
    "Participação e frequência, com atenção permanente ao risco de evasão;",
    "Recomposição imediata das aprendizagens não atingidas, com repetição do procedimento até a "
    "execução correta.",
]


def _run(p, texto, bold=False):
    r = p.add_run(texto)
    r.bold = bold
    r.font.name = FONTE
    r.font.size = Pt(12)
    r._element.rPr.rFonts.set(qn('w:eastAsia'), FONTE)
    return r


def _para(doc, space_before=0, space_after=0, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.0
    p.alignment = align
    return p


def campo(doc, rotulo, valor):
    p = _para(doc, space_after=10)
    _run(p, rotulo, bold=True)
    _run(p, "  " + valor)


def titulo_secao(doc, texto, space_before=10):
    p = _para(doc, space_before=space_before)
    p.paragraph_format.keep_with_next = True
    _run(p, texto, bold=True)


def bullet(doc, texto, negrito=None):
    p = _para(doc)
    pf = p.paragraph_format
    pf.left_indent = Cm(1.05)
    pf.first_line_indent = Cm(-0.55)
    pf.tab_stops.add_tab_stop(Cm(1.05))
    _run(p, "●\t")
    if negrito:
        _run(p, negrito, bold=True)
    _run(p, texto)


def sem_bordas(table):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for lado in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        b = OxmlElement(f'w:{lado}')
        b.set(qn('w:val'), 'nil')
        borders.append(b)
    tbl_pr.append(borders)


def cabecalho(doc):
    t = doc.add_table(rows=1, cols=2)
    sem_bordas(t)
    larguras = (Cm(4.3), Cm(12.6))
    for cell, w in zip(t.rows[0].cells, larguras):
        cell.width = w
    c_logo, c_txt = t.rows[0].cells
    p = c_logo.paragraphs[0]
    p.paragraph_format.left_indent = Cm(1.25)
    p.add_run().add_picture(BRASAO, width=Cm(2.5))
    linhas = [
        ("ESTADO DE SANTA CATARINA", True),
        ("Secretaria de Estado da Educação", False),
        ("Centro de Educação de Jovens e Adultos – CEJA", False),
        ("Itapiranga – SC Fone: 3472 5032", False),
    ]
    for i, (txt, b) in enumerate(linhas):
        p = c_txt.paragraphs[0] if i == 0 else c_txt.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(10) if i == 0 else Pt(0)
        _run(p, txt, bold=b)


def gerar():
    doc = Document()
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21.0), Cm(29.7)
        s.left_margin = Cm(2.2)
        s.right_margin = Cm(2.1)
        s.top_margin = Cm(2.0)
        s.bottom_margin = Cm(2.0)
    normal = doc.styles['Normal']
    normal.font.name = FONTE
    normal.font.size = Pt(12)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), FONTE)

    cabecalho(doc)
    _para(doc, space_after=10)

    p = _para(doc, space_after=10)
    _run(p, "PLANO MENSAL", bold=True)
    for rotulo, valor in CAMPOS:
        campo(doc, rotulo, valor)

    titulo_secao(doc, "OBJETIVOS E METAS:", space_before=0)
    for t in OBJETIVOS:
        bullet(doc, t)

    titulo_secao(doc, "INTERAÇÃO COM AS ÁREAS DO CONHECIMENTO:")
    p = _para(doc)
    _run(p, INTERACAO_INTRO)
    for area, texto in INTERACAO:
        bullet(doc, texto, negrito=area)

    titulo_secao(doc, "HABILIDADE DO ITINERÁRIO FORMATIVO:")
    p = _para(doc)
    _run(p, HABILIDADE_IF)

    titulo_secao(doc, "CONTEÚDOS DO PERÍODO:")
    for t in CONTEUDOS:
        bullet(doc, t)

    titulo_secao(doc, "CAMINHO METODOLÓGICO:")
    for t in METODOLOGIA:
        bullet(doc, t)

    titulo_secao(doc, "RECURSOS:")
    for t in RECURSOS:
        bullet(doc, t)

    _para(doc)
    titulo_secao(doc, "AVALIAÇÃO E MONITORAMENTO:")
    for t in AVALIACAO:
        bullet(doc, t)

    path = os.path.join(OUTDIR, ARQUIVO)
    doc.save(path)
    print(path)


if __name__ == "__main__":
    gerar()
