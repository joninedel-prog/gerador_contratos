"""Gera o roteiro e a folha do aluno da última aula do curso (formatura).

Quarta 16/12/2026. A turma chegou até o acesso pelo PuTTY (Nginx + página da
equipe nas máquinas físicas). Hoje: cadastro.php em arquivo único (PHP + SQLite)
com lista pública só de nomes, mostra dos servidores, o banco por dentro (LGPD),
kit do técnico (currículo, preços, divulgação), checklist de atendimento e
encerramento com carta para si mesmo. Padrão prática-pesada, sem role-play e
sem duelo. Página de comandos: LINK_COMANDOS (fonte em site_servidor/formatura).
"""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH

from common import (
    COR_PRIMARIA, COR_ALERTA, COR_DESTAQUE, COR_CINZA,
    add_heading, add_para, add_bullet, add_table, add_hr,
    setup_page, cabecalho_documento,
)
from gerar_servidores1 import add_cmd, mono_col, small_table, campo, linha

OUTDIR = "/home/nedel/curso"
TITULO_ARQ = "Formatura - Cadastro no site e kit do tecnico"
LINK_COMANDOS = "https://claude.ai/artifact/8bMcfJAfDqK3B3CTki72KH"
ARQ_COMANDOS = "Comandos - Formatura - Cadastro.html"
DATA = "quarta 16/12"

# A linha do tempo do curso (quadro do Bloco 1 e página 1 da folha)
JORNADA = [
    "Separar rede de internet e conhecer os equipamentos",
    "Crimpar e testar cabo de rede",
    "Achar IP, MAC e gateway de um aparelho",
    "Reconhecer um link de golpe (DNS, cadeado)",
    "Configurar um roteador do zero e entregar com ficha",
    "Instalar o Ubuntu Server numa máquina",
    "Publicar um site com o Nginx",
    "Entrar no servidor de longe pelo PuTTY",
    "Receber cadastros no site e ler o banco",
]

# Habilidades que podem ir para o currículo (página 3 da folha)
HABILIDADES = [
    "Montagem e crimpagem de cabos de rede (padrão T568A/B) e teste de cabos",
    "Instalação e configuração de roteadores Wi-Fi (senha WPA2, rede de convidados, DHCP, reserva de IP)",
    "Diagnóstico básico de rede: IP, gateway, DNS, ping",
    "Instalação do Linux (Ubuntu Server) em computador",
    "Publicação de site em servidor próprio (Nginx, PHP, banco SQLite)",
    "Acesso remoto a servidores (SSH/PuTTY) e comandos básicos do Linux",
    "Orientação ao cliente sobre golpes na internet e senhas seguras",
    "Documentação técnica: ficha de entrega de equipamentos",
]

SERVICOS = [
    "Instalar e configurar um roteador Wi-Fi",
    "Fazer um ponto de cabo de rede (até 10 m)",
    "Visita para descobrir por que a internet está lenta",
    "Formatar e instalar o sistema num computador",
    "Colocar um site simples no ar",
]

TRAVOU = [
    ("apt: Temporary failure resolving", "Servidor sem internet. Cabo da WAN do roteador da equipe e ping -c 3 google.com. Se a internet da escola caiu, ninguém instala: pule para o Bloco 4 e volte depois"),
    ("apt: Could not get lock", "Atualização automática rodando. Esperar 2 minutos e colar de novo"),
    ("nginx -t: emerg ou failed", "Bloco colado pela metade. Voltar ao original (comando na página) e colar inteiro"),
    ("Resposta do site: 502", "O nome do arquivo .sock do PHP é outro. Na página, a linha \"Conserto do 502\" acerta sozinha"),
    ("Erro 500 ou página em branco", "Aspas ou vírgula apagada nas linhas 3 a 5 do cadastro.php. sudo tail /var/log/nginx/error.log mostra a linha"),
    ("O navegador baixa o .php", "sudo systemctl reload nginx e Ctrl+F5"),
    ("Equipe sem servidor funcionando", "Vai para a mostra com o site que já tem e se cadastra nos das outras. Ninguém fica de fora da festa por causa do PHP"),
]


# ============================================================
# ROTEIRO
# ============================================================
def build_roteiro():
    doc = Document()
    setup_page(doc)

    cabecalho_documento(
        doc,
        "ÚLTIMA AULA: O SITE RECEBE CADASTROS E O TÉCNICO SAI PARA O MERCADO",
        f"Roteiro do professor · Formatura · {DATA} · Curso FIC Montador e Reparador de Computadores · CEJA Itapiranga – SC",
    )

    add_heading(doc, "A IDEIA DESTA NOITE")
    add_para(doc, "É a última aula e a turma se forma. A noite tem duas metades. Na primeira, o servidor de cada equipe dá o último passo que faltava: o site deixa de ser só uma vitrine e passa a receber cadastros de visitantes, guardados num banco de dados. Isso vira a mostra: as equipes visitam os sites umas das outras, se cadastram e veem a lista de nomes crescer. Depois, olhando o banco por dentro, descobrem que o dono do servidor vê bem mais do que a página mostra, e a conversa vai para a LGPD.")
    add_para(doc, "Na segunda metade, o curso vira trabalho: cada aluno monta o próprio kit do técnico (currículo, tabela de preços pesquisada, divulgação) e o checklist de atendimento que vai levar na carteira. A noite fecha com a carta para si mesmo e a entrega dos certificados.")
    add_para(doc, "A frase da noite: \"O que vocês fizeram aqui é serviço que se vende.\"", bold=True, color=COR_PRIMARIA)

    add_heading(doc, "O que se resolve nesta noite", level=2)
    add_para(doc, "Cada aluno sai sabendo instalar o PHP e o banco SQLite num servidor, publicar uma página que recebe e guarda dados, consultar e apagar registros no banco pelo terminal, explicar por que o dono do servidor responde pelos dados dos visitantes, e apresentar o que aprendeu em linguagem de mercado: currículo, preço e divulgação.")

    add_heading(doc, "Onde a turma está", level=2)
    add_para(doc, "A turma chegou até o acesso pelo PuTTY: Ubuntu Server instalado nas máquinas físicas, Nginx com a página da equipe, reserva de IP .10 no roteador. Não fizeram WinSCP, cadastro, login nem a VM. A noite de hoje parte daí e usa um cadastro.php em arquivo único, criado por um bloco colado: nada depende de arquivo que eles ainda não têm.")
    add_para(doc, "O bloco do PHP foi testado num PHP de verdade; a configuração do Nginx é a padrão do Ubuntu, mas não foi ensaiada nestas máquinas. Por isso o Bloco 2 tem folga e há plano B para quem travar.", italic=True, color=COR_ALERTA)

    add_hr(doc)

    add_heading(doc, "ANTES DA AULA")
    add_heading(doc, "As bancadas", level=2)
    add_bullet(doc, "Ligue servidores e roteadores ANTES da turma chegar: assim a atualização automática do Ubuntu termina e não trava o apt (erro \"Could not get lock\")")
    add_bullet(doc, "Internet nos roteadores das equipes: hoje se instala o PHP pelo apt. Teste um ping -c 3 google.com em um servidor")
    add_bullet(doc, "Tenha as senhas das equipes (fichas da instalação) à mão")

    add_heading(doc, "A página de comandos", level=2)
    add_bullet(doc, "Link: " + LINK_COMANDOS + ". A página é PRIVADA até você compartilhar: no menu Compartilhar, libere para quem tiver o link e deixe nos favoritos dos PCs")
    add_bullet(doc, "Plano B: o arquivo \"" + ARQ_COMANDOS + "\" (pasta do curso) num pendrive, aberto direto no navegador. O botão Copiar funciona igual")
    add_bullet(doc, "Se der, cole você mesmo os passos 2 a 4 numa máquina antes da aula (10 min). É o melhor seguro que existe; se não der, siga o roteiro: a tabela Se travar cobre os erros prováveis")

    add_heading(doc, "Imprima e separe", level=2)
    add_bullet(doc, "Folha do aluno (4 páginas), uma por pessoa. A parte de baixo da página 4 é a carta, que você recolhe")
    add_bullet(doc, "Envelopes ou clipes para as cartas (uma por aluno)")
    add_bullet(doc, "Certificados, se forem entregues hoje. Lista de presença assinada")
    add_bullet(doc, "Celular para a foto da turma com os equipamentos")

    add_heading(doc, "Convide", level=2)
    add_bullet(doc, "Coordenação, direção ou outra turma para a mostra (Bloco 3, por volta de 1h20 de aula). Visitante de fora se cadastra pelo celular, no Wi-Fi de uma equipe, e dá peso ao trabalho")
    add_bullet(doc, "Lanche coletivo no intervalo, se a escola permitir")

    add_hr(doc)

    add_heading(doc, "QUADRO DE TEMPO — 210 MINUTOS")
    add_table(doc, [
        ["Bloco", "Tempo", "O que acontece"],
        ["1. Abertura: a linha do tempo", "20 min", "Cada um marca no quadro e na folha o que já faz sozinho"],
        ["2. PRÁTICA — O site recebe cadastros", "50 min", "PHP, Nginx, cadastro.php, personalizar, link no site"],
        ["3. PRÁTICA — A mostra e o banco por dentro", "40 min", "Visitas cruzadas, tail -f, sqlite3, a conversa da LGPD"],
        ["INTERVALO", "15 min", "Lanche"],
        ["4. PRÁTICA — Kit do técnico", "45 min", "Currículo, pesquisa de preços, divulgação"],
        ["5. PRÁTICA — Checklist de atendimento", "20 min", "Em dupla, o passo a passo da visita ao cliente"],
        ["6. Encerramento", "20 min", "Carta para si mesmo, fala final, certificados, foto, sudo poweroff"],
    ], col_widths=[6.8, 2, 7.7])
    add_para(doc, "Blocos 2 a 5 e a carta: cerca de 165 min de atividade do aluno (79%). Rodízio de sempre nos Blocos 2 e 3: digitador, leitor, anotador. A turma costuma andar mais rápido do que o quadro: a Caixa de Ferramentas está no fim.", italic=True, color=COR_CINZA)

    add_hr(doc)

    # BLOCO 1
    add_heading(doc, "BLOCO 1 — ABERTURA: A LINHA DO TEMPO · 20 MIN")
    add_para(doc, "Página 1 da folha, parte 1.")
    add_bullet(doc, "Enquanto as bancadas ligam, escreva no quadro a linha do tempo do curso, uma linha por item (são os mesmos da folha):")
    for i, j in enumerate(JORNADA, 1):
        add_para(doc, f"{i}. {j}", size=10.5)
    add_bullet(doc, "Cada aluno marca na folha: fiz / faço sozinho hoje. Depois vai ao quadro e põe um traço no item que foi MAIS DIFÍCIL e uma estrela no que mais gostou")
    add_bullet(doc, "Leia o quadro com a turma: onde ficaram os traços? Quase sempre é a crimpagem ou a instalação do Linux. \"No começo do curso, isso tudo era palavra desconhecida.\"")
    add_para(doc, "\"Hoje falta um item nessa lista. O site de vocês só mostra coisas. Hoje ele vai receber: quem visitar vai poder se cadastrar, e vocês vão ver chegando.\"", italic=True, color=COR_PRIMARIA)

    add_hr(doc)

    # BLOCO 2
    add_heading(doc, "BLOCO 2 — PRÁTICA · O SITE RECEBE CADASTROS · 50 MIN")
    add_para(doc, "Página 1 da folha, parte 2. Passos 1 a 5 da página de comandos.")
    add_bullet(doc, "\"Até hoje o Nginx entregava páginas prontas, como uma vitrine. Para guardar um cadastro, o servidor precisa rodar um programa na hora que a pessoa clica em Enviar. Esse programa é o PHP. E o lugar onde ele guarda é o banco de dados, o SQLite: um arquivo só.\"")
    add_heading(doc, "Passo 1 — entrar e conferir (digitando)", level=2)
    for c in ["hostname", "ping -c 3 google.com", "sudo -v"]:
        add_cmd(doc, c)
    add_heading(doc, "Passos 2 a 4 — colando", level=2)
    add_bullet(doc, "Passo 2: instala PHP e SQLite e cria /var/www/dados, a pasta do banco FORA da pasta do site (\"ninguém baixa o banco pelo navegador\"). O ls /run/php/ mostra o arquivo .sock: o \"tubo\" por onde o Nginx conversa com o PHP")
    add_bullet(doc, "Passo 3: troca a configuração do Nginx. A primeira linha guarda o original: \"técnico sempre guarda o original antes de mexer\", a mesma regra do backup do roteador na Noite 8")
    add_bullet(doc, "Passo 4: cria o cadastro.php inteiro e confere sozinho. Tem que aparecer No syntax errors detected e Resposta do site: 200")
    add_para(doc, "O leitor lê o bloco em voz alta antes do Enter. Não precisa entender cada linha do PHP: peça só que achem no código onde está o nome do site, onde o dado é guardado (/var/www/dados/site.db) e a linha que diz que a lista mostra SÓ o nome. Isso volta no Bloco 3.", italic=True, color=COR_PRIMARIA)
    add_heading(doc, "Personalizar (digitando no nano)", level=2)
    add_bullet(doc, "Linha 3: $NOME_SITE, o nome do negócio da equipe. Linha 4: $COR (peçam o código ao ChatGPT, tipo #c0392b). Linha 5: $OPCOES, as opções do nicho deles. Depois php -l para conferir")
    add_bullet(doc, "Passo 5: a linha do link Cadastre-se antes do </body> do index.html, com cópia do original antes")
    add_bullet(doc, "Cada equipe faz o primeiro cadastro no próprio site e anota na folha")
    add_para(doc, "Onde dilatar: quem terminar antes muda as opções duas vezes e vê o que acontece com um cadastro antigo (continua lá, com a opção velha). Por quê? O banco guarda o que chegou; a página só oferece as opções novas.", italic=True, color=COR_DESTAQUE)

    add_hr(doc)

    # BLOCO 3
    add_heading(doc, "BLOCO 3 — PRÁTICA · A MOSTRA E O BANCO POR DENTRO · 40 MIN")
    add_para(doc, "Página 2 da folha. Passos 6 e 7 da página.")
    add_heading(doc, "A mostra — 20 min", level=2)
    add_bullet(doc, "Cada equipe deixa o site aberto na bancada e um integrante de plantão no PuTTY com sudo tail -f /var/log/nginx/access.log. Os outros visitam as bancadas das outras equipes e se cadastram (IP 192.168.1N.10/cadastro.php), com TELEFONE INVENTADO")
    add_bullet(doc, "O plantonista vê o visitante chegando no log: o IP, a hora, GET (abriu a página) e POST (enviou o cadastro). Troca o plantão a cada 5 minutos")
    add_bullet(doc, "Convidados de fora se cadastram pelo celular, no Wi-Fi de uma equipe")
    add_heading(doc, "O banco por dentro — 20 min", level=2)
    add_bullet(doc, "De volta às bancadas: sqlite3 no banco. Primeiro o COUNT, depois o SELECT * com -box: aparecem os telefones e as mensagens que a página NÃO mostra")
    add_bullet(doc, "O GROUP BY: qual opção foi mais procurada. \"É isso que o dono do negócio quer saber no fim do mês\"")
    add_bullet(doc, "Cada equipe apaga um cadastro (o de teste dela) com DELETE ... WHERE id = N. Atenção: sem o WHERE, apaga tudo. Mostre isso no quadro, não no servidor")
    add_heading(doc, "A conversa da LGPD (as perguntas da folha)", level=2)
    add_bullet(doc, "Por que a lista mostra só o nome? (Telefone é dado pessoal: expor para qualquer visitante é vazamento)")
    add_bullet(doc, "Quem vê os telefones? (Quem tem acesso ao servidor: o dono e o técnico. Por isso a senha do servidor é assunto sério)")
    add_bullet(doc, "Se alguém pedir para apagar o cadastro? (A LGPD dá esse direito à pessoa; o técnico sabe fazer: o DELETE de agora)")
    add_bullet(doc, "Fechamento: \"Quem cuida do servidor responde pelos dados de quem confiou no site. Nunca use telefone de cliente para outra coisa.\"")

    add_heading(doc, "INTERVALO — 15 MIN", level=2)
    add_para(doc, "Se houver lanche, é aqui. Os servidores ficam ligados.", italic=True, color=COR_CINZA)

    add_hr(doc)

    # BLOCO 4
    add_heading(doc, "BLOCO 4 — PRÁTICA · KIT DO TÉCNICO · 45 MIN")
    add_para(doc, "Página 3 da folha. Individual, com os celulares e os PCs das bancadas.")
    add_heading(doc, "O currículo — 20 min", level=2)
    add_bullet(doc, "Primeiro o rascunho na folha: marcar as habilidades que a pessoa REALMENTE faz (a linha do tempo do Bloco 1 ajuda) e escrever duas experiências práticas do curso com verbo de ação: \"instalei\", \"configurei\", \"publiquei\"")
    add_bullet(doc, "Depois no PC (Google Docs ou Word): o ChatGPT pode ajudar a deixar o texto bonito, mas NÃO cole CPF, endereço nem telefone no ChatGPT: esses dados vocês digitam direto no documento. Mandem o arquivo para si mesmos (e-mail ou WhatsApp)")
    add_bullet(doc, "Na formação: \"Curso FIC Montador e Reparador de Computadores — CEJA Itapiranga, 2026\" com a carga horária do certificado")
    add_heading(doc, "A tabela de preços — 15 min", level=2)
    add_bullet(doc, "Em equipe, com o celular: pesquisar quanto se cobra na região por cada serviço da folha (anúncios de técnicos, OLX, Instagram e Facebook de lojas da cidade). Anotar o preço achado e onde")
    add_bullet(doc, "Cada um escreve o preço que cobraria como iniciante e por quê. Junte no quadro a média da turma por serviço")
    add_para(doc, "Não dê o preço pronto. A discussão boa é: quanto tempo leva, quanto custa ir até lá, e por que o iniciante cobra menos mas não trabalha de graça.", italic=True, color=COR_PRIMARIA)
    add_heading(doc, "A divulgação — 10 min", level=2)
    add_bullet(doc, "O texto da folha para o ChatGPT gera um post ou cartão de visita de \"técnico de redes e computadores\". Cada um ajusta para a própria voz e escreve na folha a versão final, a que colocaria no status do WhatsApp")

    add_hr(doc)

    # BLOCO 5
    add_heading(doc, "BLOCO 5 — PRÁTICA · CHECKLIST DE ATENDIMENTO · 20 MIN")
    add_para(doc, "Página 4 da folha, parte de cima. Em dupla.")
    add_bullet(doc, "A dupla escreve o passo a passo de uma visita a um cliente que diz \"a internet não funciona\": antes de sair de casa, chegando, descobrindo o problema, resolvendo, testando, entregando")
    add_bullet(doc, "Puxe o que eles já sabem: ver as luzes do roteador e do modem (Noite 2), testar com cabo (Noite 5), conferir IP e gateway (Noite 6), testar o DNS (Noite 7), entregar com ficha (Noite 8)")
    add_bullet(doc, "Duas duplas leem o checklist delas para a turma e as outras completam o que faltou. Cada um passa a limpo o que achar melhor: é para levar na carteira")

    add_hr(doc)

    # BLOCO 6
    add_heading(doc, "BLOCO 6 — ENCERRAMENTO · 20 MIN")
    add_bullet(doc, "Pelo PuTTY, todas as equipes: sudo poweroff. É o último comando do curso")
    add_bullet(doc, "A carta (parte de baixo da página 4, 8 min): \"Daqui a um ano, eu quero estar…\". Cada um destaca, põe no envelope com o nome e entrega. Combine como vai devolver (WhatsApp com foto da carta ou entrega em mãos, em dezembro de 2027)")
    add_bullet(doc, "Sua fala final (curta). Sugestão: volte ao quadro da linha do tempo. \"No começo do curso, isso era palavra desconhecida. Hoje vocês fazem a maior parte sozinhos, e o que vocês fizeram aqui é serviço que se vende.\"")
    add_bullet(doc, "Entrega dos certificados, um por um, com aplauso. Foto da turma com os roteradores, os cabos e o servidor")

    add_hr(doc)

    add_heading(doc, "SE TRAVAR")
    add_table(doc, [["O que aparece", "O que fazer"]] + [list(r) for r in TRAVOU], col_widths=[5.5, 11])

    add_hr(doc)

    add_heading(doc, "SE PERGUNTAREM")
    add_para(doc, "\"O site continua no ar depois do curso?\"", bold=True)
    add_para(doc, "> \"Só enquanto a máquina estiver ligada e na rede da escola. Para um site de verdade, na internet, se aluga um servidor num data center ou uma hospedagem. O que vocês fizeram é o mesmo trabalho, só que aqui dentro.\"", italic=True)
    add_para(doc, "\"Posso colocar no currículo que sei Linux?\"", bold=True)
    add_para(doc, "> \"Pode colocar o que você fez: instalou o Ubuntu Server, publicou site com Nginx, acessou por SSH. Escreva o que fez, não o nome solto. Na entrevista, você explica com o exemplo da aula.\"", italic=True)
    add_para(doc, "\"Como consigo o primeiro cliente?\"", bold=True)
    add_para(doc, "> \"Quase sempre é alguém conhecido: família, vizinho, a loja onde você compra. Faça um serviço bem feito, entregue com ficha, e peça para indicarem. Um cliente satisfeito traz o próximo.\"", italic=True)
    add_para(doc, "\"Dá para ser MEI fazendo isso?\"", bold=True)
    add_para(doc, "> \"Há ocupações de manutenção de computadores e redes no MEI. Confira a lista atual no Portal do Empreendedor (gov.br) antes de abrir: as regras mudam.\"", italic=True)
    add_para(doc, "\"Onde continuo estudando?\"", bold=True)
    add_para(doc, "> \"Cursos técnicos de informática e redes nas instituições públicas da região, e cursos gratuitos online. Quem já tem o certificado deste curso parte com vantagem.\"", italic=True)

    add_hr(doc)

    add_heading(doc, "DEPOIS DA AULA")
    add_bullet(doc, "Guarde as cartas num envelope grande com a data de devolução: dezembro de 2027. Anote no calendário do celular")
    add_bullet(doc, "Destino das máquinas: se vão para outra turma, Reset nos roteadores e reinstalação. Se ficam, apague o banco (sudo rm /var/www/dados/site.db) e troque as senhas de equipeN")
    add_bullet(doc, "Lista de presença e registro final no diário")

    add_hr(doc)

    add_heading(doc, "DESCRITIVO PARA O DIÁRIO")
    add_para(doc, "Realizei o encerramento do curso. Os estudantes retomaram a trajetória do curso em linha do tempo e autoavaliaram as habilidades desenvolvidas. Em equipes, instalaram a linguagem PHP e o banco de dados SQLite no servidor Linux, configuraram o servidor web para executar páginas dinâmicas e publicaram uma página de cadastro que grava os dados dos visitantes e exibe publicamente apenas os nomes. Realizaram mostra dos servidores com visitas cruzadas, acompanharam os acessos pelo registro do servidor e consultaram, contaram, agruparam e excluíram registros diretamente no banco de dados, discutindo a responsabilidade do técnico sobre dados pessoais à luz da LGPD. Na sequência, elaboraram currículo com as competências do curso, pesquisaram preços de serviços técnicos na região e produziram material de divulgação profissional, e construíram em dupla um checklist de atendimento técnico a clientes. Encerramos com carta de projeto pessoal e entrega dos certificados.")

    add_hr(doc)

    add_heading(doc, "CAIXA DE FERRAMENTAS DIDÁTICAS", color=COR_DESTAQUE)
    add_para(doc, "Se sobrar tempo (a turma costuma andar mais rápido do que o quadro):", italic=True, color=COR_CINZA)
    add_para(doc, "1. O relatório do mês", bold=True)
    add_para(doc, "Com o sqlite3, a equipe responde no papel as perguntas do \"dono do negócio\": quantos cadastros, qual opção venceu, a que horas chegou o primeiro e o último (SELECT MIN(criado_em), MAX(criado_em) FROM cadastros;), quem deixou mensagem. Escreve um bilhete de 5 linhas para o dono, sem comando nenhum. 15 min.")
    add_para(doc, "2. O perfil comercial no celular", bold=True)
    add_para(doc, "Quem tem WhatsApp Business monta o catálogo com os serviços e os preços da página 3; quem não tem, faz o mesmo num cartaz em papel. A turma passa e escolhe o mais claro. 20 min.")
    add_para(doc, "3. O mural da turma", bold=True)
    add_para(doc, "Um cartaz grande: cada um escreve uma coisa que aprendeu com um colega (não com o professor). Fica na sala para a próxima turma. 15 min.")
    add_para(doc, "4. A página Sobre a equipe", bold=True)
    add_para(doc, "Pedem ao ChatGPT uma página sobre.html com o nome dos integrantes (só o primeiro nome) e o que cada um fez no servidor, no mesmo visual do index. sudo nano para publicar e um link no index. 20 min.")
    add_para(doc, "5. O cliente que não entende", bold=True)
    add_para(doc, "Por escrito: a equipe explica, para um dono de loja que nunca ouviu falar de servidor, o que é o site com cadastro, quanto custaria manter e o que ele precisa guardar (senha, ficha). Máximo 10 linhas, sem palavra técnica. Outra equipe lê e sublinha o que ainda ficou difícil. 20 min.")

    path = os.path.join(OUTDIR, f"Roteiro - {TITULO_ARQ}.docx")
    doc.save(path)
    return path


# ============================================================
# FOLHA DO ALUNO
# ============================================================
def build_folha():
    doc = Document()
    setup_page(doc, margem=Cm(1.6))

    # PÁGINA 1 — Linha do tempo + cadastro
    cabecalho_documento(
        doc,
        "DO CABO AO SITE QUE RECEBE CADASTROS",
        f"Última aula · {DATA} · Curso FIC · CEJA Itapiranga · 1 de 4",
    )
    campo(doc, "Nome: _____________________________________________     Equipe: ______   Servidor: 192.168.____.10", space_after=6, size=10)

    add_heading(doc, "1  A linha do tempo do curso", level=2)
    add_para(doc, "Marque com sinceridade. Ninguém dá nota para esta tabela.", italic=True, size=9, color=COR_CINZA)
    tbl = add_table(doc, [["No curso, eu…", "Fiz", "Faço sozinho hoje"]] + [[j, "☐", "☐"] for j in JORNADA],
                    col_widths=[12.4, 1.8, 3.2])
    small_table(tbl, size=9.5)
    campo(doc, "O mais difícil foi: ______________________________   O que eu mais gostei: ______________________________", size=10)

    add_heading(doc, "2  O site recebe cadastros (passos 1 a 5 da página)", level=2)
    tbl = add_table(doc, [["Passo", "✓"],
                          ["hostname mostrou servidor-equipe____ e o ping respondeu", "☐"],
                          ["Passo 2 colado: php -v mostrou a versão ________ e apareceu um arquivo .sock", "☐"],
                          ["Passo 3 colado: o nginx -t disse syntax is ok e o site antigo continua no ar", "☐"],
                          ["Passo 4 colado: No syntax errors detected   ·   Resposta do site: ______", "☐"],
                          ["Personalizado no nano e conferido com php -l", "☐"],
                          ["Link Cadastre-se no index.html (com cópia do original antes)", "☐"],
                          ["Primeiro cadastro feito pela própria equipe", "☐"]],
                    col_widths=[15.4, 2])
    small_table(tbl, size=9.5)
    campo(doc, "Nome do negócio: ___________________________   Cor: #__________", size=10)
    campo(doc, "As opções do cadastro: ___________________________________________________________", size=10)
    campo(doc, "Onde o servidor guarda os cadastros (o caminho do arquivo)? _____________________________", size=10)
    campo(doc, "Por que esse arquivo fica FORA da pasta /var/www/html? ____________________________________", size=10)

    # PÁGINA 2 — Mostra e banco
    doc.add_page_break()
    cabecalho_documento(
        doc,
        "A MOSTRA E O BANCO POR DENTRO",
        "Última aula · 2 de 4",
    )

    add_heading(doc, "1  Visitas (telefone sempre inventado)", level=2)
    tbl = add_table(doc, [["Equipe", "Endereço que abri", "Nome do negócio", "Me cadastrei", "Meu nome apareceu na lista"]] +
                    [["", "192.168.____.10/cadastro.php", "", "☐", "☐"] for _ in range(5)],
                    col_widths=[1.6, 5.6, 4.6, 2.2, 3.4])
    small_table(tbl, size=9)
    for row in tbl.rows[1:]:
        row.height = Cm(0.75)

    add_heading(doc, "2  No meu plantão (sudo tail -f /var/log/nginx/access.log)", level=2)
    campo(doc, "Um IP que visitou o nosso site: 192.168.______.______   A linha dizia  ☐ GET   ☐ POST", size=10)
    campo(doc, "O que é GET e o que é POST, com as suas palavras? ______________________________________________", size=10)

    add_heading(doc, "3  O banco do nosso site (sqlite3)", level=2)
    tbl = add_table(doc, [["Pergunta", "Resposta"],
                          ["Quantos cadastros chegaram? (COUNT)", ""],
                          ["Qual opção foi a mais procurada? (GROUP BY)", ""],
                          ["O que o SELECT * mostrou que a página NÃO mostra?", ""],
                          ["Qual id a equipe apagou com o DELETE?", ""]],
                    col_widths=[9, 8.4])
    small_table(tbl, size=9.5)
    for row in tbl.rows[1:]:
        row.height = Cm(0.8)
    campo(doc, "O que aconteceria se o DELETE fosse digitado sem o WHERE id = ...? _____________________________", size=10)

    add_heading(doc, "4  Os dados das pessoas (LGPD)", level=2)
    campo(doc, "Por que a lista pública mostra só o nome, e não o telefone?", bold=True, size=10)
    linha(doc)
    campo(doc, "Quem consegue ver os telefones? O que isso muda na senha do servidor?", bold=True, size=10)
    linha(doc)
    campo(doc, "Uma pessoa liga e pede: \"apaguem o meu cadastro\". O que o técnico faz?", bold=True, size=10)
    linha(doc)

    # PÁGINA 3 — Kit do técnico
    doc.add_page_break()
    cabecalho_documento(
        doc,
        "KIT DO TÉCNICO",
        "Última aula · 3 de 4",
    )

    add_heading(doc, "1  Rascunho do currículo", level=2)
    add_para(doc, "CPF, endereço e telefone você digita direto no documento. Nunca no ChatGPT.", italic=True, size=9, color=COR_ALERTA)
    campo(doc, "Objetivo (uma frase): ____________________________________________________________________", size=10)
    campo(doc, "Formação: Curso FIC Montador e Reparador de Computadores — CEJA Itapiranga, 2026 — ______ horas", size=10)
    add_para(doc, "Habilidades técnicas: marque só o que você faz de verdade.", bold=True, size=10)
    tbl = add_table(doc, [["Habilidade", "✓"]] + [[h, "☐"] for h in HABILIDADES], col_widths=[16, 1.4])
    small_table(tbl, size=9)
    campo(doc, "Experiência prática no curso (comece com um verbo: instalei, configurei, publiquei…)", bold=True, size=10)
    campo(doc, "1. ______________________________________________________________________________________", size=10)
    campo(doc, "2. ______________________________________________________________________________________", size=10)

    add_heading(doc, "2  Quanto se cobra (pesquisa no celular)", level=2)
    tbl = add_table(doc, [["Serviço", "Preço que achei", "Onde achei", "Eu cobraria"]] + [[s, "", "", ""] for s in SERVICOS],
                    col_widths=[7.4, 2.8, 4.4, 2.8])
    small_table(tbl, size=9)
    for row in tbl.rows[1:]:
        row.height = Cm(0.75)
    campo(doc, "Por que o meu preço é esse? ______________________________________________________________", size=10)

    add_heading(doc, "3  A divulgação", level=2)
    add_para(doc, "Pedido para o ChatGPT: \"Escreva um texto curto para o status do WhatsApp de um técnico iniciante de redes e computadores em Itapiranga – SC. Serviços: [os da tabela que você faz]. Tom simples e confiável, sem exagero, sem emoji em excesso. Termine com: chame no WhatsApp.\"", size=9.5)
    campo(doc, "A minha versão final, do meu jeito:", bold=True, size=10)
    linha(doc)
    linha(doc)

    # PÁGINA 4 — Checklist + carta
    doc.add_page_break()
    cabecalho_documento(
        doc,
        "CHECKLIST DE ATENDIMENTO E CARTA",
        "Última aula · 4 de 4",
    )

    add_heading(doc, "1  O cliente ligou: \"a internet não funciona\" (em dupla)", level=2)
    tbl = add_table(doc, [["Momento", "O que eu faço"],
                          ["Antes de sair de casa (o que levo, o que pergunto por telefone)", ""],
                          ["Chegando (o que olho primeiro)", ""],
                          ["Descobrindo o problema (luzes, cabo, IP e gateway, DNS…)", ""],
                          ["Resolvendo", ""],
                          ["Testando com o cliente", ""],
                          ["Entregando (ficha, senha, explicação, preço)", ""]],
                    col_widths=[6.4, 11])
    small_table(tbl, size=9.5)
    for row in tbl.rows[1:]:
        row.height = Cm(1.25)
    campo(doc, "Dupla: _____________________ e _____________________", size=10)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    r = p.add_run("✂ " + "- " * 52)
    r.font.size = Pt(9)
    r.font.color.rgb = COR_CINZA

    add_heading(doc, "2  Carta para mim, daqui a um ano", level=2)
    add_para(doc, "Destaque na linha pontilhada e entregue ao professor no envelope. Ela volta para você em dezembro de 2027.", italic=True, size=9, color=COR_CINZA)
    campo(doc, "Nome: _____________________________________   WhatsApp para devolver a carta: (____) __________________", size=10)
    campo(doc, "Daqui a um ano, eu quero estar…", bold=True, size=10)
    for _ in range(3):
        linha(doc)
    campo(doc, "Uma coisa deste curso que eu não quero esquecer:", bold=True, size=10)
    linha(doc)
    campo(doc, "Um conselho para o meu eu de 2027:", bold=True, size=10)
    linha(doc)
    add_para(doc, "Itapiranga, 16 de dezembro de 2026 · CEJA Itapiranga – SC", italic=True, size=9, color=COR_CINZA, align=WD_ALIGN_PARAGRAPH.CENTER)

    path = os.path.join(OUTDIR, f"Folha do Aluno - {TITULO_ARQ}.docx")
    doc.save(path)
    return path


if __name__ == "__main__":
    print("  →", build_roteiro())
    print("  →", build_folha())
