"""Gera as páginas de comandos dos Encontros 2 a 4 (site, cadastro, login, VM).

Junta scripts/site_servidor/estilo.html com o corpo de cada encontro e coloca,
escapado, o código de cada arquivo em {{code:caminho}}.
"""
import html
import re
from pathlib import Path

BASE = Path(__file__).resolve().parent / "site_servidor"
SAIDA = Path(__file__).resolve().parent.parent

PAGINAS = [
    ("pagina_encontro2.html", "Site da Equipe · Encontro 2",
     "Comandos - Servidores 2 - Paginas, fotos e cadastro.html"),
    ("pagina_encontro3.html", "Entrega do Servidor · Encontro 3",
     "Comandos - Servidores 3 - Login, edicao e entrega.html"),
    ("pagina_encontro4.html", "Máquina Virtual · Encontro 4",
     "Comandos - Servidores 4 - Maquina virtual no VirtualBox.html"),
    ("pagina_formatura.html", "Cadastro · Formatura",
     "Comandos - Formatura - Cadastro.html"),
]

BUSCA = {
    "pagina_formatura.html": "Página de comandos para a última aula de um curso de servidores Linux: "
    "cada equipe instala PHP e SQLite no Ubuntu Server pelo PuTTY e publica uma página de cadastro no Nginx, com lista pública só de nomes. "
    "Blocos com botão Copiar, tabela de comandos, consultas SQL e um quadro de problemas e soluções. "
    "Parecido com um guia de laboratório ou tutorial passo a passo.",
}

estilo = (BASE / "estilo.html").read_text(encoding="utf-8")


def codigo(m):
    return html.escape((BASE / m.group(1)).read_text(encoding="utf-8").rstrip("\n"), quote=False)


for corpo, titulo, destino in PAGINAS:
    texto = (BASE / corpo).read_text(encoding="utf-8")
    texto = re.sub(r"\{\{code:([^}]+)\}\}", codigo, texto)
    assert "{{" not in texto, corpo
    cabeca = estilo.replace("{{titulo}}", titulo)
    if corpo in BUSCA:
        cabeca = cabeca.replace("</title>", '</title>\n<meta name="claude:search" content="' + BUSCA[corpo] + '">', 1)
    (SAIDA / destino).write_text(cabeca + texto, encoding="utf-8")
    print("gerado:", destino)
