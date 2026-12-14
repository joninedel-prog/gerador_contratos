sudo tee /var/www/html/cadastro.php > /dev/null <<'FIM'
<?php
// Cadastro do site. A equipe troca só estas linhas:
$NOME_SITE = 'Equipe __N__';
$COR = '#1f3b57';
$OPCOES = ['Pedir orçamento', 'Agendar horário', 'Tirar uma dúvida'];

// O banco: um arquivo só, guardado FORA da pasta do site
$banco = new PDO('sqlite:/var/www/dados/site.db');
$banco->setAttribute(PDO::ATTR_ERRMODE, PDO::ERRMODE_EXCEPTION);
$banco->exec("CREATE TABLE IF NOT EXISTS cadastros (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  nome TEXT NOT NULL,
  telefone TEXT NOT NULL,
  opcao TEXT NOT NULL,
  mensagem TEXT,
  criado_em TEXT DEFAULT (datetime('now', 'localtime'))
)");

// h(): mostra o texto do visitante como texto, nunca como código
function h($t) { return htmlspecialchars((string) $t, ENT_QUOTES, 'UTF-8'); }
// corta(): limita o tamanho do texto sem quebrar acento
function corta($t, $max) { return iconv_substr(trim((string) $t), 0, $max, 'UTF-8'); }

// Chegou um cadastro? Confere, guarda no banco e volta para a página
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
  $nome = corta($_POST['nome'] ?? '', 60);
  $telefone = corta($_POST['telefone'] ?? '', 20);
  $opcao = $_POST['opcao'] ?? '';
  $mensagem = corta($_POST['mensagem'] ?? '', 400);
  if ($nome !== '' && $telefone !== '' && in_array($opcao, $OPCOES, true)) {
    $sql = $banco->prepare('INSERT INTO cadastros (nome, telefone, opcao, mensagem) VALUES (?, ?, ?, ?)');
    $sql->execute([$nome, $telefone, $opcao, $mensagem]);
    header('Location: cadastro.php?ok=' . urlencode($nome));
    exit;
  }
  header('Location: cadastro.php?erro=1');
  exit;
}

// A lista pública mostra SÓ o nome e a hora. Telefone e mensagem ficam no banco.
$lista = $banco->query('SELECT nome, criado_em FROM cadastros ORDER BY id DESC')->fetchAll();
?>
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Cadastre-se - <?= h($NOME_SITE) ?></title>
<style>
  body { font-family: Arial, sans-serif; margin: 0; background: #f4f4f4; color: #222; }
  header { background: <?= h($COR) ?>; color: #fff; padding: 20px 16px; text-align: center; }
  header h1 { margin: 0; font-size: 26px; }
  header a { color: #fff; }
  main { max-width: 760px; margin: 20px auto; padding: 0 14px; }
  form, .lista { background: #fff; border-radius: 10px; padding: 16px; margin-bottom: 16px; }
  label { display: block; font-weight: bold; margin-top: 12px; }
  input, select, textarea { width: 100%; padding: 10px; font-size: 16px; box-sizing: border-box; margin-top: 4px; }
  button { background: <?= h($COR) ?>; color: #fff; border: 0; padding: 12px 20px; font-size: 16px; border-radius: 6px; margin-top: 14px; cursor: pointer; }
  .ok { background: #e6f6ea; padding: 12px; border-radius: 6px; margin-bottom: 14px; }
  .erro { background: #fde8e8; padding: 12px; border-radius: 6px; margin-bottom: 14px; }
  .lista ul { list-style: none; padding: 0; margin: 0; }
  .lista li { padding: 8px 0; border-bottom: 1px solid #eee; }
  .lista small { color: #666; }
  footer { text-align: center; color: #666; font-size: 13px; padding: 20px; }
</style>
</head>
<body>
<header>
  <h1><?= h($NOME_SITE) ?></h1>
  <p><a href="index.html">Voltar ao site</a></p>
</header>
<main>
  <?php if (isset($_GET['ok'])): ?><p class="ok">Recebemos o seu cadastro, <?= h($_GET['ok']) ?>! Logo entramos em contato.</p><?php endif; ?>
  <?php if (isset($_GET['erro'])): ?><p class="erro">Preencha o nome, o telefone e escolha uma opção.</p><?php endif; ?>
  <form method="post">
    <h2>Cadastre-se</h2>
    <label>Nome <input name="nome" required maxlength="60"></label>
    <label>Telefone <input name="telefone" required maxlength="20" placeholder="(49) 90000-0000"></label>
    <label>O que você procura
      <select name="opcao">
        <?php foreach ($OPCOES as $o): ?><option><?= h($o) ?></option><?php endforeach; ?>
      </select>
    </label>
    <label>Mensagem <textarea name="mensagem" rows="3" maxlength="400"></textarea></label>
    <button type="submit">Enviar cadastro</button>
  </form>
  <div class="lista">
    <h2>Já se cadastraram: <?= count($lista) ?></h2>
    <ul>
      <?php foreach ($lista as $c): ?>
        <li><?= h($c['nome']) ?> <small>· <?= h($c['criado_em']) ?></small></li>
      <?php endforeach; ?>
    </ul>
  </div>
</main>
<footer>Site hospedado no servidor da equipe · Linux, Nginx, PHP e SQLite · Curso FIC CEJA Itapiranga</footer>
</body>
</html>
FIM
php -l /var/www/html/cadastro.php
curl -s -o /dev/null -w "Resposta do site: %{http_code}\n" http://localhost/cadastro.php
