sudo tee /var/www/html/recados.php > /dev/null <<'FIM'
<?php
// Livro de recados da formatura. Troque só a linha de baixo:
$NOME = 'Equipe __N__';

// O banco: um arquivo só, guardado FORA da pasta do site
$banco = new PDO('sqlite:/var/www/dados/recados.db');
$banco->setAttribute(PDO::ATTR_ERRMODE, PDO::ERRMODE_EXCEPTION);
$banco->exec("CREATE TABLE IF NOT EXISTS recados (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  nome TEXT NOT NULL,
  recado TEXT NOT NULL,
  criado_em TEXT DEFAULT (datetime('now', 'localtime'))
)");

// h(): mostra o texto do visitante como texto, nunca como código
function h($t) { return htmlspecialchars((string) $t, ENT_QUOTES, 'UTF-8'); }

// Chegou um recado? Guarda no banco e volta para a página
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
  $nome = trim($_POST['nome'] ?? '');
  $recado = trim($_POST['recado'] ?? '');
  if ($nome !== '' && $recado !== '') {
    $sql = $banco->prepare('INSERT INTO recados (nome, recado) VALUES (?, ?)');
    $sql->execute([iconv_substr($nome, 0, 60, "UTF-8"), iconv_substr($recado, 0, 400, "UTF-8")]);
    header('Location: recados.php?ok=1');
    exit;
  }
  header('Location: recados.php');
  exit;
}

$lista = $banco->query('SELECT nome, recado, criado_em FROM recados ORDER BY id DESC')->fetchAll();
?>
<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Livro de recados - <?= h($NOME) ?></title>
<style>
  body { font-family: Arial, sans-serif; margin: 0; background: #f5f1e8; color: #222; }
  header { background: #1f3b57; color: #fff; padding: 22px 16px; text-align: center; }
  header h1 { margin: 0; font-size: 26px; }
  header p { margin: 6px 0 0; color: #f0c95a; }
  main { max-width: 760px; margin: 20px auto; padding: 0 14px; }
  form, .recado { background: #fff; border-radius: 10px; padding: 16px; margin-bottom: 14px; }
  label { display: block; font-weight: bold; margin-top: 10px; }
  input, textarea { width: 100%; padding: 10px; font-size: 16px; box-sizing: border-box; margin-top: 4px; }
  button { background: #1f3b57; color: #fff; border: 0; padding: 12px 20px; font-size: 16px; border-radius: 6px; margin-top: 12px; cursor: pointer; }
  .ok { background: #e6f6ea; padding: 12px; border-radius: 6px; margin-bottom: 14px; }
  .recado p { margin: 0 0 8px; white-space: pre-wrap; }
  .recado small { color: #666; }
  footer { text-align: center; color: #666; font-size: 13px; padding: 20px; }
</style>
</head>
<body>
<header>
  <h1>Livro de recados - <?= h($NOME) ?></h1>
  <p>Formatura do Curso FIC · CEJA Itapiranga · 2026</p>
</header>
<main>
  <?php if (isset($_GET['ok'])): ?><p class="ok">Recado guardado. Obrigado!</p><?php endif; ?>
  <form method="post">
    <label>Seu nome <input name="nome" required maxlength="60"></label>
    <label>Seu recado <textarea name="recado" rows="4" required maxlength="400"></textarea></label>
    <button type="submit">Deixar recado</button>
  </form>
  <h2><?= count($lista) ?> recado(s)</h2>
  <?php foreach ($lista as $r): ?>
    <div class="recado">
      <p><?= h($r['recado']) ?></p>
      <small><?= h($r['nome']) ?> · <?= h($r['criado_em']) ?></small>
    </div>
  <?php endforeach; ?>
</main>
<footer>Site hospedado no próprio servidor da equipe, com Linux, Nginx, PHP e SQLite.</footer>
</body>
</html>
FIM
php -l /var/www/html/recados.php
curl -s -o /dev/null -w "Resposta do site: %{http_code}\n" http://localhost/recados.php
