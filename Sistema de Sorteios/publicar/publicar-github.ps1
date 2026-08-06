# Publicar Máquina da Sorte no GitHub Pages
# Antes de rodar: gh auth login

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

Write-Host "=== Máquina da Sorte — Publicação GitHub Pages ===" -ForegroundColor Cyan

# Verificar login
gh auth status 2>$null
if ($LASTEXITCODE -ne 0) {
  Write-Host "`nVoce precisa fazer login no GitHub primeiro:" -ForegroundColor Yellow
  Write-Host "  gh auth login" -ForegroundColor White
  Write-Host "`nDepois rode este script novamente." -ForegroundColor Yellow
  exit 1
}

$repoName = "maquina-da-sorte"

# Inicializar git local (somente esta pasta)
if (-not (Test-Path ".git")) {
  git init
  git branch -M main
}

git add index.html
git diff --cached --quiet
if ($LASTEXITCODE -ne 0) {
  git commit -m "Publicar Máquina da Sorte"
} else {
  Write-Host "Nenhuma alteracao para commitar." -ForegroundColor Gray
}

# Criar repositorio e enviar
$repoExists = gh repo view $repoName 2>$null
if ($LASTEXITCODE -ne 0) {
  Write-Host "Criando repositorio $repoName..." -ForegroundColor Green
  gh repo create $repoName --public --source=. --remote=origin --push
} else {
  Write-Host "Repositorio ja existe, enviando atualizacoes..." -ForegroundColor Green
  git remote remove origin 2>$null
  gh repo set-default $repoName 2>$null
  git remote add origin "https://github.com/$(gh api user -q .login)/$repoName.git"
  git push -u origin main --force
}

# Ativar GitHub Pages
$user = gh api user -q .login
Write-Host "Ativando GitHub Pages..." -ForegroundColor Green
gh api -X POST "/repos/$user/$repoName/pages" -f "build_type=legacy" -f "source[branch]=main" -f "source[path]=/" 2>$null
if ($LASTEXITCODE -ne 0) {
  gh api -X PUT "/repos/$user/$repoName/pages" -f "build_type=legacy" -f "source[branch]=main" -f "source[path]=/" 2>$null
}

Start-Sleep -Seconds 3
$url = "https://$user.github.io/$repoName/"

Write-Host "`n=== Publicado com sucesso! ===" -ForegroundColor Green
Write-Host "Link do site: $url" -ForegroundColor Cyan
Write-Host "`nCompartilhe este link no WhatsApp." -ForegroundColor White
Write-Host "(Pode levar 1-2 minutos para ficar online na primeira vez)`n" -ForegroundColor Gray
