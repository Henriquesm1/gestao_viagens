# Publicar no GitHub Pages

## 1. Criar o repositório no GitHub

Crie um repositório (ex.: `BI_VIAGENS`) e envie o código:

```bash
git init
git add .
git commit -m "Primeiro commit"
git branch -M main
git remote add origin https://github.com/SEU_USUARIO/SEU_REPO.git
git push -u origin main
```

O **nome do repositório** importa: o site ficará em  
`https://SEU_USUARIO.github.io/SEU_REPO/`

## 2. Ativar GitHub Pages (Actions)

1. No GitHub: **Settings** → **Pages**
2. Em **Build and deployment** → **Source**: escolha **GitHub Actions** (não “Deploy from a branch”).

## 3. Deploy automático

O arquivo `.github/workflows/deploy-pages.yml` já está configurado.

A cada **push** na branch `main` (ou `master`), o workflow:

- instala dependências
- roda `npm run build` com `VITE_BASE=/NOME_DO_REPO/` (nome do repositório automático)
- publica a pasta `dist` no GitHub Pages

Aguarde o workflow terminar (aba **Actions**). Em alguns minutos o site deve abrir.

## 4. Testar localmente com o mesmo `base` do GitHub

No PowerShell (troque `SEU_REPO` pelo nome real do repositório):

```powershell
$env:VITE_BASE="/SEU_REPO/"; npm run build; npm run preview
```

No Linux/macOS:

```bash
VITE_BASE=/SEU_REPO/ npm run build && npm run preview
```

## Problemas comuns

- **Página em branco / 404**: confira se o `base` bate com o nome do repo (`/BI_VIAGENS/` ≠ `/bi-viagens/`).
- **Assets quebrados**: sempre use build com `VITE_BASE` igual ao caminho do site no GitHub Pages.
