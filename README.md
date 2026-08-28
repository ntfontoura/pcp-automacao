# PCP · Automação Industrial

Web App de Planejamento e Controle da Produção. Versão independente (fora do Claude),
pronta para rodar localmente e publicar no GitHub Pages, usando o **Firebase Firestore**
como banco de dados (gratuito no plano Spark, mais que suficiente para ~50 projetos/ano).

Login inicial: **Admin** / **Clpai26!**

---

## 1. Criar o banco de dados (Firebase) — 5 minutos

1. Acesse https://console.firebase.google.com e crie um projeto novo (gratuito).
2. No menu lateral, vá em **Build > Firestore Database** e clique em "Criar banco de dados".
   Escolha uma região próxima (ex: `southamerica-east1`) e inicie em modo produção.
3. Ainda no Firestore, vá na aba **Regras** e cole o conteúdo do arquivo
   [`firestore.rules`](./firestore.rules) deste projeto. Publique.
4. Vá em **Build > Authentication > Sign-in method** e ative o provedor **Anônimo**.
   (é isso que autentica o navegador de cada colega, sem exigir cadastro de usuário).
5. Vá em **Configurações do projeto** (ícone de engrenagem) > role até "Seus apps" >
   clique no ícone `</>` para adicionar um "App da Web". Dê um nome e finalize.
6. Copie o objeto `firebaseConfig` gerado e cole em `src/firebase.js`, substituindo os
   valores de exemplo (`SUA_API_KEY_AQUI`, `SEU_PROJETO`, etc).

## 2. Rodar localmente

Pré-requisito: [Node.js](https://nodejs.org) instalado (versão 18 ou superior).

```bash
npm install
npm run dev
```

Abra o endereço mostrado no terminal (algo como `http://localhost:5173`) e teste o login.

## 3. Publicar no GitHub Pages

### Passo a passo

1. Crie um repositório novo no GitHub (ex: `pcp-automacao`) e suba este projeto:

   ```bash
   git init
   git add .
   git commit -m "PCP Automação - versão inicial"
   git branch -M main
   git remote add origin https://github.com/SEU-USUARIO/SEU-REPOSITORIO.git
   git push -u origin main
   ```

2. Abra `vite.config.js` e ajuste a linha `base` para o nome exato do seu repositório:

   ```js
   base: '/SEU-REPOSITORIO/',
   ```

   Se você já fez o passo 1 com um nome diferente de `pcp-automacao`, edite o arquivo,
   faça `git add . && git commit -m "ajusta base" && git push` antes de continuar.

3. No GitHub, vá em **Settings > Pages** do repositório e, em "Source", selecione
   **GitHub Actions**.

4. Pronto — o workflow em `.github/workflows/deploy.yml` já está configurado para
   publicar automaticamente a cada `git push` na branch `main`. Depois do primeiro
   deploy (acompanhe em "Actions"), o link ficará disponível em:

   ```
   https://SEU-USUARIO.github.io/SEU-REPOSITORIO/
   ```

   Esse é o link que você compartilha com os colegas. Todos que acessarem verão os
   mesmos projetos e configurações, porque os dados ficam salvos no Firestore, não
   no navegador de cada pessoa.

### Alternativa manual (sem GitHub Actions)

```bash
npm run build
npm run deploy
```

O script `deploy` (pacote `gh-pages`, já incluso) publica a pasta `dist/` na branch
`gh-pages`. Nesse caso, em Settings > Pages, escolha "Deploy from a branch" e selecione
`gh-pages`.

---

## Sobre segurança

O login (Admin/senha) é apenas uma trava de tela feita no próprio app — como pedido no
escopo original, não há cadastro de usuários nem níveis de permissão. As regras do
Firestore (`firestore.rules`) exigem que o navegador esteja autenticado (login anônimo
automático) para ler ou gravar dados, o que evita acesso direto à API por quem não abriu
o site, mas **não substitui uma autenticação real**. Se no futuro isso for uma
preocupação (dados mais sensíveis, mais usuários), o caminho natural é trocar o login
anônimo por **Firebase Authentication** com e-mail e senha por colaborador.

## Estrutura do projeto

```
src/
  App.jsx        → toda a lógica e telas do sistema (login, planejamento, projetos,
                    calendário, configurações)
  storage.js      → adaptador que salva/lê os dados no Firestore
  firebase.js     → configuração e autenticação do Firebase
  main.jsx        → ponto de entrada do React
firestore.rules   → regras de segurança para colar no console do Firebase
.github/workflows/deploy.yml → publicação automática no GitHub Pages
```

## Backups

Os dados moram no Firestore do seu próprio projeto Firebase — você pode exportá-los a
qualquer momento em **Firestore Database > ⋮ > Exportar** (requer plano Blaze) ou, mais
simples, usar o botão "Exportar Relatório" (XLSX) já disponível na aba "Projetos
Registrados" do próprio app.
