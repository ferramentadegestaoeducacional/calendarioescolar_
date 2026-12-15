# 📅 Calendário Escolar — página do aplicativo (GitHub Pages)

Página mínima que abre o **Calendário Escolar Digital** (Google Apps Script) em tela cheia e permite
**adicionar o ícone à tela inicial** do celular. O login, as telas e os dados continuam exatamente
como hoje: tudo roda no seu app `/exec`; esta página só o "embrulha".

## Arquivos

```
├── index.html        # página (edite só URL_EXEC e, se quiser, PARAMETROS_PADRAO)
├── manifest.json     # nome, cores e ícones do app
├── sw.js             # service worker mínimo (habilita "Instalar app" no Android)
└── icons/
    ├── icon-192.png, icon-512.png     # ícones do app
    ├── icon-maskable-512.png          # ícone adaptável do Android
    ├── apple-touch-icon.png           # ícone do iPhone/iPad (180x180)
    ├── favicon.ico, favicon-32.png, favicon-48.png, icone.svg   # ícone da aba do navegador
```

## 1. Configurar o endereço do app

1. No Apps Script: **Implantar > Gerenciar implantações** e copie a **URL do app da Web** (termina em `/exec`).
2. Abra o `index.html`, localize `var URL_EXEC = '...'` e cole a URL entre as aspas.
3. (Opcional) Ajuste `PARAMETROS_PADRAO` (o que abre ao tocar no ícone):

| Valor | Abre |
|---|---|
| `'?page=visualizar&zona=ambas'` | visitante, as duas zonas **(padrão)** |
| `'?page=visualizar'` | visitante, só Zona Urbana |
| `'?page=visualizar&zona=rural'` | visitante, só Zona Rural |
| `''` | tela de login do Master |

## 2. Publicar no GitHub Pages

1. Crie um repositório **público** no GitHub (por exemplo `calendario-escolar-app`).
2. Envie estes arquivos para a **raiz** do repositório (**Add file > Upload files**, mantendo a pasta `icons`).
3. Vá em **Settings > Pages**. Em *Build and deployment*, escolha **Deploy from a branch**, branch **main**, pasta **/ (root)**, e salve.
4. Aguarde 1 a 2 minutos. O endereço será:
   `https://SEU_USUARIO.github.io/calendario-escolar-app/`

## 3. Endereços para divulgar

| Endereço | Uso |
|---|---|
| `https://SEU_USUARIO.github.io/REPO/` | visitantes (PARAMETROS_PADRAO) |
| `https://SEU_USUARIO.github.io/REPO/?master` | Master (tela de login) |
| `https://SEU_USUARIO.github.io/REPO/?page=admin` | Painel Administrativo |
| `https://SEU_USUARIO.github.io/REPO/?page=visualizar&zona=rural` | visitante, Zona Rural |

> Dica: o QR Code impresso e o link de compartilhamento do sistema continuam apontando para o `/exec`.
> Se quiser que eles usem este endereço, cole-o em **Compartilhar Calendário > Endereço público**.

## 4. Adicionar à tela inicial

- **Android (Chrome):** abra o endereço > menu ⋮ > **Instalar app** (ou *Adicionar à tela inicial*).
- **iPhone/iPad (Safari):** abra o endereço > botão Compartilhar > **Adicionar à Tela de Início**.

## Checklist de teste (com o login real)

- [ ] A página abre e mostra o ícone/"Carregando…" e depois o calendário
- [ ] O link `?master` abre a tela de login e o **login funciona**
- [ ] Pintar dias, salvar e **Desfazer** funcionam dentro do app instalado
- [ ] O **Painel Admin** abre (`?page=admin`) e salva cores/logos
- [ ] **Imprimir** e **Baixar PDF** funcionam (podem abrir em nova aba)
- [ ] O ícone aparece na tela inicial do Android e do iPhone

## Observações

- Requer a implantação do Apps Script com **Executar como: Eu** e **Quem pode acessar: Qualquer pessoa**.
- O Apps Script precisa permitir ser exibido dentro de outra página; o seu `Code.gs` já faz isso (`XFrameOptionsMode.ALLOWALL`).
- Atualizou o `Code.gs`? Crie uma **nova versão** da implantação (a URL `/exec` não muda) e esta página já usa a nova.
- Se o app não carregar dentro da página, o botão **Abrir direto no navegador** aparece após alguns segundos.
