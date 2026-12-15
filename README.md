# 📅 Calendário Escolar Digital

Sistema em **Google Apps Script** (planilha + web app) para montar e publicar o calendário escolar, com dois calendários independentes: **Zona Urbana** e **Zona Rural**.

![Ícone](icone-180.png)

## Principais recursos

- Calendário anual com 12 meses, pintura de dias por arrastar, período (2 cliques) e desfazer (Ctrl+Z)
- Contagem automática de dias letivos e sábados letivos, com a meta da LDB (200 dias / 800h)
- Legendas com regras configuráveis (letivo, não letivo, neutro) e painel administrativo de cores, emojis e logos
- Bimestres, feriados nacionais, eventos escolares, datas comemorativas e sábados letivos
- Acesso **Master** (vários usuários, senha criptografada, sessão com expiração por inatividade) e **visitante** somente leitura
- Impressão em A4/A3, PDF publicado no Drive com QR Code, agenda `.ics` e exportação CSV
- Compartilhamento por link, e-mail, WhatsApp ou incorporação no Google Sites
- Modo manutenção, histórico de alterações e backup semanal da planilha

## Estrutura do repositório

```
├── Code.gs                   # servidor (Apps Script)
├── index.html                # calendário
├── admin.html                # painel administrativo
├── calendario.css.html       # estilos auxiliares
├── appsscript.json           # manifesto do projeto
├── icone.png                 # ícone 512x512
├── icone-180.png             # ícone 180x180
├── .clasp.json.example
├── .gitignore
└── README.md
```

## Instalação manual (sem ferramentas)

1. Crie uma **Planilha Google** e abra **Extensões > Apps Script**.
2. Cole o conteúdo de `Code.gs` no arquivo de código.
3. Crie dois arquivos HTML com os nomes exatos `index` e `admin` e cole o conteúdo de `index.html` e `admin.html`.
4. (Opcional) Crie `calendario.css` (HTML) com o conteúdo de `calendario.css.html`.
5. Recarregue a planilha: aparece o menu **Calendário Escolar**.
6. Use **Definir senha do Master** para criar o primeiro usuário.
7. **Implantar > Nova implantação > App da Web**: *Executar como* **Eu** e *Quem pode acessar* **Qualquer pessoa**.
8. No menu da planilha, rode **Verificar se o link é livre (sem login)**.

## Instalação com clasp

```bash
npm install -g @google/clasp
clasp login
cp .clasp.json.example .clasp.json   # edite o scriptId
clasp push
```

## Links do web app

| Link | Uso |
|---|---|
| `URL_DO_APP` | Master (pede senha) |
| `URL_DO_APP?page=visualizar` | Visitante, Zona Urbana |
| `URL_DO_APP?page=visualizar&zona=rural` | Visitante, Zona Rural |
| `URL_DO_APP?page=visualizar&zona=ambas` | Visitante escolhe a zona |
| `URL_DO_APP?page=admin` | Painel administrativo |

## Ícone da aba (favicon)

O `setFaviconUrl()` precisa de um **link direto** para a imagem. Hospede o `icone.png` (por exemplo, no Postimages ou pelo link *raw* deste repositório) e acrescente uma linha ao final do `doGet` em `Code.gs`:

```javascript
.setFaviconUrl('LINK_DIRETO_DO_ICONE.png')
```

Depois faça uma **nova versão da implantação** para o ícone aparecer.

## Segurança

- As senhas dos usuários Master ficam criptografadas (SHA-256 com salt) nas propriedades do script e **nunca** no repositório.
- Não publique o `.clasp.json` com o ID do seu projeto.
