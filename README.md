# Dashboard Soja 25/26 — Gestão de Qualidade

Dashboard de análise de sementes (soja verão 25/26 + inverno 26/26), servido
como página estática. **Os dados da safra não vivem neste repositório**:
eles ficam no Firestore, atrás do login do Firebase, e o `index.html` só
os carrega depois que o usuário entra.

## Login unificado

O login é o mesmo do portal SEEDMAX (`app.seedmax.com.br`):

- Firebase Auth com **e-mail e senha** (projeto `seedmax-4c755`, mesma
  config do `portal-home.html` do repo `seedmax-qualidade`).
- Depois do login, o app verifica `users/{uid}`: precisa de `active == true`
  e de um perfil autorizado — `ADMIN`, `QUALIDADE`, `VISUALIZACAO` ou
  `OPERADOR`.
- Quem não tem acesso vê a mensagem e **não vê nenhum dado**: sem login,
  o HTML não contém lotes, empresas nem pesos.
- Não há mais senha fixa no código (nem na tela principal, nem em
  Diagnóstico/Mapa — essas abas abrem direto para quem já entrou).

> Atenção: `OPERADOR` lê os dados pelas regras do Firestore, mas o portal
> (`portal-home.html`) hoje não lista `OPERADOR` no mapa de permissões —
> ou seja, um `OPERADOR` entra aqui, mas o portal pode barrá-lo antes.
> Se a intenção for dar acesso pelo portal também, é preciso incluir
> `OPERADOR` no `permissoes` do portal.

## Onde vivem os dados — coleção `qualidade/` (não há coleção própria)

Os dados são os **mesmos** da Gestão de Qualidade, na coleção **`qualidade/`**
do projeto `seedmax-4c755`. Não existe coleção `dashboard_soja` — a versão
anterior desta unificação criou uma, e ela foi removida justamente porque
duplicava os dados.

Formato (o mesmo da Qualidade, ver `seedmax-qualidade/index.html`):

- Cada conjunto é dividido em partes: docs `{nome}__{i}` com
  `{nome, parte, hash, json}`.
- Doc `_meta` com o índice `{datasets: {nome: {partes, hash}}}` e o
  carimbo `atualizadoEm` / `verificadoEm` ("dd/mm/aaaa hh:mm").
- O `index.html` lê `collection('qualidade').get()` e remonta tudo com
  `smMontarDados()` — a mesma função da Gestão de Qualidade, copiada.

Os 17 conjuntos que este dashboard usa estão todos em `qualidade/`:

| Conjunto | Origem |
|---|---|
| `LOTS`, `SUMMARY`, `SUMMARY_PREV`, `PMS_CV` | Lotes e resumo por cultivar |
| `LOTES_COMPRADOS`, `NOSSO_PLANTIO`, `BENEF` | Comprados, plantio próprio, beneficiamento |
| `LOTS_INVERNO`, `LOTS_COMPRADOS_INVERNO`, `NOSSO_PLANTIO_INVERNO`, `CV_META_INVERNO`, `BENEF_INVERNO` | Safra de inverno |
| `HISTORICO_APROVACAO`, `MUDANCAS_RECENTES`, `DIAG_DATA` | Histórico, mudanças de ranking, diagnóstico |
| `TZ_DATA`, `CAMPOS_SIGEF` | TZ por lote e mapa de campos (estáticos) |
| `CV_META`, `CV_UBS` | Catálogo de cultivares e UBS por cultivar |

Regras em `seedmax-qualidade/firestore.rules` (bloco `qualidade/`):
leitura para `ADMIN` / `QUALIDADE` / `VISUALIZACAO` / `OPERADOR`,
**escrita bloqueada no navegador** — só o robô (Admin SDK) grava.

## Quem mantém os dados — o robô de seedmax-qualidade

`seedmax-qualidade/scripts/atualizar.py` + workflow `atualizar-dados.yml`,
a cada 15 min, a partir das planilhas do Google Drive. A migração inicial
foi `seedmax-qualidade/scripts/migrar_do_html.py` + workflow
`migracao-inicial.yml`.

**O robô deste repo está APOSENTADO**: `scripts/atualizar.py` e o workflow
`.github/workflows/atualizar-dashboard.yml` não rodam mais (o workflow só
tem `workflow_dispatch` e o job só avisa que está aposentado; o `main()` do
script retorna sem fazer nada). Os arquivos foram preservados para rollback
— ver o plano de aposentadoria em `seedmax-qualidade/docs/IMPLANTACAO.md`,
Etapa 6. Não é preciso criar secret de conta de serviço neste repo.

## O JSON local (`data/dashboard-soja-2526.json`)

`scripts/migrar_dados_para_json.py` extrai os conjuntos do `index.html`
antigo e gera o JSON. Ele serve **só como artefato de conferência**
(comparar com o que está no banco) — **não é commitado** (`data/` está no
`.gitignore`) e **não é enviado a lugar nenhum**: a opção `--upload` foi
desativada na unificação, porque ela subia os dados para uma coleção
própria e duplicava a fonte da verdade.

## Rodar localmente

```bash
python -m http.server 8000         # serve o index.html para testar a tela de login
```

O login real no Firebase e a leitura do Firestore só funcionam com as
regras publicadas (ver "O que falta" abaixo). Os dados já estão em
`qualidade/`, mantidos pelo robô de seedmax-qualidade — não há upload
a fazer neste repo.

## Scripts de migração (já aplicados, guardados como registro)

- `scripts/migrar_dados_para_json.py` — extrai os dados do `index.html`
  antigo e gera o JSON de conferência (`--upload` desativado).
- `scripts/aplicar_login_unificado.py` — aplicou a troca de login e a
  remoção dos dados no `index.html` (não rodar de novo: os padrões que
  ele procura já não existem no arquivo novo).
- `scripts/reescrever-atualizar.py` — reescreveu o `atualizar.py`
  (idem: já aplicado).

## O que falta (passos manuais, fora do código)

1. **Commit + push da branch `unificar-login-dashboard`** nos 3 repos e
   abrir o PR para revisão (nada foi publicado até aqui).
2. **Publicar as regras** — `firebase deploy --only firestore:rules`
   no projeto `seedmax-4c755` (o CI do `seedmax-qualidade` hoje só
   publica hosting). Não há mais bloco de coleção nova para publicar:
   a leitura usa o bloco `qualidade/` que já existe.
3. **Testar com login real** — entrar no dashboard com um usuário
   `users/{uid}` ativo e conferir que as tabelas carregam a partir de
   `qualidade/`.
