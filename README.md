# Dashboard Capacidade de Empenho — Atas BCMS

Painel web estático da **capacidade de empenho** (Qtd. Saldo × Valor Unitário
das atas de registro de preços) da UASG 160329 (BCMS), gerado a partir do
consolidado do **Robô Extrator de Pregões** e publicado no **GitHub Pages** com
atualização diária via **GitHub Actions** — mesmo padrão do
[dashboard-credito-bcms](https://github.com/DeCampos603/dashboard-credito-bcms).

## Como funciona

1. O robô extrator gera `Consolidado_Pregoes.xlsx` (nome fixo, sobrescrito no
   lugar) em `RoboExtratorPregoes_V2/Consultas realizadas/`, que o Google Drive
   sincroniza. Como o arquivo é sobrescrito (não recriado), **o ID/link no
   Drive nunca muda**.
2. `gerar_dashboard.py` baixa esse xlsx pelo link público, filtra as linhas da
   UASG alvo, calcula a capacidade por status da ata (vigente / ≤30 dias /
   vencida) e gera `site/index.html` autocontido (tema claro/escuro, busca,
   ordenação, drill por categoria/pregão, alerta de vencimentos, histórico).
3. O workflow roda todo dia às 08h30 (BRT), commita o histórico e publica no
   Pages.

## Aba "Prestação de Contas SAG" — Adesão / Carona

Para cada pregão em que a OM aderiu à ata de outra UASG, a tabela separa o
pregão inteiro dos itens aderidos:

| Coluna | Cálculo |
|---|---|
| Itens aderidos | itens aderidos pela OM "de" itens do pregão |
| Homologado do pregão | `valorTotalHomologado` da compra no PNCP (achada pelo `numeroControlePncpCompra` das atas); sem ele, a soma do `valorTotal` das atas (`1_consultarARP`, de 1º/jan do ano do pregão a 31/dez de dois anos depois); sem os dois, o valor do PNCP em `data/pncp_cache.json`. Se atas e PNCP divergirem mais de 1%, a célula ganha o selo "≠ atas" |
| Homologado itens aderidos | Qtd Homologada (registrada na ata) × Val. Unitário, só dos itens aderidos |
| Valor limite da adesão | 50% da Qtd Homologada de cada item, arredondado para baixo, × Val. Unitário — limite por órgão não participante (Lei 14.133/2021, art. 86, § 4º; Dec. 11.462/2023, art. 32, I) |
| Valor solicitado | Qtd. Autorizada da OM × Val. Unitário (valor lançado no SAG) |
| Disponível p/ empenho | Qtd. Saldo × Val. Unitário, só de ata vigente |
| Disponível p/ mais adesão | (limite de 50% − Qtd. Autorizada) × Val. Unitário, item a item, nunca negativo |

No detalhe do pregão, o item cujo limite de 50% já foi todo solicitado ganha a
marca "Sem capacidade de adesão": o que resta nele serve só para empenho do já
solicitado.

A consulta à API roda na atualização diária (até 8 min, 4 em paralelo) e grava
`data/arp_homologado.json`; se a API falhar, vale o último valor obtido.
`ARP_HOMOLOGADO=0` desliga a consulta (teste local sem rede).

Item que o consolidado repete sob duas gerenciadoras (mesmo `Link_Item`) é
somado uma vez só (no pregão cujo homologado comporta o item; se nenhum, no
primeiro), e as duas linhas ganham o selo "⚠ repetido".

**Saldo p/ empenho zerado (linha vermelha):** a linha fica destacada em vermelho
quando toda a cota aderida pela OM já foi empenhada (`Qtd. Saldo = 0` em todos os
itens aderidos, com cota solicitada maior que zero).

**Limite 50% aderido (selo âmbar, sem pintar a linha de vermelho):** indica que
em todos os itens aderidos do pregão a `Qtd. Autorizada` já atingiu 50% da
`Qtd Homologada` — o limite por órgão para nova adesão (Dec. 11.462/2023,
art. 32, I), independentemente de ainda haver saldo livre para empenho. Não
considera as adesões de outros órgãos (teto do dobro).

## Publicar (uma vez)

1. **Compartilhar o consolidado:** no Drive, ache `Consolidado_Pregoes.xlsx`
   → Compartilhar → "Qualquer pessoa com o link". Copie o link e extraia o ID
   (o trecho entre `/d/` e `/view`).
2. **Criar o repositório** (ex.: `dashboard-pregoes-bcms`) e enviar esta pasta:
   ```
   cd Dashboard-Pregoes-BCMS
   git init -b main
   git add . && git commit -m "Dashboard capacidade de empenho v1"
   git remote add origin https://github.com/DeCampos603/dashboard-pregoes-bcms.git
   git push -u origin main
   ```
3. **Configurar o repo no GitHub:**
   - Settings → Secrets and variables → Actions → New secret:
     `DRIVE_FILE_ID` = o ID copiado no passo 1.
   - Settings → Pages → Source: **GitHub Actions**.
4. **Primeira publicação:** Actions → "Atualizar Dashboard Pregões" →
   Run workflow. Depois disso roda sozinho todo dia.

## Testar local

```bat
set SOURCE_XLSX=..\RoboExtratorPregoes_V2\Consultas realizadas\Consolidado_Pregoes.xlsx
py -3 gerar_dashboard.py
```
Abra `site/index.html` no navegador.

## Avisos

- ⚠️ O Pages é **público**: o painel (valores de saldo por item) e o
  `data/history.json` ficam visíveis para quem tiver o link.
- ⚠️ Push **não** dispara deploy (o workflow roda por cron/manual) — para ver
  mudanças na hora, use Actions → Run workflow.
- 🐛 Se o git quebrar com `bad object refs/desktop.ini` (Google Drive injeta
  `desktop.ini` no `.git`): `Get-ChildItem .git -Recurse -Force -Filter
  desktop.ini | Remove-Item -Force` — ou mova o repo para fora da pasta
  sincronizada.
- `UASG_ALVO` (variável de ambiente) muda a unidade alvo sem editar o código.

## Autoria e direitos

Desenvolvido por **3º Sgt De Campos**, Aux SALC do Batalhão Central de Manutenção e Suprimento (BCMS).

Todos os direitos reservados. Sistema de uso interno da administração militar: ter acesso ao código não autoriza seu uso, cópia ou distribuição. Veja [LICENSE](LICENSE).
