# Conferência de Gabaritos — Web Service (Multi-Matéria)

Versão web do seu app desktop original, evoluída para automatizar a
comparação de arquivos com **múltiplas abas** (uma por matéria), como o
seu MANUAL_6_EDIÇÃO_2026.

## Como funciona

1. Você sobe o **MANUAL** (multi-aba, ex.: "MATEMÁTICA- CONTROLE",
   "NATUREZA - CONTROLE"...) e a **Planilha de Conferência** (mesma
   estrutura, uma aba por matéria)
2. O backend lê TODAS as abas de cada arquivo, mantendo só as que têm
   colunas de ID + Gabarito detectáveis (ignora abas de progresso/gestão,
   como "CONTROLE" ou "DETALHAMENTO CADERNOS")
3. Casa cada matéria pelo **nome da aba** (normalizado — acentos/espaços
   não importam)
4. Roda a mesma lógica de comparação do app original (`comparador.py`,
   sem alterações) para cada par de matérias
5. Retorna o resultado agregado + relatório `.xlsx` com aba "Matéria" e
   detalhamento por matéria na aba "Resumo"

## Estrutura

```
verificador-gabaritos/
├── backend/
│   ├── main.py                   # API: POST /verificar, GET /baixar, GET /health
│   ├── models.py
│   ├── core/
│   │   ├── config.py              # constantes (ajustado: removidos "questao"/"numero"
│   │   │                             genéricos da lista de nomes aceitos p/ coluna ID —
│   │   │                             colidiam com colunas de texto em planilhas ricas)
│   │   ├── utils.py                # idêntico ao original
│   │   ├── comparador.py           # idêntico ao original
│   │   ├── excel.py                # + método ler_todas_as_materias() (novo)
│   │   ├── multi_materia.py        # NOVO: casa matérias entre os 2 arquivos
│   │   └── relatorio_multi.py      # NOVO: gera relatório consolidado multi-matéria
│   └── requirements.txt
├── frontend/                      # dois uploads + tabela com coluna Matéria
├── Dockerfile
└── render.yaml
```

## ⚠️ Achado importante durante os testes

Testando com o seu `MANUAL_6_EDIÇÃO_2026`, as abas **ART - CONTROLE**,
**ED.FÍSICA- CONTROLE**, **ESP-CONTROLE** e **ING - CONTROLE** têm um
desalinhamento de colunas: a coluna "ID QUESTÃO" contém valores tipo
"C4" (que deveriam estar em "COMPETÊNCIA"), e vice-versa. Isso não é bug
da ferramenta — é uma inconsistência real no arquivo. Vale a pena
verificar manualmente essas 4 abas.

## Rodando localmente

```bash
cd backend
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
uvicorn main:app --reload
```

Acesse `http://localhost:8000`.

## Deploy no Render

Mesma coisa de antes — conecta o repo, o `render.yaml` configura tudo
automaticamente via Docker.

## Próximos passos sugeridos

- [ ] Verificar/corrigir o desalinhamento de colunas nas 4 abas citadas acima
- [ ] Testar com um par real de arquivos MANUAL + Conferência (não o mesmo
      arquivo comparado contra si mesmo, que foi só validação do mecanismo)
- [ ] Subir pro GitHub e fazer o deploy

## Atualização: suporte a dois formatos de "planilha de conferência"

O sistema agora detecta automaticamente o formato de cada arquivo:

1. **Multi-aba** (uma aba por matéria, ex.: o MANUAL) — `ler_todas_as_materias()`
2. **Aba única com coluna "Matéria"** (ex.: um relatório de inconsistências
   consolidado, com todas as matérias numa coluna) — `ler_por_coluna_materia()`

Quando o arquivo de aba única tem mais de uma coluna de gabarito (ex.:
"Gabarito Planilha" vs "Gabarito Arquivo"), o sistema prioriza a coluna
**"Gabarito Arquivo"** — a fonte extraída do arquivo original da questão —
sobre "Gabarito Planilha" ou um "Gabarito" genérico.

O casamento de matérias entre os dois arquivos agora é feito por
**palavra completa** (não substring), evitando colisões como
"ED.FÍSICA- CONTROLE" (Educação Física) casando incorretamente com
"FÍSICA" (Física/Química).

## Atualização: opção "restringir ao revisado"

Nova checkbox no frontend (e parâmetro `restringir_ao_revisado` na API):
quando marcada, questões do MANUAL cujo ID não aparece na planilha de
conferência são simplesmente ignoradas na comparação — não contam como
"ID não encontrado" nem entram no percentual de acerto.

Use isso quando a "conferência" é um recorte (ex.: só as questões que já
foram revisadas/sinalizadas por alguém), não o universo completo de
questões — assim o percentual de acerto reflete de fato a qualidade das
questões revisadas, em vez de ser inflado por questões que simplesmente
ainda não foram checadas.

## Atualização: ignorar questões com extração ambígua

Quando a planilha de conferência tem colunas de "Evidência"/"Observação"
(ex.: o relatório do Augusto), o sistema agora ignora automaticamente
questões cujo texto indique extração ambígua/conflitante do gabarito
(ex.: "sinais visuais conflitantes", "não apresenta uma única alternativa
confirmável") — nesses casos o valor extraído não é confiável o
suficiente pra ser tratado como referência, e a questão é excluída da
comparação (não conta nem como divergência nem como "não encontrada").

Esse comportamento é o padrão (`ignorar_ambiguos=True`) para a planilha
de conferência.

## Atualização: abas "Cópia de X" como fonte prioritária/corrigida

Descobrimos que o MANUAL tem abas duplicadas (ex.: "BIOLOGIA - CONTROLE"
e a mesma questão dentro de "Cópia de NATUREZA - CONTROLE"), e que
correções feitas em uma não são replicadas para a outra.

Agora, ao ler o MANUAL, qualquer aba cujo nome contenha "cópia" é tratada
como fonte prioritária: se ela tiver uma coluna "Matéria", seu conteúdo é
subdividido por matéria e SUBSTITUI as abas por-matéria equivalentes
(ex.: "Cópia de NATUREZA - CONTROLE" substitui "BIOLOGIA - CONTROLE",
"FÍSICA CONTROLE" e "QUÍMICA CONTROLE").

Isso reduziu divergências falsas de ~204 para 39 questões nos testes
reais — a maior parte do "excesso" de divergências era causada por
comparar contra abas desatualizadas.

## Atualização: seleção manual de matérias/abas

Novo endpoint `POST /materias`: recebe um arquivo e retorna a lista de
matérias que o programa reconheceu nele (funciona tanto pra multi-aba
quanto pra aba única com coluna Matéria).

No frontend, assim que você seleciona um arquivo, aparece a lista de
matérias detectadas com checkboxes — desmarcadas as que você não quer
incluir na comparação. Por padrão todas vêm marcadas (comportamento
igual a antes, comparar tudo).

Isso resolve o caso de enviar uma planilha "guarda-chuva" com várias
abas/matérias, mas querer conferir só uma parte específica.
