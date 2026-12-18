# Painel de Assiduidade e Absenteísmo — SECLIEN

Pasta Excel que apura o **Bônus Assiduidade (R$ 150)** e os indicadores de absenteísmo e
assiduidade da equipe a partir da importação dos espelhos de ponto. Todo o cálculo é feito
por fórmulas, sem macro: a cada mês basta colar a importação na aba `Base`.

## Gerar a pasta

```bash
python gerar_painel.py "<arquivo de importação>.xlsx" saida/Painel_Assiduidade_SECLIEN.xlsx
```

O script lê as abas `Importação MM AA` (layout de 10 colunas: Nome da Origem … HE totais) e a
aba `Cadastro` do arquivo de importação. Quem tem espelho mas não está no Cadastro entra com
o nome da aba `Bonus` e a função "A INFORMAR". A pasta gerada fica em `saida/`, que não é
versionada porque contém dados reais.

## Abas

| Aba | Função |
|---|---|
| Leia-me | Rotina mensal, critérios, fórmulas dos indicadores e legenda |
| Painel | Seletor de competência (C4), KPIs com variação vs. mês anterior, evolução mensal, ranking e gráficos |
| Apuração | Status APTO / NÃO APTO por colaborador na competência escolhida, com o motivo |
| Parâmetros | Tolerância, limites dos 7 critérios, valor do bônus, regra de ajuste coletivo e listas |
| Cadastro / Medidas | Entradas manuais (colaboradores e medidas disciplinares) |
| Base | Importação colada (A:J) e cálculo por dia (K:AR) |
| Cálculo | Motor: competência × colaborador (12 × 30) |

## Regras decididas (planejamento de 18/12/2026)

- A fonte oficial é a importação do Excel (versão mais recente do espelho). O PDF serve para auditoria.
- **Dia útil**: dia com horário previsto. Férias, folga, feriado e abono ficam fora.
- **Falta**: FALTA ou ATESTADO em dia útil (critério 01: "com ou sem justificativa").
- **Atraso**: 1ª batida depois da entrada prevista + tolerância de 10 min, a mesma do sistema de ponto. Foi decidida em 18/12/2026, depois de testar 5 min, que divergia do espelho.
- **Saída antecipada**: última batida antes da saída prevista − tolerância **e** saldo do dia negativo.
- **Justificada**: coluna Justificativa com termo aceito, ou marcação (AB)/(AT) no dia.
- **Ajuste**: dia com (A). O ajuste coletivo (≥ 50% de quem bateu ponto no dia e ≥ 3 pessoas) não conta.
- Os limites são independentes: estourar qualquer um deixa a pessoa NÃO APTA.
- **Absenteísmo %** = horas perdidas ÷ horas previstas.
- **Assiduidade %** = dias sem ocorrência ÷ dias úteis.

## Skills usadas (CLAUDE.md)

| Etapa | Skill | Uso aqui |
|---|---|---|
| Planejamento | grilling | 10 perguntas de regra respondidas antes de construir |
| Pesquisa | find-skills | A skill oficial `xlsx` já estava instalada; não houve busca externa |
| Código | ponytail | Um script e uma pasta só com fórmulas, sem macro nem dependências novas |
| Visual | visual-web-seclien | **Não aplicada como skill**: a entrega é Excel, não HTML. Só as cores da marca foram reaproveitadas |
| Gráficos/KPIs | dataviz | Paleta validada (slots 1–3), um eixo por gráfico, legenda na série empilhada |
| Arquivos | xlsx | Geração com openpyxl e recálculo/validação com LibreOffice (0 erros) |

## Limitações conhecidas

- A Base comporta 4.000 linhas (cerca de 12 meses para 11 pessoas). Para mais, aumente `BASE_ROWS` e gere de novo.
- O layout da `Importação 08` (17 colunas) é diferente e não é lido.
- Medida disciplinar não consta no espelho: o lançamento na aba Medidas é manual.
