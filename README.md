# Painel Operação Postal Gow

Dashboard em HTML que lê os números agregados da base analítica do Painel Postal (Postal Gow).

## Estrutura
```
dashboard-dth/
├── index.html          ← o painel (abra no navegador; é o arquivo publicado)
├── lib/                ← gerador de PowerPoint (pptxgen.bundle.js)
├── atualizar.py        ← lê a base mais recente e gera os dados
├── config.json         ← períodos padrão e nomes dos itens
├── requirements.txt
├── entrada/            ← coloque aqui o .xlsx (não vai para o GitHub)
└── dados/              ← ultima.json e dados.js (só a última atualização)
```

## Instalação (uma vez)
No terminal do VS Code, dentro da pasta:
```
pip install -r requirements.txt
```

## Atualização (a cada nova base)
1. Copie o arquivo para `entrada/`.
2. No terminal:
   ```
   python atualizar.py
   ```
   Sem informar o arquivo, o script usa o .xlsx **mais recente** da pasta `entrada/` (também aceita `python atualizar.py "entrada/NOME.xlsx"`).
3. Abra (ou atualize com F5) o `index.html`. Para publicar, suba o `dados/dados.js` no GitHub.

- O painel guarda **só a última atualização**: cada execução substitui a anterior. O dia e o horário aparecem no topo ("Última atualização").
- Horário da atualização, nesta ordem: aba **Lista Claro** ("Painel atualizado em DD/MM/AAAA HHhMM"), se existir; senão o **nome do arquivo** com data e hora (ex.: `Painel Postal 03-12 13h50.xlsx`); senão o horário do computador (com aviso).
- Se a base for mais antiga que a já carregada, o script para sem alterar nada. Para substituir mesmo assim: `python atualizar.py entrada/ARQUIVO.xlsx --forcar`.
- Por padrão entram todas as OS da base (o dia corrente aparece como parcial). O botão **D-1** do painel tira as OS do dia da atualização.

## Ordem do painel
1. Filtros: Item (Todos, TV Box, Chip, Cont. Remoto), Períodos de comparação (até 3: A, B, C) e botão **D-1** (mostra só as OS que entraram até o dia anterior à atualização; vale para o painel todo e para o PowerPoint).
2. Jornada do pedido: botão **Baixar PowerPoint** + 6 cards (Entraram, Expedidas, Em trânsito, Entregues, Baixa de OS, Insucessos na entrega) + barras (consolidado e por período).
3. Evolução entre períodos: 4 cards (Insucessos na entrega, Entregue no prazo, Prazo médio, Baixa de OS) + gráficos comparativos.
4. Resumo por etapa (tabela).
5. Nivelamento diário: gráfico de barras (sem cards).
6. OS em trânsito fora do prazo (aging, prazo MR).
7. Qualidade dos dados (recolhido no rodapé).

## PowerPoint
O botão gera 3 slides com os filtros ativos (item, períodos, D-1), no modelo da apresentação: 1 Evolução do fluxo (cards, gráficos por período, tabela), 2 Jornada do pedido (cards e barras), 3 Entradas × concluídas por dia (nivelamento + aging fora do prazo). O gerador fica em `lib/pptxgen.bundle.js` (PptxGenJS 3.12.0); se o arquivo faltar, o painel tenta carregar da internet (cdnjs/jsdelivr).

## Filtros do dashboard
- **Item:** Todos, TV Box, Chip, Controle remoto. O item vem da coluna `Item` ou, se não existir, `Família do painel` do analítico. Os nomes são traduzidos em `config.json` → `itens` (ex.: `"Box": "TV Box"`). Enquanto a base não separar, "Chip e controle remoto" entra como **Chip** (decisão de 03/12). "Outros serviços" aparece só em "Todos os itens".
- **Períodos:** até 3 (A, B, C), pela data de entrada da OS. As datas podem ser alteradas na tela (ficam salvas no navegador) ou no padrão em `config.json` → `periodos` (`"fim": null` = até a última entrada). Depois de alterar o `config.json`, rode o `atualizar.py` de novo.

## Regras de cálculo
- Recebidas = OS não canceladas. Cancelados antes da expedição = OS com classificação "Cancelado".
- Coluna de expedição: aceita "Data expedida" ou "Data expedição".
- OS sem data de expedição contam como expedidas (decisão de 30/11).
- Em trânsito fora do prazo = critério **MR** (coluna "Em transito no prazo ?" = Fora).
- Insucessos (indicador de evolução) = insucessos ÷ entregues. Na jornada do pedido, % sobre as expedidas.
- Entregue no prazo = entregues dentro do prazo objetivo ÷ entregues.
- Prazo médio = média da coluna "Prazo de entrega (dias úteis da chegada à entrega)" das entregues.
- Baixa de OS = OS com **"Data ativação"** preenchida (coluna W; decisão de 03/12). Improdutivas e pendentes vêm da coluna "Ativação ajustada pela lista da Claro" quando preenchida; se vazia, da coluna "Ativação.1". Não elegíveis também pela coluna "Elegibilidade para ativação". Indicador Baixa de OS (%) = **baixa ÷ entregues** (mesma regra da apresentação; decisão de 07/12).
- Aging fora do prazo = dias úteis (seg–sex, sem feriados) da data de entrada até a data da atualização.
- Total = soma dos períodos selecionados.

## GitHub
Suba a pasta inteira, **exceto** as bases `.xlsx` (já bloqueadas pelo `.gitignore`). Só os números agregados em `dados/` vão para o repositório. Confirme com Segurança da Informação/LGPD antes do primeiro envio.
Para publicar como página: em *Settings → Pages*, escolha a branch principal e a pasta raiz (se o GitHub Pages estiver habilitado e restrito à empresa).
