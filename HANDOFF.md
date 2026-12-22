# Painel Operação Postal Gow – estado salvo em 07/12/2026 (layout aprovado em 02/12; ajustes aprovados em 03/12 e 07/12)

Arquivos desta pasta do Projeto (`dashboard/`): dashboard.html (= index.html publicado), lib/pptxgen.bundle.js (não salvo no Projeto; PptxGenJS 3.12.0), atualizar.py, config.json, README.md, requirements.txt, dados/dados.js (só a última atualização: base 03/12, 25.463 OS).
Para remontar localmente: salvar os arquivos na mesma estrutura (dados/dados.js dentro de dados/; criar a pasta entrada/).
Prévia publicada (privada): artefato "Painel Operação Postal Gow" na conta do usuário.

## Decisões aprovadas pelo usuário
- 01/12: sem corte D-1; mostrar sempre dia e horário da última atualização.
- 01/12: rodar com Python na máquina do usuário (VS Code); depois subir no GitHub da empresa (acesso pendente). Bases .xlsx fora do Git; só agregados.
- 01/12: cores do modelo da apresentação: Recebidas #E3E3E3, Expedição #F2B300, Em trânsito #1F6FD6, Entregues fora #B8B8B8 / dentro #4A4A4A, Baixa de OS #2E9E48, Insucessos #DA291C, aging em degradê azul. Logos/modelos da empresa: usuário vai fornecer.
- 01/12: itens Todos / TV Box / Chip / Controle remoto (Chip e Controle virão nos novos analíticos; hoje item = coluna "Família do painel", "Box" → TV Box).
- 02/12 (ajustes de layout, aprovados):
  - Nome: "Painel Operação Postal Gow"; subtítulo "Acompanhamento da jornada do pedido" (sem LOG-076).
  - Sem seletor "Versão da base"; o painel guarda e mostra só a última atualização (atualizar.py substitui a anterior; trava contra base mais antiga, --forcar para substituir).
  - Ordem: filtros → Jornada do pedido (6 cards + barras) → Evolução entre períodos (4 cards + gráficos comparativos) → Resumo por etapa → Nivelamento diário (cards antes do gráfico) → OS em trânsito fora do prazo → Qualidade dos dados (recolhido).
  - Removidos: numeração dos títulos; memória de cálculo da Baixa de OS; faixa amarela "Base: …"; texto de fonte/regras do rodapé; variação (▲/▼ p.p.) e fórmula dentro dos cards de evolução.
  - Visual sem quadros: fundo branco contínuo, seções separadas por linha fina; cards sem barra lateral (bolinha colorida no nome).
- 03/12 (base "Painel Postal 03-12 somente analitico.xlsx", só abas Analítico e Listas):
  - Coluna de expedição aceita "Data expedida" ou "Data expedição".
  - Baixa de OS = "Data ativação" (coluna W) preenchida. Improdutivas/pendentes: coluna ajustada pela lista da Claro se preenchida (veio vazia em 03/12), senão "Ativação.1"; não elegíveis também por "Elegibilidade para ativação".
  - "Chip e controle remoto" conta como Chip até a base separar; "Outros serviços" (6 OS) só em "Todos".
  - Horário: aba Lista Claro → nome do arquivo (DD-MM e HHhMM, usuária vai incluir) → horário do computador.
  - Totais 03/12: 25.463 OS; recebidas 25.393; cancelados 70; expedidas 24.248; entregues 16.915; baixa 13.530; improdutivas 2.440; pendentes 161; insucessos 2.107; trânsito fora MR 3.360.
- 07/12 (aprovado): cards da Jornada = Entraram, Expedidas, Em trânsito, Entregues, Baixa de OS, Insucessos na entrega (saíram improdutivas, não elegíveis e cancelados); nivelamento sem cards; filtro "Cont. Remoto"; botão D-1 (corte = OS com entrada até o dia anterior à data da atualização, vale para o painel inteiro e para o PPT; aging contado até D-1); botão "Baixar PowerPoint" no lugar da legenda "Total = soma…", gera 3 slides no modelo da apresentação com os filtros ativos (lib/pptxgen.bundle.js, com fallback cdnjs/jsdelivr); Baixa de OS (%) = baixa ÷ entregues em todo o painel e no PPT.
- Hospedagem: Cloudflare Workers (static assets) conectado ao GitHub "msseguessi/Painel-Opera-o-Postal-Gow"; wrangler.jsonc + .assetsignore na raiz; arquivo publicado = index.html (dashboard.html é cópia local); proteção Cloudflare Access (One-time PIN, domínio @claro.com.br).
- Sempre mostrar prévia antes de gerar.

## Pendências
- Rodar o atualizar.py novo (03/12) na máquina do usuário e conferir os totais com a aba Painel.
- Confirmar se prazo MR e Baixa de OS valem para Chip (hoje Chip aparece com baixa 0).
- Datas do período C (padrão em config.json).
- Separar Chip e Controle remoto na base (hoje vêm juntos em "Família do painel").
- Histórico: usuário vai enviar analíticos antigos.
- Logos/modelo visual da empresa.
- Acesso ao GitHub; validação Segurança/LGPD.

## Regras de cálculo (iguais à apresentação)
Recebidas = não canceladas; OS sem data de expedição contam como expedidas; trânsito fora pelo prazo MR; Insucessos (indicador) = insucessos ÷ entregues; jornada em % das expedidas; Baixa de OS (%) = baixa ÷ entregues (07/12); prazo médio = média do prazo de entrega (du); aging = dias úteis seg–sex sem feriados da entrada até a data da atualização; Total = soma dos períodos.
