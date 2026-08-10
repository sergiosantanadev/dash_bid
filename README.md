# Dashboard Operacional - BID

Dashboard estático para monitoramento de produção assistencial, metas CNV/BID, KPIs e gráficos.

## Stack
- Vite
- Tailwind CSS
- Chart.js
- PapaParse
- SheetJS/XLSX
- JavaScript ES Modules

## Requisitos
- Node.js 20.19+
- npm 10+

## Instalação
```bash
npm install
npm run dev
```

Abra a URL informada pelo Vite.

## Build de produção
```bash
npm run build
npm run preview
```

O resultado fica em `dist/`.

## CSV de produção
Colunas esperadas:
- `UNIDADE`
- `ESPECIALIDADE`
- `COMPETENCIA` ou `MES`
- `CNV` (opcional: usa UNIDADE como fallback)
- `BID` ou `CATEGORIA`
- `SEMANA 1` até `SEMANA 5`
- `TOTAL` (opcional: se ausente/zero, é calculado pela soma das semanas)

## CSV de metas
Colunas esperadas:
- `CNV` ou `UNIDADE`
- `BID` ou `CATEGORIA`
- `META` ou `METAS` ou `VALOR META`

O cruzamento é feito pela combinação `CNV`/`UNIDADE` + `BID`/`CATEGORIA`, sem distinguir maiúsculas, acentos, espaços duplicados ou traços equivalentes. Uma mesma meta é aplicada uma única vez mesmo que a produção tenha várias linhas para a mesma combinação. Linhas repetidas no arquivo de metas só são aceitas quando possuem exatamente o mesmo valor; valores conflitantes são sinalizados para evitar totais incorretos.

## Deploy

### Vercel
Importe o repositório. A Vercel detecta Vite automaticamente.
- Build Command: `npm run build`
- Output Directory: `dist`

### Netlify
O arquivo `netlify.toml` já configura:
- Build: `npm run build`
- Publish: `dist`

### GitHub Pages
O workflow em `.github/workflows/deploy.yml` faz o build e publica automaticamente no GitHub Pages após `push` na branch `main`.

No GitHub:
1. Settings → Pages
2. Source: GitHub Actions
3. Faça push para `main`.

## Segurança e limites
Este projeto é 100% client-side. Os CSVs são processados no navegador e não são enviados para um backend por este código. Isso é adequado para dados que possam permanecer localmente no navegador.

Se os dados de produção contiverem informações pessoais ou dados sensíveis de pacientes, não publique os CSVs no repositório e valide as regras de segurança, LGPD e governança da organização antes do uso.

## Melhorias implementadas
- Remoção de dependências via CDN em produção.
- Tratamento de erros de leitura/estrutura do CSV.
- Compatibilidade com acentuação e nomes de colunas.
- Listeners registrados uma única vez.
- Filtros dependentes mais consistentes.
- Ordenação cronológica dos meses.
- Média semanal calculada por semana ativa e competência.
- Exportação Excel com colunas de negócio.
- Arquitetura Vite pronta para GitHub Pages, Vercel e Netlify.
