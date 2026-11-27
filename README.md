# Monitor de Preços — Notebooks 8 GB VRAM no Brasil (Black Friday 2026)

🔗 **Painel ao vivo (atualizado automaticamente a cada 30 min via GitHub Actions):**  
https://hcondotta.github.io/monitor-notebooks-black-friday/

Monitor automatizado em Python + planilhas comparativas de notebooks com **8 GB de VRAM** (NVIDIA RTX 4060, 5050, 5060, 4070, 5070 e equivalentes AMD Radeon) vendidos no Brasil.

## O que o projeto faz

- **Coleta periódica (a cada 30 min)** em fontes públicas:
  - **Que Notebook Comprar** (API REST pública `/wp-json/wp/v2/notebooks` — preços, cupons, histórico de 120 dias, disponibilidade, lojas e layout de slots de RAM)
  - **Avell Oficial** (`/notebooks/gamer` e `/notebooks/ion`)
  - **BenchPromos** (`/notebooks`)
- **Classificação inteligente de ofertas (Score 0–100):**
  - Estima **TGP real da GPU (W)** para separar modelos Full Power (100–115 W+) de modelos capados (55–75 W)
  - Calcula **Preço Efetivo 16 GB+** (somando custo estimado de upgrade de DDR5 em modelos de 8 GB)
  - Identifica **notebooks com 16 GB de RAM e 1 slot livre** (`1x 16 GB + 1 vazio`) para upgrade fácil para 32 GB
  - Rastreia **menor preço da madrugada** e quedas entre execuções
- **Saídas atualizadas automaticamente:**
  - `RELATORIO_BLACK_FRIDAY.html` — painel visual interativo com ordenação por qualquer coluna, filtros de GPU, RAM/slots livres, Full Power (≥100 W), teto de preço e busca
  - `RELATORIO_BLACK_FRIDAY.md` — resumo em Markdown
  - `notebooks_8gb_vram_rtx_radeon_brasil_2026.xlsx` — planilha Excel com fórmulas dinâmicas e aba `Ofertas Ao Vivo (Monitor)`
  - `dados/historico_precos.json` e `dados/historico_precos.csv` — histórico das execuções

## Como usar

### 1. Instalar dependências
```bash
pip install -r requirements.txt
```

### 2. Executar coleta manual
```bash
python monitor_precos.py
```
Ou no Windows PowerShell (roda a coleta e abre o painel HTML):
```powershell
.\rodar_agora.ps1
```

### 3. Agendar execução automática a cada 30 minutos (Windows)
```powershell
.\gerenciar_agendamento.ps1 -Acao iniciar
.\gerenciar_agendamento.ps1 -Acao status
.\gerenciar_agendamento.ps1 -Acao parar
```

## Estrutura do repositório

- `monitor_precos.py` — coletor, motor de score, gerador de relatórios HTML/MD e atualizador da planilha Excel
- `RELATORIO_BLACK_FRIDAY.html` — dashboard interativo ordenável
- `RELATORIO_BLACK_FRIDAY.md` — relatório em Markdown
- `notebooks_8gb_vram_rtx_radeon_brasil_2026.xlsx` — planilha completa (NVIDIA RTX + AMD Radeon + aba ao vivo)
- `notebooks_rtx_4060_5050_5060_brasil_2026.xlsx` — primeira versão da planilha (RTX 4060/5050/5060)
- `dados/historico_precos.json` e `dados/historico_precos.csv` — histórico de preços coletados
- `rodar_agora.ps1` e `gerenciar_agendamento.ps1` — scripts auxiliares PowerShell
