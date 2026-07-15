# 📘 Guia de Instalação e Atualização — DeepSeekGIS Toolbox

Guia passo a passo para instalar e manter atualizado o toolbox **DeepSeek GIS** no ArcGIS Pro.

---

## ✅ Pré-requisitos

- **ArcGIS Pro 2.x ou 3.x** (Python 3). Não funciona no ArcMap.
- Conexão com a internet (a 1ª execução instala as bibliotecas Python automaticamente; as ferramentas SIMCAR/SEMA/INCRA consultam serviços online).
- (Opcional) Uma chave da **API DeepSeek**, apenas para as ferramentas de IA (Chat, Gerenciar Tabela, Selecionar por Atributo). As demais funcionam sem chave.

---

## 📥 Instalação (primeira vez)

### Passo 1 — Coloque os arquivos numa pasta fixa

Baixe/clone o projeto e deixe os **dois arquivos sempre juntos, na mesma pasta**:

```
DeepSeekGIS-Toolbox\
├── DeepSeekGIS.pyt        ← o toolbox em si
└── DeepSeekGIS_pro.py     ← a implementação (NÃO pode faltar)
```

> ⚠️ Escolha uma pasta **definitiva** (ex.: `C:\GIS\DeepSeekGIS-Toolbox`). Se mover depois, terá que readicionar o toolbox no ArcGIS Pro.

### Passo 2 — Adicione o toolbox no ArcGIS Pro

**Opção A (recomendada) — fixar no projeto:**
1. Abra o ArcGIS Pro.
2. No painel **Catálogo** (Catalog), clique com o botão direito em **Caixas de ferramentas** (Toolboxes) → **Adicionar caixa de ferramentas** (Add Toolbox).
3. Navegue até a pasta e selecione **`DeepSeekGIS.pyt`** → **OK**.

**Opção B — arrastar:** arraste o arquivo `DeepSeekGIS.pyt` para dentro do painel Catálogo de um projeto aberto.

### Passo 3 — Abra e use

Expanda **DeepSeek GIS** no Catálogo. As ferramentas aparecem agrupadas por categoria:

- `1 - Assistente IA`
- `2 - Geoprocessamento`
- `3 - Tabela e Geometria`
- `4 - Utilitários`
- `5 - Ambiental / Fundiário (MT)`

> Na **primeira execução**, o toolbox instala sozinho as bibliotecas necessárias (`openai`, `requests`, `openpyxl`, `python-docx`, etc.) no modo `--user`. Pode demorar alguns segundos; é normal.

### Passo 4 (opcional) — Configure a chave de IA

Só é necessário para as ferramentas de IA. Veja o [README](README.md#-configuração-da-chave-de-ia). Resumo:

1. Abra **1 - Assistente IA → Configurar chave DeepSeek (uma única vez)**.
2. Cole a chave e deixe **Testar a chave agora?** marcado.
3. Nas outras ferramentas, deixe o campo de chave vazio.

A chave é cifrada pelo Windows DPAPI e fica no perfil local do usuário. A
variável de ambiente `DEEPSEEK_API_KEY` continua disponível como alternativa.

---

## 🔄 Como ATUALIZAR para uma nova versão

> 🧠 **O ponto mais importante:** toda a lógica está em `DeepSeekGIS_pro.py`, que o ArcGIS Pro carrega como **módulo Python em memória**. Por isso, **só substituir os arquivos NÃO basta** — o ArcGIS Pro continua usando a versão antiga até você **reiniciá-lo**. Um simples "Atualizar/Refresh" no toolbox **não** recarrega o módulo.

### Método A — Substituição manual dos arquivos

1. **Feche o ArcGIS Pro** (importante — senão os arquivos podem ficar travados/cacheados).
2. Copie os novos `DeepSeekGIS.pyt` e `DeepSeekGIS_pro.py` por cima dos antigos, **na mesma pasta** de antes.
3. Abra o ArcGIS Pro de novo. Pronto — a nova versão está ativa.

### Método B — Via Git (se você clonou o repositório)

1. **Feche o ArcGIS Pro.**
2. Na pasta do repositório, rode:
   ```bash
   git pull
   ```
3. Reabra o ArcGIS Pro.

> Mantendo o caminho da pasta igual, **não precisa readicionar** o toolbox — ele já aponta para os mesmos arquivos.

### Atualizar SEM fechar o ArcGIS Pro (avançado)

Se não quiser reiniciar, dá para forçar o recarregamento do módulo pela **janela Python** do ArcGIS Pro:

```python
import importlib, DeepSeekGIS_pro
importlib.reload(DeepSeekGIS_pro)
```

Depois, no Catálogo, clique com o botão direito no toolbox **DeepSeek GIS → Atualizar (Refresh)**. Em caso de dúvida, **reiniciar é mais garantido**.

---

## 🔁 Resumo rápido

| Situação | O que fazer |
|---|---|
| Instalar | Pasta fixa → Catálogo → Add Toolbox → `DeepSeekGIS.pyt` |
| Atualizar | Fechar ArcGIS Pro → trocar os 2 arquivos (ou `git pull`) → reabrir |
| Mudou a pasta de lugar | Remover o toolbox do Catálogo e adicionar de novo |
| Mudou só o `.py` e nada muda | **Você não reiniciou o ArcGIS Pro** — reinicie |

---

## 🛠️ Solução de problemas

| Problema | Causa provável | Solução |
|---|---|---|
| As ferramentas não aparecem / erro ao carregar | Faltou o `DeepSeekGIS_pro.py` na mesma pasta | Garanta os **dois** arquivos juntos |
| Alterei o código e nada mudou | Módulo em cache | **Reinicie o ArcGIS Pro** (ou use `importlib.reload`) |
| Erro "No module named openai/requests/..." | 1ª instalação não concluiu | Rode a ferramenta de novo com internet, ou instale manual (veja abaixo) |
| Ferramentas de IA dizem "Nenhuma chave de API" | Chave não configurada | Execute **Configurar chave DeepSeek (uma única vez)** ou defina `DEEPSEEK_API_KEY` |
| SIMCAR/APF/INCRA falham | Serviço público fora do ar/instável | Tente mais tarde; são servidores da SEMA-MT/INCRA |
| Arquivo travado ao copiar a atualização | ArcGIS Pro aberto | Feche o ArcGIS Pro antes de substituir |

### Instalar as bibliotecas manualmente (se a auto-instalação falhar)

No menu Iniciar, abra o **Python Command Prompt** do ArcGIS Pro e rode:

```bash
pip install --user openai requests openpyxl python-docx pymupdf shapely pyproj pyshp
```

---

## 🌐 Serviços usados pelas ferramentas ambientais (MT)

Nenhuma instalação extra — apenas internet:
- **APF Rural / Recibo do CAR** — SIMCAR/SEMA-MT (`monitoramento.sema.mt.gov.br`)
- **Situação do CAR / camadas SIMCAR** — GeoServer/WFS SEMA-MT (`geo.sema.mt.gov.br`)
- **Certificações fundiárias** — Acervo Fundiário INCRA (`acervofundiario.incra.gov.br`)

---

Dúvidas sobre as ferramentas em si? Veja o **[README.md](README.md)**.
