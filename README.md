# DeepSeekGIS — Assistente de IA para ArcGIS Pro

Toolbox em Python (`.pyt`) para **ArcGIS Pro** que une, em um só lugar:

- 🤖 **Um agente de IA em português** (DeepSeek) que entende pedidos em linguagem natural e encadeia operações de geoprocessamento automaticamente.
- 🧰 **Ferramentas clássicas de vetor** (Clip, Buffer, Dissolve, Project, Intersect, Erase, Spatial Join, estatísticas, conversões KML/Excel, etc.) que rodam **sem custo de IA**.
- 🌳 **Automações ambientais e fundiárias para Mato Grosso**: consulta de APFs no SIMCAR/SEMA-MT, download de PDFs, contexto ambiental e fundiário (INCRA SIGEF/SNCI) em documentos Word.

> ⚠️ Compatível **apenas com ArcGIS Pro (Python 3)**. No ArcMap (Python 2.7) o toolbox carrega vazio, sem erros.

---

## 📑 Sumário

- [Instalação](#-instalação)
- [Configuração da chave de IA](#-configuração-da-chave-de-ia)
- [Dependências](#-dependências)
- [Ferramentas disponíveis](#-ferramentas-disponíveis)
- [Como usar o agente de IA](#-como-usar-o-agente-de-ia)
- [Automações para Mato Grosso](#-automações-para-mato-grosso-semaincra)
- [Estrutura do projeto](#-estrutura-do-projeto)
- [Aviso de segurança](#-aviso-de-segurança)
- [Licença](#-licença)

---

## 🚀 Instalação

1. Baixe ou clone este repositório:
   ```bash
   git clone https://github.com/<seu-usuario>/DeepSeekGIS-Toolbox.git
   ```
2. No **ArcGIS Pro**, abra o painel **Catálogo** (Catalog).
3. Clique com o botão direito em **Toolboxes → Add Toolbox** e selecione o arquivo **`DeepSeekGIS.pyt`**.
4. O toolbox **DeepSeek GIS** aparecerá com as ferramentas organizadas por categoria.

> 💡 Você também pode simplesmente arrastar o `DeepSeekGIS.pyt` para dentro de um projeto aberto no ArcGIS Pro.

As bibliotecas Python necessárias são instaladas **automaticamente** na primeira execução (modo `--user`, sem precisar de permissão de administrador).

> 📘 **Passo a passo detalhado de instalação, atualização e solução de problemas:** veja o **[GUIA_INSTALACAO.md](GUIA_INSTALACAO.md)**.
>
> ⚠️ **Para atualizar:** ao trocar por uma versão nova, **feche e reabra o ArcGIS Pro** — só substituir os arquivos não recarrega o código (o `DeepSeekGIS_pro.py` fica em cache na memória).

---

## 🔑 Configuração da chave de IA

As ferramentas da categoria **"4 - Utilitários"** e várias outras funcionam **sem nenhuma chave**. Apenas as ferramentas que usam a IA (Chat, Gerenciar Tabela, Selecionar por Atributo) precisam de uma chave da API DeepSeek.

Configure uma única vez:

1. Abra **1 - Assistente IA → Configurar chave DeepSeek (uma única vez)**.
2. Cole a chave e mantenha **Testar a chave agora?** marcado.
3. Depois disso, deixe o campo de chave vazio nas demais ferramentas. A toolbox
   recupera a chave automaticamente.

A entrada é mascarada na interface do ArcGIS Pro. Depois, a chave é cifrada pelo
**Windows DPAPI** para o usuário atual e salva fora do
repositório em `%LOCALAPPDATA%\DeepSeekGIS\config.json`. O valor em texto puro
não é gravado nesse arquivo e não é enviado ao GitHub.

Como alternativa administrada, `DEEPSEEK_API_KEY` no ambiente continua tendo
prioridade sobre a configuração local.

Variáveis de ambiente opcionais:

| Variável | Padrão | Descrição |
|---|---|---|
| `DEEPSEEK_API_KEY` | *(vazio)* | Sua chave da API |
| `DEEPSEEK_MODEL` | `deepseek-v4-flash` | Modelo a usar (`deepseek-v4-pro` também disponível) |
| `DEEPSEEK_BASE_URL` | `https://api.deepseek.com` | Endpoint da API |

> 🧪 **Testes:** veja o [TESTES.md](TESTES.md) — há uma suíte curta e uma integração completa com o Python do ArcGIS Pro.

---

## 📦 Dependências

Instaladas automaticamente, mas listadas em [`requirements.txt`](requirements.txt):

| Pacote | Uso |
|---|---|
| `openai` | Cliente da API DeepSeek (compatível com OpenAI) |
| `requests` | Consultas aos portais SEMA-MT e INCRA |
| `openpyxl` | Geração de planilhas Excel formatadas |
| `python-docx` | Geração de documentos Word |
| `pymupdf` | Leitura de recibos PDF do CAR |
| `shapely`, `pyproj`, `pyshp` | Geoprocessamento do contexto fundiário |

`arcpy` já vem com o ArcGIS Pro.

---

## 🧰 Ferramentas disponíveis

As ferramentas aparecem agrupadas por categoria no toolbox.

### 1 · Assistente IA
| Ferramenta | O que faz |
|---|---|
| 💬 **Chat com DeepSeek (agente GIS)** | Converse em português; a IA encadeia operações automaticamente |
| 🔐 **Configurar chave DeepSeek** | Salva e testa a chave uma vez, cifrada pelo Windows DPAPI |

### 2 · Geoprocessamento
| Ferramenta | O que faz |
|---|---|
| **Recortar Shape (Clip)** | Recorta uma camada pelo limite de outra |
| **Gerar Buffer** | Cria zona de influência a uma distância definida |
| **Dissolver Shape (Dissolve)** | Funde feições removendo divisas internas |
| **Reprojetar Shape (Project)** | Converte para outro sistema de coordenadas |
| **Intersectar Shapes (Intersect)** | Mantém apenas a área comum entre duas camadas |
| **Apagar Área (Erase)** | Remove a sobreposição, mantendo o restante |
| **Spatial Join (Junção Espacial)** | Transfere atributos por posição geográfica |
| **Selecionar por Atributo e Exportar** | Filtra por condição em português e exporta |

### 3 · Tabela e Geometria
| Ferramenta | O que faz |
|---|---|
| **Gerenciar Tabela de Atributos** | Adiciona/calcula/remove campos via linguagem natural |
| **Calcular Área e Perímetro** | Campos geodésicos: AREA_HA, AREA_KM2, PERIMETRO_M |

### 4 · Utilitários *(sem custo de IA)*
| Ferramenta | O que faz |
|---|---|
| **Reparar Geometria** | Corrige geometrias inválidas antes de sobreposições |
| **Selecionar por Localização e Exportar** | Seleciona por relação espacial (intersecta, distância...) |
| **Cruzamento de Áreas (Tabulate Intersection)** | Calcula ha e % de cada classe dentro de cada zona → Excel |
| **Estatísticas Resumidas** | Soma/média/mín/máx/contagem por categoria → Excel |
| **Exportar Tabela para Excel** | Exporta atributos para `.xlsx` |
| **Exportar para KML (Google Earth)** | Gera `.kmz` |
| **Importar KML/KMZ (Google Earth)** | Converte KML para feições do ArcGIS |

### 5 · Ambiental / Fundiário (MT)
| Ferramenta | O que faz |
|---|---|
| 🗺️ **Recortar SIMCAR Digital (por polígono)** | Recorta as camadas do SIMCAR (SEMA-MT) nos limites de um imóvel → shapefiles descompactados |
| 📋 **Consultar APF no SIMCAR** | Consulta APFs de CARs no portal SEMA-MT → Excel |
| 📥 **Baixar PDFs de APF** | Baixa os PDFs das APFs regulares |
| 📄 **Baixar Recibo do CAR (demonstrativo)** | Baixa o PDF do recibo/demonstrativo do CAR direto do SIMCAR, sem login |
| 📄 **Contexto Ambiental (Word)** | Relatório com situação SIMCAR, APFs e recibos do CAR |
| 📄 **Contexto Fundiário (Word)** | Relatório com certificações SIGEF/SNCI do INCRA |

#### 🗺️ Recortar SIMCAR Digital — detalhes

Porte fiel do fluxo do **site GeoForest-IA** (`backend/simcar-clip.ts`): selecione o **polígono do imóvel (ATP ou AIR)** e a **pasta de saída** — a ferramenta cria uma subpasta **`SIMCAR_Recorte_<data-hora>`** contendo as **28 camadas do Arquivo Modelo** (shapefiles descompactados com o esquema de atributos e a projeção oficiais) preenchidas com o recorte, além do relatório **`QUANTITATIVOS.xlsx`** (abas *Resumo* e *Camadas*, com área em ha e % do imóvel por camada).

**Parâmetros:**
- **Polígono do imóvel (ATP/AIR)** — shapefile/feição com o(s) limite(s) da propriedade.
- **Pasta de saída** — onde a subpasta `SIMCAR_Recorte_<data-hora>` é criada.
- **Nº de identificação da AIR** *(opcional)* — preenche o campo `IDENTIFIC` em todos os registros da AIR.
- **Recortar Tipologia Vegetal?** — **desmarcado por padrão**; só recorta a camada `TIPOLOGIA_VEGETAL` quando marcado.
- **Buffer de proximidade (m)** — padrão **500 m**.

**Regras de negócio (idênticas às do GeoForest-IA):**
- `AIR` e `ATP` recebem **um registro por lote** do imóvel (sem unir os lotes), com atributos zerados (`ID=1`; `IDENTIFIC` na AIR quando informado).
- **Rios** (`RIO_ATE_10` … `RIO_ACIMA_600`) são recortados contra o limite **expandido pelo buffer de 500 m**.
- **Reservatórios** e **lagoas** que tocam o buffer entram **inteiros** (sem corte na divisa).
- **Nascentes** são mantidas se estão dentro do imóvel **ou** dentro de um rio recortado.
- Demais camadas são recortadas **lote a lote**: feição que cruza a divisa de dois lotes gera **uma peça por lote**, todas no mesmo shapefile.
- Regras de atributo: `AVN` → `SITUACAO='P'`; `ARL` → `AVERBACAO='NA'`, `SITUACAO='P'`, `IDENTIFIC` sequencial; `RESERVATORIO_ARTIFICIAL` → `FAIXA_APP=30`.
- Camadas sem feições na área **permanecem como shapefiles vazios do modelo** (mesmo comportamento do pacote do GeoForest).

> Saída em **SIRGAS 2000 (EPSG:4674)**, esquema vindo de [`modelos/Arquivo Modelo.zip`](modelos). Não requer chave de API.

---

## 💬 Como usar o agente de IA

Abra **💬 Chat com DeepSeek** e descreva o que precisa. A IA escolhe e executa as operações (são **40 operações** disponíveis nos bastidores, incluindo o recorte do SIMCAR Digital e o download de recibos do CAR).

Exemplos de pedidos:

```
Recorte C:/dados/uso.shp com C:/dados/fazenda.shp e calcule a área em hectares
```
```
Faça um buffer de 50 m nos rios, depois veja quanto invade a fazenda
```
```
Repare a geometria de C:/dados/lotes.shp, dissolva por MUNICIPIO e exporte para Excel
```
```
Consulte as APFs do shape C:/dados/car.shp e salve o Excel na mesma pasta
```

**Continuar uma conversa:** copie o conteúdo do parâmetro de saída *histórico* e cole no campo *"Histórico da conversa"* na próxima execução.

> Quando você diz "mesma pasta" ou não informa o caminho de saída, o agente salva o resultado na pasta da camada de entrada.

---

## 🌳 Automações para Mato Grosso (SEMA/INCRA)

Estas ferramentas consultam serviços públicos:

- **Portal APF Rural – SEMA-MT:** `https://monitoramento.sema.mt.gov.br/apfruralconsulta/`
- **WFS SEMA-MT** (situação do CAR e proprietário): camada `Geoportal:MVW_REQUERIMENTO_ATP`
- **WFS Acervo Fundiário – INCRA:** SIGEF (`certificada_sigef_particular_mt`) e SNCI (`imoveiscertificados_privado_mt`)

Os shapefiles do CAR devem ter um destes campos de código: `cod_imovel`, `CAR_FEDERA`, `NUMEROESTA` ou `NUM_CAR`. Códigos também podem ser digitados diretamente (Federal `MT-0000000-...` ou Estadual `MT0000/0000`).

Glossário rápido: **CAR** (Cadastro Ambiental Rural), **APF** (Autorização Provisória de Funcionamento), **SIMCAR** (sistema do CAR de MT), **SIGEF/SNCI** (certificação fundiária INCRA), **RL** (Reserva Legal), **APP** (Área de Preservação Permanente).

---

## 📂 Estrutura do projeto

```
DeepSeekGIS-Toolbox/
├── DeepSeekGIS.pyt          # Wrapper do toolbox (carregado pelo ArcGIS Pro)
├── DeepSeekGIS_pro.py       # Implementação (ferramentas, agente e automações)
├── modelos/
│   └── Arquivo Modelo.zip   # Modelo SIMCAR (28 camadas, esquema/prj oficiais)
├── testes/
│   └── teste_api_deepseek.py# Suíte de testes (roda fora do ArcGIS Pro)
├── TESTES.md                # Suíte curta e integração completa com ArcGIS Pro
├── requirements.txt         # Dependências Python
├── README.md                # Esta documentação
├── LICENSE                  # Licença MIT
└── .gitignore
```

---

## 🔒 Aviso de segurança

- **Nunca** coloque sua `DEEPSEEK_API_KEY` no código nem em arquivos versionados. Use a configuração cifrada da toolbox ou a variável de ambiente.
- As consultas aos portais SEMA/INCRA usam HTTPS sem verificação de certificado (`verify=False`) por limitações dos servidores públicos — não envie dados sensíveis por esse caminho.
- Respeite os termos de uso dos portais públicos consultados.

---

## 📄 Licença

Distribuído sob a licença **MIT**. Veja [`LICENSE`](LICENSE).
