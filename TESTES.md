# Testes do DeepSeekGIS-Toolbox

Os testes usam, nesta ordem, `DEEPSEEK_API_KEY`, a chave cifrada configurada pela
toolbox ou o arquivo local `.env.test`. Nenhuma dessas fontes é versionada.

## Onde está a chave

```
.env.test          # DEEPSEEK_API_KEY=sk-...  (local, fora do git)
```

O `.env.test` também pode definir `DEEPSEEK_MODEL` e `DEEPSEEK_BASE_URL`. Modelos
disponíveis nesta conta (verificado em 10/07/2026 via `GET /models`):

| Modelo | Uso |
|---|---|
| `deepseek-v4-flash` | **Padrão** do toolbox e dos testes |
| `deepseek-v4-pro`   | Alternativa mais robusta (defina `DEEPSEEK_MODEL`) |

## Como rodar

```bash
# Suíte completa (funções puras + SIMCAR + agente com a API real):
python testes/teste_api_deepseek.py

# Sem gastar tokens (pula a chamada real à API):
python testes/teste_api_deepseek.py --offline
```

O teste roda **fora do ArcGIS Pro** — um stub de `arcpy` é injetado apenas para
importar o módulo. O que é coberto:

1. **Funções puras** — detecção de CAR Federal/Estadual, formatação de números
   e datas BR, resolução de caminhos (`resolve_path`), classificação de erros.
2. **SIMCAR (fluxo GeoForest)** — integridade do `modelos/Arquivo Modelo.zip`
   (28 camadas × 4 arquivos) e resolução de typenames do WFS idêntica ao
   `discoverLayerMapping` do GeoForest-IA (aliases, prefixos, fallbacks).
3. **Agente com a API real** — `run_agent` de ponta a ponta com tool-calling
   (modelo responde, chama `resolve_path`, recebe o resultado e conclui).

## Integração completa com ArcGIS Pro

Execute com o `python.exe` do ambiente `arcgispro-py3`:

```powershell
& "$env:LOCALAPPDATA\Programs\ArcGIS\Pro\bin\Python\envs\arcgispro-py3\python.exe" `
  testes\teste_integracao_arcgis.py `
  --car "$env:USERPROFILE\Downloads\CAR\Arquivo Car Digital (9) (2)" `
  --saida "$env:TEMP\DeepSeekGIS-Testes"
```

Essa suíte importa o `.pyt`, confirma as 25 ferramentas do catálogo, testa as
40 operações do agente com `arcpy` real, faz uma chamada DeepSeek com
tool-calling, usa shapefiles CAR reais e valida os artefatos: SHP, XLSX, KMZ,
PDF, DOCX e o pacote SIMCAR com 28 shapefiles e `QUANTITATIVOS.xlsx`.

## Smoke test rápido da API (curl)

```bash
# A chave vem do .env.test:
curl -sS https://api.deepseek.com/models \
  -H "Authorization: Bearer $DEEPSEEK_API_KEY"
```

## O que exige o Python do ArcGIS Pro

Ferramentas que dependem de `arcpy` de verdade (Clip, Buffer e recorte SIMCAR)
devem ser validadas com `teste_integracao_arcgis.py`. Não é necessário controlar
a interface gráfica. Ao atualizar o código, **feche e reabra o ArcGIS Pro** antes
do uso interativo, pois o módulo fica em cache.

## Notas de segurança

- A configuração normal salva a chave cifrada por DPAPI em
  `%LOCALAPPDATA%\DeepSeekGIS\config.json`. `.env.test` é apenas uma alternativa
  local e permanece no `.gitignore`.
- Não cole a chave em arquivos versionados, commits ou issues.
- Se a chave vazar, revogue-a em https://platform.deepseek.com e execute
  **Configurar chave DeepSeek** novamente (e atualize `.env.test`, se o usar).
