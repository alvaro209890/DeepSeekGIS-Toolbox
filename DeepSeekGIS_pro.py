# -*- coding: utf-8 -*-
"""
DeepSeekGIS — Assistente de IA para ArcGIS Pro (DeepSeek)
==========================================================
Toolbox que combina:
  - Um agente de IA em português que entende pedidos em linguagem natural e
    encadeia automaticamente operações de geoprocessamento.
  - Ferramentas clássicas de vetor (Clip, Buffer, Dissolve, Project, Intersect,
    Erase, Spatial Join, estatísticas, conversões KML/Excel, etc.).
  - Automações ambientais e fundiárias para Mato Grosso (SIMCAR/SEMA-MT,
    consulta de APFs, INCRA SIGEF/SNCI, relatórios em Word/Excel).

Compatível apenas com ArcGIS Pro (Python 3). No ArcMap (Python 2.7) carrega vazio.

Configuração da chave de IA:
  Defina a variável de ambiente DEEPSEEK_API_KEY ou cole a chave no campo
  "Chave API DeepSeek" presente nas ferramentas do agente. As ferramentas
  utilitárias (categoria "Utilitários") funcionam sem chave de API.
"""

import sys
import os

# ── Bypass para o ArcMap (Python 2.7) ─────────────────────────────────────────
if sys.version_info.major == 2:
    class Toolbox(object):
        def __init__(self):
            self.label = "DeepSeek GIS (Somente ArcGIS Pro)"
            self.alias = "deepseekgis"
            self.tools = []
    raise ImportError("Este toolbox é compatível apenas com o ArcGIS Pro (Python 3).")

import arcpy
import json

# Função para instalar dependências do Python 3 de forma silenciosa e segura
def _install_package(package_name):
    import subprocess
    startupinfo = None
    if os.name == 'nt':
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        startupinfo.wShowWindow = 0
    try:
        # Usa --user para evitar erro de permissão no ambiente padrão do ArcGIS Pro
        # Usa startupinfo para ocultar a janela do CMD/Terminal
        subprocess.check_call([sys.executable, "-m", "pip", "install", "--user", package_name, "-q"], startupinfo=startupinfo)
        return True
    except Exception:
        return False

try:
    from openai import OpenAI
except ImportError:
    if _install_package("openai"):
        from openai import OpenAI
    else:
        try:
            from openai import OpenAI
        except ImportError:
            pass

# ── Dependências extras para automações ambientais/fundiárias ─────────────────
_EXTRA_DEPS = {
    "requests": "requests",
    "openpyxl": "openpyxl",
    "docx": "python-docx",
    "fitz": "pymupdf",
    "shapely": "shapely",
    "pyproj": "pyproj",
    "shapefile": "pyshp",
}
for _mod, _pkg in _EXTRA_DEPS.items():
    try:
        __import__(_mod)
    except ImportError:
        _install_package(_pkg)

import requests
import re
import time
import openpyxl
from openpyxl.styles import Font as XlFont, PatternFill, Alignment as XlAlign, Border, Side
from openpyxl.utils import get_column_letter
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None

try:
    from docx import Document as DocxDocument
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement, parse_xml
except ImportError:
    DocxDocument = None

try:
    import xml.etree.ElementTree as ET
except ImportError:
    ET = None

try:
    from shapely.geometry import shape as shp_shape, Polygon, MultiPolygon
    from shapely.ops import unary_union, transform as shp_transform
    from pyproj import Transformer
except ImportError:
    shp_shape = None

try:
    import shapefile as pyshp
except ImportError:
    pyshp = None


# IMPORTANTE: nunca versione a chave de API. Defina a variável de ambiente
# DEEPSEEK_API_KEY (Windows: Painel de Controle > Editar variáveis de ambiente)
# ou cole a chave no campo "Chave API DeepSeek" das ferramentas do agente.
DEEPSEEK_API_KEY = os.environ.get("DEEPSEEK_API_KEY", "")
DEEPSEEK_MODEL   = os.environ.get("DEEPSEEK_MODEL", "deepseek-v4-flash")
DEEPSEEK_BASE_URL = os.environ.get("DEEPSEEK_BASE_URL", "https://api.deepseek.com")

# ── Prompt do agente ──────────────────────────────────────────────────────────
AGENT_SYSTEM = """Você é um assistente especialista em geoprocessamento e análise ambiental/fundiária com ArcGIS Pro.
Responde em português. Use as ferramentas disponíveis para executar operações.

Regras gerais:
- "mesma pasta" ou ausência de caminho → derive da feição de entrada com a função resolve_path
- Execute múltiplas operações sequencialmente quando pedido
- Informe sempre o caminho completo do arquivo gerado
- Para shapefiles use .shp; para geodatabase use sem extensão
- Ao calcular área use !shape.geodesicArea@SQUAREMETERS! (ou @HECTARES, @SQUAREKILOMETERS)
- Para perímetro use !shape.geodesicLength@METERS!
- Seja proativo: após cada operação sugira o próximo passo útil
- Quando o usuário mencionar "X" e "Y" como nomes, peça os caminhos antes de executar

Conhecimento ambiental/fundiário:
- CAR = Cadastro Ambiental Rural (campo cod_imovel ou NUMEROESTA nos shapes)
- APF = Autorização Provisória de Funcionamento (SEMA-MT)
- SIMCAR = Sistema do CAR de Mato Grosso
- SIGEF = Sistema de Gestão Fundiária do INCRA (parcelas certificadas)
- SNCI = Sistema Nacional de Certificação de Imóveis (certificação antiga INCRA)
- AUAS = Áreas de Uso Alternativo do Solo
- PEF = Plano de Exploração Florestal
- RL = Reserva Legal, APP = Área de Preservação Permanente

Serviços disponíveis:
- Portal APF Rural: https://monitoramento.sema.mt.gov.br/apfruralconsulta/index.aspx
- WFS SEMA-MT: https://geo.sema.mt.gov.br/geoserver/ows (Geoportal:MVW_REQUERIMENTO_ATP)
- WFS INCRA: http://acervofundiario.incra.gov.br/i3geo/ogc.php (SIGEF e SNCI para MT)

Ao consultar APF, use a ferramenta consultar_apf_simcar.
Ao baixar PDF de APF, use baixar_apf_pdf.
Ao baixar o RECIBO (demonstrativo) do CAR, use baixar_recibo_car (resolve o número do requerimento via WFS a partir do CAR estadual ou shapefile).
Para recortar as camadas do SIMCAR Digital nos limites de um imóvel, use recortar_simcar (grava shapefiles descompactados; só recorta tipologia vegetal se recortar_tipologia=true).
Para contexto ambiental (Word), use gerar_contexto_ambiental.
Para contexto fundiário (Word), use gerar_contexto_fundiario.

Ferramentas utilitárias adicionais:
- repair_geometry: repara geometrias inválidas ANTES de Clip/Intersect/Union. Use sempre que uma sobreposição falhar por geometria inválida.
- select_by_location: seleciona feições por relação espacial (intersecta, dentro, a uma distância) e exporta.
- tabulate_intersection: calcula a área (ha) e o percentual de uma classe dentro de cada zona — ex: quanto de APP, Reserva Legal ou desmatamento existe dentro de cada fazenda.
- summary_statistics: soma/média/mínimo/máximo/contagem de campos, agrupando por categoria (ex: área total por município).
- table_to_excel: exporta a tabela de atributos para Excel.
- layer_to_kml / kml_to_layer: converte de/para KML do Google Earth.
- xy_table_to_point: cria pontos a partir de uma planilha com coordenadas.
- delete_identical: remove feições duplicadas. near_analysis: distância à feição mais próxima.
- minimum_bounding_geometry: gera limite/área de estudo. polygon_to_line: converte polígonos em linhas (perímetros/divisas).
"""

# ── Ferramentas disponíveis para o agente ─────────────────────────────────────
AGENT_TOOLS = [
    {
        "type": "function",
        "function": {
            "name": "resolve_path",
            "description": "Retorna o caminho completo para salvar um arquivo na mesma pasta de uma feição de referência",
            "parameters": {
                "type": "object",
                "properties": {
                    "reference": {"type": "string", "description": "Caminho da feição de referência"},
                    "filename":  {"type": "string", "description": "Nome do novo arquivo (com extensão, ex: resultado.shp)"},
                },
                "required": ["reference", "filename"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "clip_features",
            "description": "Recorta (Clip) uma feição usando outra como máscara",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "clip_features":  {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "clip_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "buffer_features",
            "description": "Gera buffer ao redor das feições",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                    "distance":       {"type": "string", "description": "Ex: '500 Meters', '1 Kilometers'"},
                    "dissolve":       {"type": "string", "enum": ["NONE", "ALL", "LIST"], "default": "NONE"},
                },
                "required": ["input_features", "output", "distance"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "dissolve_features",
            "description": "Dissolve feições agrupando por campo(s)",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features":  {"type": "string"},
                    "output":          {"type": "string"},
                    "dissolve_fields": {"type": "string", "description": "Campos separados por ; ou vazio para dissolver tudo"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "project_features",
            "description": "Reprojecta feição para outro sistema de coordenadas",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                    "out_coor_system": {"type": "string", "description": "Nome do SRC ou EPSG (ex: 'SIRGAS 2000 UTM Zone 22S', 'EPSG:31982')"},
                },
                "required": ["input_features", "output", "out_coor_system"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "intersect_features",
            "description": "Calcula a interseção geométrica entre feições",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string", "description": "Caminhos separados por ; (mínimo 2)"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "erase_features",
            "description": "Remove (apaga) a área de sobreposição de uma feição com outra",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "erase_features": {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "erase_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "union_features",
            "description": "Une geometricamente duas ou mais feições",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string", "description": "Caminhos separados por ;"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "merge_features",
            "description": "Mescla múltiplas feições do mesmo tipo em uma só (sem intersecção geométrica)",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string", "description": "Caminhos separados por ;"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "spatial_join",
            "description": "Une atributos de uma feição a outra com base na localização espacial",
            "parameters": {
                "type": "object",
                "properties": {
                    "target_features": {"type": "string"},
                    "join_features":   {"type": "string"},
                    "output":          {"type": "string"},
                    "join_operation":  {"type": "string", "enum": ["JOIN_ONE_TO_ONE", "JOIN_ONE_TO_MANY"], "default": "JOIN_ONE_TO_ONE"},
                    "match_option":    {"type": "string", "description": "Ex: INTERSECT, WITHIN, CONTAINS, CLOSEST", "default": "INTERSECT"},
                },
                "required": ["target_features", "join_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "select_by_attribute",
            "description": "Seleciona feições por expressão SQL e exporta para novo arquivo",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "where_clause":   {"type": "string", "description": "Expressão SQL, ex: \"AREA_HA\" > 100"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "where_clause", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "add_field",
            "description": "Adiciona um campo à tabela de atributos",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                    "field_name":    {"type": "string"},
                    "field_type":    {"type": "string", "enum": ["TEXT", "FLOAT", "DOUBLE", "SHORT", "LONG", "DATE"], "default": "DOUBLE"},
                    "field_length":  {"type": "integer", "description": "Comprimento (apenas para TEXT)", "default": 100},
                    "field_alias":   {"type": "string", "description": "Nome amigável do campo (opcional)"},
                },
                "required": ["feature_class", "field_name", "field_type"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "calculate_field",
            "description": "Calcula valores de um campo na tabela de atributos",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                    "field_name":    {"type": "string"},
                    "expression":    {"type": "string", "description": "Expressão Python, ex: !SHAPE.GEODESICAREA@HECTARES! ou !nome_campo! * 2"},
                },
                "required": ["feature_class", "field_name", "expression"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "delete_field",
            "description": "Remove campo(s) da tabela de atributos",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                    "fields":        {"type": "string", "description": "Nomes dos campos separados por ;"},
                },
                "required": ["feature_class", "fields"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "list_fields",
            "description": "Lista todos os campos da tabela de atributos de uma feição",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                },
                "required": ["feature_class"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_count",
            "description": "Retorna o número de feições (registros) de uma camada",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                },
                "required": ["feature_class"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "get_info",
            "description": "Retorna informações gerais de uma feição: SRC, tipo de geometria, campos, contagem",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                },
                "required": ["feature_class"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "calculate_geometry",
            "description": "Adiciona e calcula automaticamente campos de área (ha e km²) e perímetro (m) em uma feição",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                    "add_area_ha":   {"type": "boolean", "default": True},
                    "add_area_km2":  {"type": "boolean", "default": False},
                    "add_perimeter": {"type": "boolean", "default": False},
                },
                "required": ["feature_class"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "add_xy_coordinates",
            "description": "Adiciona colunas de latitude e longitude (centroide) à tabela de atributos",
            "parameters": {
                "type": "object",
                "properties": {
                    "feature_class": {"type": "string"},
                },
                "required": ["feature_class"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "copy_features",
            "description": "Copia feições para um novo arquivo",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "multipart_to_singlepart",
            "description": "Converte feições multipart em singlepart (explode)",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "feature_to_point",
            "description": "Converte polígonos/linhas para pontos (centroide)",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features":  {"type": "string"},
                    "output":          {"type": "string"},
                    "point_location":  {"type": "string", "enum": ["CENTROID", "INSIDE"], "default": "CENTROID"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    # ── Ferramentas utilitárias de vetor/tabela ──────────────────────────────
    {
        "type": "function",
        "function": {
            "name": "repair_geometry",
            "description": "Repara geometrias inválidas (auto-interseções, vértices duplicados, anéis abertos) que causam erros em Clip/Intersect/Union. Gera uma cópia reparada.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "select_by_location",
            "description": "Seleciona feições de uma camada com base na relação espacial com outra e exporta o resultado.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features":     {"type": "string", "description": "Camada de onde selecionar"},
                    "selecting_features": {"type": "string", "description": "Camada usada como referência espacial"},
                    "output":             {"type": "string"},
                    "relationship":       {"type": "string", "enum": ["INTERSECT", "WITHIN_A_DISTANCE", "CONTAINS", "WITHIN", "COMPLETELY_CONTAINS", "HAVE_THEIR_CENTER_IN"], "default": "INTERSECT"},
                    "search_distance":    {"type": "string", "description": "Usado só com WITHIN_A_DISTANCE, ex: '500 Meters'"},
                },
                "required": ["input_features", "selecting_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "tabulate_intersection",
            "description": "Cruza duas camadas e calcula a ÁREA (ha) e o PERCENTUAL de cada classe dentro de cada zona (ex: hectares de APP, Reserva Legal ou desmatamento dentro de cada fazenda). Exporta para Excel.",
            "parameters": {
                "type": "object",
                "properties": {
                    "zone_features":  {"type": "string", "description": "Camada das zonas (ex: fazendas/imóveis)"},
                    "zone_fields":    {"type": "string", "description": "Campo(s) que identificam a zona, separados por ; (ex: NOME_IMOVE)"},
                    "class_features": {"type": "string", "description": "Camada das classes a cruzar (ex: uso do solo, APP)"},
                    "class_fields":   {"type": "string", "description": "Campo(s) de classe, separados por ; (opcional)"},
                    "output_excel":   {"type": "string", "description": "Excel de saída (.xlsx)"},
                },
                "required": ["zone_features", "zone_fields", "class_features", "output_excel"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "summary_statistics",
            "description": "Calcula estatísticas (SUM, MEAN, MIN, MAX, COUNT) de campos numéricos, opcionalmente agrupando por um campo de categoria. Exporta para Excel.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "stat_fields":    {"type": "string", "description": "Pares 'campo estatistica' separados por ; (ex: 'AREA_HA SUM; AREA_HA MEAN')"},
                    "case_field":     {"type": "string", "description": "Campo de agrupamento (opcional)"},
                    "output_excel":   {"type": "string"},
                },
                "required": ["input_features", "stat_fields", "output_excel"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "table_to_excel",
            "description": "Exporta a tabela de atributos de uma feição (ou uma tabela) para Excel (.xlsx).",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_table":  {"type": "string"},
                    "output_excel": {"type": "string"},
                },
                "required": ["input_table", "output_excel"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "layer_to_kml",
            "description": "Exporta uma feição para KMZ, abrível no Google Earth.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output_kmz":     {"type": "string", "description": "Arquivo .kmz de saída"},
                },
                "required": ["input_features", "output_kmz"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "kml_to_layer",
            "description": "Converte um KML/KMZ (ex: do Google Earth) em feições do ArcGIS, dentro de uma geodatabase na pasta indicada.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_kml":     {"type": "string"},
                    "output_folder": {"type": "string"},
                },
                "required": ["input_kml", "output_folder"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "delete_identical",
            "description": "Remove feições duplicadas com base em campos iguais (use 'Shape' para comparar a geometria). Gera uma cópia limpa.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                    "fields":         {"type": "string", "description": "Campos para comparar, separados por ; (use 'Shape' para geometria)", "default": "Shape"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "near_analysis",
            "description": "Calcula a distância de cada feição até a feição mais próxima de outra camada (cria NEAR_DIST e NEAR_FID). Gera uma cópia com os resultados.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "near_features":  {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "near_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "minimum_bounding_geometry",
            "description": "Cria a geometria envoltória mínima das feições (retângulo, círculo, convex hull ou envelope) — útil para gerar limites/áreas de estudo.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                    "geometry_type":  {"type": "string", "enum": ["RECTANGLE_BY_AREA", "RECTANGLE_BY_WIDTH", "CONVEX_HULL", "CIRCLE", "ENVELOPE"], "default": "ENVELOPE"},
                    "group_option":   {"type": "string", "enum": ["NONE", "ALL"], "default": "ALL"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "polygon_to_line",
            "description": "Converte polígonos em linhas (contorno/divisas). Útil para gerar perímetros.",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_features": {"type": "string"},
                    "output":         {"type": "string"},
                },
                "required": ["input_features", "output"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "xy_table_to_point",
            "description": "Cria feições de ponto a partir de uma tabela/Excel/CSV com colunas de coordenadas (longitude/X e latitude/Y).",
            "parameters": {
                "type": "object",
                "properties": {
                    "input_table": {"type": "string"},
                    "output":      {"type": "string"},
                    "x_field":     {"type": "string", "description": "Coluna de longitude/X"},
                    "y_field":     {"type": "string", "description": "Coluna de latitude/Y"},
                    "epsg":        {"type": "integer", "description": "EPSG do SRC (4674 SIRGAS 2000, 4326 WGS84)", "default": 4674},
                },
                "required": ["input_table", "output", "x_field", "y_field"]
            }
        }
    },
    # ── Ferramentas novas: Automações Ambientais/Fundiárias ───────────────────
    {
        "type": "function",
        "function": {
            "name": "consultar_apf_simcar",
            "description": "Consulta as APFs (Autorizações Provisórias de Funcionamento) de um ou mais CARs no portal da SEMA-MT. Pode receber código CAR diretamente (Federal ou Estadual) ou um shapefile com campo cod_imovel/CAR_FEDERA/NUMEROESTA. Exporta resultado para Excel.",
            "parameters": {
                "type": "object",
                "properties": {
                    "car_input": {"type": "string", "description": "Código do CAR (ex: MT-5107065-..., MT29241/2017) ou caminho de shapefile com campo de CAR"},
                    "output_excel": {"type": "string", "description": "Caminho do Excel de saída (.xlsx)"},
                },
                "required": ["car_input", "output_excel"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "baixar_apf_pdf",
            "description": "Baixa os PDFs das APFs com situação REGULAR de um CAR no portal SEMA-MT. Pode receber código CAR ou shapefile.",
            "parameters": {
                "type": "object",
                "properties": {
                    "car_input": {"type": "string", "description": "Código do CAR ou caminho de shapefile com campo de CAR"},
                    "output_folder": {"type": "string", "description": "Pasta de saída para os PDFs"},
                },
                "required": ["car_input", "output_folder"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "baixar_recibo_car",
            "description": "Baixa o PDF do RECIBO (demonstrativo) do CAR no SIMCAR/SEMA-MT. Aceita o número do requerimento (numérico), um ou mais CARs estaduais (ex: MT233007/2023) separados por ;, ou um shapefile com campo de CAR — resolvendo o número do requerimento automaticamente via WFS.",
            "parameters": {
                "type": "object",
                "properties": {
                    "car_input": {"type": "string", "description": "Número do requerimento, CAR(s) estadual(is) separados por ; ou caminho de shapefile com campo de CAR"},
                    "output_folder": {"type": "string", "description": "Pasta de saída para os recibos PDF"},
                },
                "required": ["car_input", "output_folder"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "gerar_contexto_ambiental",
            "description": "Gera documento Word (.docx) com contexto ambiental do CAR: consulta WFS SEMA-MT para situação e proprietário, busca APFs no portal, e lê recibos PDF se disponíveis.",
            "parameters": {
                "type": "object",
                "properties": {
                    "car_shape": {"type": "string", "description": "Shapefile do CAR (deve ter campos NUMEROESTA/cod_imovel e AREA_HA)"},
                    "output_docx": {"type": "string", "description": "Caminho do documento Word de saída (.docx)"},
                    "recibos_folder": {"type": "string", "description": "Pasta com recibos PDF do CAR (opcional)"},
                },
                "required": ["car_shape", "output_docx"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "gerar_contexto_fundiario",
            "description": "Gera documento Word (.docx) com contexto fundiário: consulta SIGEF e SNCI do INCRA via WFS, identifica certificações que intersectam o imóvel.",
            "parameters": {
                "type": "object",
                "properties": {
                    "car_shape": {"type": "string", "description": "Shapefile do imóvel (limites da propriedade)"},
                    "output_docx": {"type": "string", "description": "Caminho do documento Word de saída (.docx)"},
                },
                "required": ["car_shape", "output_docx"]
            }
        }
    },
    {
        "type": "function",
        "function": {
            "name": "recortar_simcar",
            "description": "Recorta automaticamente as camadas do SIMCAR Digital (SEMA-MT) nos limites de um polígono de imóvel: busca as feições no WFS/GeoServer da SEMA-MT, recorta e grava shapefiles DESCOMPACTADOS na pasta de saída. Aplica buffer de proximidade (padrão 500 m) a rios, reservatórios, lagoas e nascentes. A camada TIPOLOGIA_VEGETAL só é recortada se recortar_tipologia=true.",
            "parameters": {
                "type": "object",
                "properties": {
                    "property_features":  {"type": "string", "description": "Polígono do imóvel (shapefile/feature class)"},
                    "output_folder":      {"type": "string", "description": "Pasta de saída para os shapefiles recortados"},
                    "recortar_tipologia": {"type": "boolean", "description": "Se true, recorta também a Tipologia Vegetal", "default": False},
                    "buffer_m":           {"type": "number", "description": "Buffer de proximidade em metros (rios/reservatórios/lagoas/nascentes)", "default": 500},
                },
                "required": ["property_features", "output_folder"]
            }
        }
    },
]

# ── Constantes para serviços ─────────────────────────────────────────────────
APF_URL = "https://monitoramento.sema.mt.gov.br/apfruralconsulta/index.aspx"
# Endpoint público para baixar o RECIBO do CAR (demonstrativo) — recebe o
# número do REQUERIMENTO (REQUERIMENTO_ID, numérico) e devolve o PDF via POST.
RECIBO_CAR_URL = "https://monitoramento.sema.mt.gov.br/simcar/tecnico.api/api/Publico/DownloadReciboCar/"
SEMA_WFS = "https://geo.sema.mt.gov.br/geoserver/ows"
SEMA_AUTHKEY = "541085de-9a2e-454e-bdba-eb3d57a2f492"
SEMA_LAYER = "Geoportal:MVW_REQUERIMENTO_ATP"
INCRA_ACERVO = "http://acervofundiario.incra.gov.br/i3geo/ogc.php?tema="
SIGEF_TEMA = "certificada_sigef_particular_mt"
SNCI_TEMA = "imoveiscertificados_privado_mt"
GML_NS = {"gml": "http://www.opengis.net/gml", "ms": "http://www.omsug.ca/osgis2004"}

SIT_MAP = {
    "AGUARDANDO_ANALISE":   "Aguardando análise",
    "AGUARDANDO_ENVIO_PRA": "Aguardando análise",
    "EM_ANALISE":           "Em análise",
    "CAR_VALIDADO":         "Validado (analisado)",
    "ANALISADO":            "Analisado",
}

APF_CAMPOS = ["ApfNumero", "Situacao", "Imovel", "CarNumero", "Responsavel",
              "Atividade", "Municipio", "DataEmissao", "DataValidade", "UltimaAtualizacao"]


# ══════════════════════════════════════════════════════════════════════════════
#  HELPERS PARA AUTOMAÇÕES AMBIENTAIS/FUNDIÁRIAS
# ══════════════════════════════════════════════════════════════════════════════

def _extract_car_codes_from_shape(shape_path):
    """Extrai código(s) do CAR de um shapefile usando arcpy.
    Procura pelos campos: cod_imovel, CAR_FEDERA, NUMEROESTA, NUM_CAR."""
    codes = []
    fields = [f.name for f in arcpy.ListFields(shape_path)]
    car_field = None
    for candidate in ["cod_imovel", "CAR_FEDERA", "NUMEROESTA", "NUM_CAR"]:
        if candidate in fields:
            car_field = candidate
            break
    if not car_field:
        return codes, None, fields
    with arcpy.da.SearchCursor(shape_path, [car_field]) as cursor:
        for row in cursor:
            if row[0]:
                codes.append(str(row[0]).strip())
    return list(set(codes)), car_field, fields


def _extract_car_names_from_shape(shape_path):
    """Extrai mapeamento de código CAR -> Nome do Imóvel do shapefile."""
    mapping = {}
    if not os.path.exists(shape_path):
        return mapping
    try:
        fields = [f.name for f in arcpy.ListFields(shape_path)]
        car_field = None
        for candidate in ["cod_imovel", "CAR_FEDERA", "NUMEROESTA", "NUM_CAR"]:
            if candidate in fields:
                car_field = candidate
                break
        name_field = None
        for candidate in ["NOMEPROPRI", "NOME_IMOVE", "NOMESPROPR", "NOME"]:
            if candidate in fields:
                name_field = candidate
                break
        if not car_field:
            return mapping
        
        read_fields = [car_field]
        if name_field:
            read_fields.append(name_field)
            
        with arcpy.da.SearchCursor(shape_path, read_fields) as cursor:
            for row in cursor:
                code = row[0]
                if code:
                    code_str = str(code).strip()
                    name_str = str(row[1]).strip() if name_field and len(row) > 1 and row[1] else ""
                    mapping[code_str] = name_str
    except Exception as ex:
        try:
            arcpy.AddWarning("Erro ao extrair nomes do shape: {}".format(ex))
        except Exception:
            pass
    return mapping


def _extract_car_info_from_shape(shape_path):
    """Extrai informações completas de cada registro do CAR shapefile.
    Retorna lista de dicts com nome_fazenda, num_estadual, area_ha, etc."""
    fields = [f.name for f in arcpy.ListFields(shape_path)]
    read_fields = []
    for f in ["NUMEROESTA", "cod_imovel", "CAR_FEDERA", "AREA_HA",
              "NOMESPROPR", "SITUACAO_C", "NOME_IMOVE"]:
        if f in fields:
            read_fields.append(f)
    if not read_fields:
        return []
    registros = []
    with arcpy.da.SearchCursor(shape_path, read_fields) as cursor:
        for row in cursor:
            d = dict(zip(read_fields, row))
            registros.append(d)
    return registros


# ── ASP.NET Scraping helpers (Portal APF Rural SEMA-MT) ──────────────────────

def _apf_hid(name, html):
    m = re.search(r'id="%s"[^>]*value="([^"]*)"' % re.escape(name), html)
    return m.group(1) if m else ""


def _apf_base_fields(html):
    return {
        "__VIEWSTATE": _apf_hid("__VIEWSTATE", html),
        "__VIEWSTATEGENERATOR": _apf_hid("__VIEWSTATEGENERATOR", html),
        "__SCROLLPOSITIONX": "0", "__SCROLLPOSITIONY": "0",
        "__EVENTVALIDATION": _apf_hid("__EVENTVALIDATION", html),
        "txtCpfCnpjProprietario": "", "txtCpfResponsavel": "", "txtNumeroApf": "",
    }


def _apf_parse_entries(html):
    out = []
    idxs = sorted(set(int(i) for i in re.findall(r'id="repeater_labApfNumero_(\d+)"', html)))
    for i in idxs:
        rec = {}
        for f in APF_CAMPOS:
            m = re.search(r'id="repeater_lab%s_%d">(.*?)</span>' % (f, i), html, re.S)
            rec[f] = re.sub(r'\s+', ' ', m.group(1)).strip() if m else ""
        out.append(rec)
    return out


def _apf_next_target(html):
    i = html.find('class="next"')
    if i < 0:
        return None
    seg = html[i:i + 400]
    m = re.search(r"__doPostBack\(&#39;([^&]+)&#39;", seg) or re.search(r"__doPostBack\('([^']+)'", seg)
    return m.group(1) if m else None


def _apf_paginar(S, html, modo, numero, entries):
    seen = 0
    while True:
        tgt = _apf_next_target(html)
        if not tgt or seen > 50:
            break
        d = {"__EVENTTARGET": tgt, "__EVENTARGUMENT": "", "__LASTFOCUS": "",
             "rblNumeroCar": modo, "txtNumeroSicar": numero}
        d.update(_apf_base_fields(html))
        r = S.post(APF_URL, data=d, verify=False, timeout=90)
        r.encoding = "latin-1"
        html = r.text
        new = _apf_parse_entries(html)
        if not new or (entries and new == entries[-len(new):]):
            break
        entries += new
        seen += 1
    return entries


def _apf_consultar(numero, modo):
    """Consulta APFs pelo código CAR. modo = 'FEDERAL' ou 'ESTADUAL'."""
    S = requests.Session()
    S.headers.update({"User-Agent": "Mozilla/5.0"})
    r = S.get(APF_URL, verify=False, timeout=60)
    r.encoding = "latin-1"
    html = r.text
    if modo == "ESTADUAL":
        d0 = {"__EVENTTARGET": "rblNumeroCar$1", "__EVENTARGUMENT": "", "__LASTFOCUS": "",
              "rblNumeroCar": "ESTADUAL", "txtNumeroSicar": ""}
        d0.update(_apf_base_fields(html))
        r = S.post(APF_URL, data=d0, verify=False, timeout=90)
        r.encoding = "latin-1"
        html = r.text
    d = {"__EVENTTARGET": "", "__EVENTARGUMENT": "", "__LASTFOCUS": "",
         "rblNumeroCar": modo, "txtNumeroSicar": numero, "btnBuscar": "Buscar"}
    d.update(_apf_base_fields(html))
    r = S.post(APF_URL, data=d, verify=False, timeout=90)
    r.encoding = "latin-1"
    html = r.text
    entries = _apf_parse_entries(html)
    entries = _apf_paginar(S, html, modo, numero, entries)
    return S, html, entries


def _apf_entradas_regular(html):
    """Retorna lista (indice, apf_numero, target_pdf) das APFs REGULAR."""
    out = []
    for m in re.finditer(r'id="repeater_labApfNumero_(\d+)">(.*?)</span>', html, re.S):
        i = int(m.group(1))
        apf = re.sub(r"\s+", " ", m.group(2)).strip()
        ms = re.search(r'id="repeater_labSituacao_%d">(.*?)</span>' % i, html, re.S)
        sit = re.sub(r"\s+", " ", ms.group(1)).strip() if ms else ""
        if sit.upper() == "REGULAR":
            mt = re.search(r'id="repeater_btnPdfApf_%d"[^>]*__doPostBack\(&#39;([^&]+)&#39;' % i, html)
            out.append((i, apf, mt.group(1) if mt else None))
    return out


def _detect_car_mode(code):
    """Detecta se o código CAR é Federal ou Estadual."""
    if re.match(r'^MT-\d+-[A-Fa-f0-9]+$', code):
        return "FEDERAL"
    if re.match(r'^MT\d+/\d+$', code):
        return "ESTADUAL"
    # tenta ambos por padrão
    return None


# ── WFS SEMA-MT helpers ──────────────────────────────────────────────────────

def _sema_wfs_consulta(numest):
    """Consulta WFS da SEMA-MT para um número estadual do CAR."""
    params = {
        "service": "WFS", "version": "2.0.0", "request": "GetFeature",
        "typeNames": SEMA_LAYER, "outputFormat": "application/json",
        "cql_filter": "NUMEROESTADUAL='{}'".format(numest),
        "authkey": SEMA_AUTHKEY,
    }
    r = requests.get(SEMA_WFS, params=params, timeout=60, verify=False)
    feats = r.json().get("features", [])
    if not feats:
        return None
    feats.sort(key=lambda f: float(f["properties"].get("REQUERIMENTO_ID") or 0), reverse=True)
    return feats[0]["properties"]


def _sema_requerimento_id(code):
    """Resolve o número do REQUERIMENTO (REQUERIMENTO_ID) a partir de:
    - um número de requerimento já numérico (devolvido direto), ou
    - um CAR estadual (NUMEROESTADUAL, ex: MT233007/2023), ou
    - um protocolo/CAR federal (PROTOCOLO, ex: MT-5107065-...).
    Retorna a string do REQUERIMENTO_ID ou None."""
    code = str(code).strip()
    if not code:
        return None
    if code.isdigit():
        return code
    for field in ("NUMEROESTADUAL", "PROTOCOLO"):
        params = {
            "service": "WFS", "version": "2.0.0", "request": "GetFeature",
            "typeNames": SEMA_LAYER, "outputFormat": "application/json",
            "cql_filter": "{}='{}'".format(field, code),
            "authkey": SEMA_AUTHKEY,
        }
        try:
            r = requests.get(SEMA_WFS, params=params, timeout=60, verify=False)
            feats = r.json().get("features", [])
        except Exception:
            feats = []
        if feats:
            feats.sort(key=lambda f: float(f["properties"].get("REQUERIMENTO_ID") or 0), reverse=True)
            rid = feats[0]["properties"].get("REQUERIMENTO_ID")
            if rid:
                return str(int(rid))
    return None


def _download_recibo_car(req_id, dest):
    """Baixa o PDF do recibo do CAR pelo número do requerimento. Retorna bytes."""
    url = RECIBO_CAR_URL + str(req_id)
    headers = {"Accept": "application/pdf,*/*", "User-Agent": "Mozilla/5.0"}
    try:
        r = requests.post(url, headers=headers, verify=False, timeout=180)
        if not (r.ok and r.content[:4] == b"%PDF"):
            h2 = dict(headers); h2["Content-Type"] = "application/json"
            r = requests.post(url, headers=h2, data="{}", verify=False, timeout=180)
    except Exception:
        return 0
    if r.ok and r.content[:4] == b"%PDF":
        with open(dest, "wb") as f:
            f.write(r.content)
        return len(r.content)
    return 0


def _formata_proprietario(raw):
    """Formata proprietário: CNPJ formatado, CPF mascarado, nomes em Title Case."""
    if not raw:
        return ""
    partes = []
    for trecho in raw.split(";"):
        trecho = trecho.strip()
        m = re.match(r"^(\d{14})\s*-\s*(.+)$", trecho)
        if m:
            cnpj, nome = m.group(1), re.sub(r"\s{2,}", " ", m.group(2)).strip()
            nome = re.sub(r"\bMe\b", "ME", nome)
            cnpj_f = "{}.{}.{}/{}-{}".format(cnpj[0:2], cnpj[2:5], cnpj[5:8], cnpj[8:12], cnpj[12:14])
            partes.append((nome, cnpj_f))
        else:
            nome = re.sub(r"^[X\d]*X[X\d]*\s*-\s*", "", trecho)
            nome = re.sub(r"\s{2,}", " ", nome).strip()
            if nome.isupper():
                nome = " ".join(w.capitalize() for w in nome.split())
            nome = re.sub(r"\b(Da|De|Do|Das|Dos|E)\b",
                          lambda m: m.group(1).lower(), nome)
            partes.append((nome, None))
    nomes = " e ".join(p[0] for p in partes)
    cnpjs = [p[1] for p in partes if p[1]]
    if cnpjs:
        return "{} \u2013 CNPJ: {}".format(nomes, cnpjs[0])
    return nomes


# ── PDF receipt reading ──────────────────────────────────────────────────────

def _parse_recibo_areas(pdf_path):
    """Lê a tabela 'Dados das Áreas dos Imóveis Rurais' do recibo PDF do CAR.
    Retorna [(documento, tipo, area_ha_str), ...]."""
    if not fitz or not os.path.exists(pdf_path):
        return []
    doc = fitz.open(pdf_path)
    lines = []
    for p in range(doc.page_count):
        lines += [l.strip() for l in doc[p].get_text().splitlines()]
    doc.close()

    # Extrai seção "Dados das Áreas dos Imóveis Rurais"
    ini_text = "Dados das \u00c1reas dos Im\u00f3veis Rurais"
    fins = ["Dados de Reserva Legal", "Dados de Reserva"]
    if ini_text not in lines:
        return []
    a = lines.index(ini_text)
    b = len(lines)
    for f in fins:
        if f in lines[a + 1:]:
            b = min(b, lines.index(f, a + 1))
    raw = [l.strip() for l in lines[a + 1:b] if l.strip()]
    raw = [l for l in raw if l not in ("Documento", "Tipo", "\u00c1rea (ha)")]

    areas, lbl, i = [], [], 0
    while i < len(raw):
        l = raw[i]
        if l in ("Matr\u00edcula", "Posse"):
            area = raw[i + 1] if i + 1 < len(raw) else ""
            areas.append((" ".join(lbl).strip(), l, area))
            lbl, i = [], i + 2
        else:
            lbl.append(l)
            i += 1
    return areas


# ── WFS INCRA helpers (GML parsing) ──────────────────────────────────────────

def _incra_parse_coords(text):
    pts = []
    for tok in text.split():
        lon, lat = tok.split(",")[:2]
        pts.append((float(lon), float(lat)))
    return pts


def _incra_geom_from_feature(feat):
    polys = []
    for poly in feat.iter("{http://www.opengis.net/gml}Polygon"):
        outer = poly.find(".//gml:outerBoundaryIs/gml:LinearRing/gml:coordinates", GML_NS)
        if outer is None or not outer.text:
            continue
        shell = _incra_parse_coords(outer.text)
        holes = [_incra_parse_coords(i.text) for i in
                 poly.findall(".//gml:innerBoundaryIs/gml:LinearRing/gml:coordinates", GML_NS)]
        polys.append(Polygon(shell, holes))
    if not polys:
        return None
    return polys[0] if len(polys) == 1 else MultiPolygon(polys)


def _incra_wfs_parcelas(tema, bounds):
    """Consulta WFS do INCRA com BBOX e retorna lista de (geometria, propriedades)."""
    if not ET or not shp_shape:
        return []
    minx, miny, maxx, maxy = bounds
    url = (INCRA_ACERVO + tema +
           "&service=WFS&version=1.0.0&request=GetFeature"
           "&typename={}&bbox={},{},{},{}".format(tema, minx, miny, maxx, maxy))
    try:
        r = requests.get(url, timeout=180)
        root = ET.fromstring(r.text)
    except Exception:
        return []
    out = []
    for fm in root.iter("{http://www.opengis.net/gml}featureMember"):
        feat = list(fm)[0]
        g = _incra_geom_from_feature(feat)
        props = {}
        for child in feat:
            tag = child.tag.split("}")[-1]
            if tag not in ("boundedBy", "msGeometry"):
                props[tag] = child.text
        out.append((g, props))
    return out


def _br_number(n, dec=4):
    return "{:,.{}f}".format(n, dec).replace(",", "X").replace(".", ",").replace("X", ".")


def _br_data(s):
    s = (s or "").strip()[:10]
    if len(s) == 10 and s[4] == "-":
        a, m, d = s.split("-")
        return "{}/{}/{}".format(d, m, a)
    return s


# ── Word document helpers ────────────────────────────────────────────────────

_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _docx_setup_bullets(doc, num_id=77, abstract_id=77):
    """Cria numeração com 3 níveis de bullets."""
    if DocxDocument is None:
        return num_id
    numbering = doc.part.numbering_part.element
    abstract = parse_xml(
        '<w:abstractNum xmlns:w="{}" w:abstractNumId="{}">'.format(_W, abstract_id)
        + '<w:multiLevelType w:val="hybridMultilevel"/>'
        + '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        + '<w:lvlText w:val="&#61623;"/><w:lvlJc w:val="left"/>'
        + '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
        + '<w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol" w:hint="default"/></w:rPr></w:lvl>'
        + '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        + '<w:lvlText w:val="o"/><w:lvlJc w:val="left"/>'
        + '<w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr>'
        + '<w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New" w:cs="Courier New" w:hint="default"/></w:rPr></w:lvl>'
        + '<w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        + '<w:lvlText w:val="&#61607;"/><w:lvlJc w:val="left"/>'
        + '<w:pPr><w:ind w:left="2160" w:hanging="360"/></w:pPr>'
        + '<w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings" w:hint="default"/></w:rPr></w:lvl>'
        + '</w:abstractNum>'
    )
    num = parse_xml(
        '<w:num xmlns:w="{}" w:numId="{}"><w:abstractNumId w:val="{}"/></w:num>'.format(
            _W, num_id, abstract_id)
    )
    numbering.insert(0, abstract)
    numbering.append(num)
    return num_id


def _docx_set_bullet(paragraph, ilvl, num_id):
    pPr = paragraph._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    el_ilvl = OxmlElement("w:ilvl")
    el_ilvl.set(qn("w:val"), str(ilvl))
    el_num = OxmlElement("w:numId")
    el_num.set(qn("w:val"), str(num_id))
    numPr.append(el_ilvl)
    numPr.append(el_num)
    pPr.insert(0, numPr)


def _docx_add_bottom_border(paragraph, color="1F4E79", sz="14"):
    pPr = paragraph._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), sz)
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), color)
    pbdr.append(bottom)
    pPr.insert(0, pbdr)


# ══════════════════════════════════════════════════════════════════════════════
#  SIMCAR DIGITAL — Recorte automático por polígono (porte do GeoForest-IA)
#  Busca as camadas no serviço da SEMA-MT (GeoServer/WFS), recorta nos limites
#  do imóvel e grava shapefiles DESCOMPACTADOS na pasta de saída.
# ══════════════════════════════════════════════════════════════════════════════

SIMCAR_WFS_URL = "https://geo.sema.mt.gov.br/geoserver/ows"
SIMCAR_AUTHKEY = "541085de-9a2e-454e-bdba-eb3d57a2f492"
SIMCAR_BUFFER_M = 500  # buffer de proximidade aplicado a rios/reservatórios/lagoas/nascentes

# Camadas copiadas diretamente do imóvel (sem consultar o WFS)
SIMCAR_DIRECT_LAYERS = ["AIR", "ATP"]

# Camadas buscadas no WFS da SEMA-MT e recortadas
SIMCAR_WFS_LAYERS = [
    "AREA_CONSOLIDADA", "AREA_USO_RESTRITO", "INTERESSE_SOCIAL", "UTILIDADE_PUBLICA",
    "RIO_ATE_10", "RIO_10_A_50", "RIO_50_A_200", "RIO_200_A_600", "RIO_ACIMA_600",
    "NASCENTE", "RESERVATORIO_ARTIFICIAL", "LAGOA_NATURAL",
    "TIPOLOGIA_VEGETAL", "MANGUEZAL", "RESTINGA", "VEREDA",
    "AREA_ALTITUDE_1800", "AREA_DECLIVIDADE", "AREA_TOPO_MORRO", "BORDA_CHAPADA",
    "ARL", "ARLREM", "AUAS", "AURD", "AVN", "AREA_UMIDA",
]

# Rios: recortados contra o limite do imóvel EXPANDIDO pelo buffer
SIMCAR_RIVER_LAYERS = {"RIO_ATE_10", "RIO_10_A_50", "RIO_50_A_200", "RIO_200_A_600", "RIO_ACIMA_600"}
# Reservatórios e lagoas: selecionados pelo buffer mas mantidos INTEIROS (sem recorte)
SIMCAR_WHOLE_LAYERS = {"RESERVATORIO_ARTIFICIAL", "LAGOA_NATURAL"}
# Nascente: pontos mantidos se dentro do imóvel OU dentro de um rio já recortado
SIMCAR_SPRING_LAYER = "NASCENTE"
# Tipologia vegetal: só é recortada quando o usuário marca a opção
SIMCAR_VEG_LAYER = "TIPOLOGIA_VEGETAL"

# Apelidos de nomes de camada no WFS (mesma lógica do GeoForest-IA)
SIMCAR_TYPENAME_ALIASES = {
    "VEREDA":             ["veredas", "vereda"],
    "ARLREM":             ["arlrem", "arld"],
    "AREA_USO_RESTRITO":  ["area_uso_restrito", "areas_uso_restrito"],
    "AREA_ALTITUDE_1800": ["area_altitude_1800", "altitude_1800"],
    "RIO_ACIMA_600":      ["rio_acima_600", "rio_maior_600"],
}


def _simcar_log(s):
    try:
        arcpy.AddMessage(s)
    except Exception:
        pass


def _simcar_capabilities_names():
    """Lista os typeNames disponíveis no WFS da SEMA-MT (GetCapabilities)."""
    params = {"service": "WFS", "version": "2.0.0", "request": "GetCapabilities",
              "authkey": SIMCAR_AUTHKEY}
    r = requests.get(SIMCAR_WFS_URL, params=params, timeout=120, verify=False)
    names = re.findall(r"<(?:wfs:)?Name>([^<]+)</(?:wfs:)?Name>", r.text)
    return [n.strip() for n in names if ":" in n]


def _simcar_resolve_typename(layer, wfs_names):
    """Resolve o nome da camada do modelo para o typeName real do WFS."""
    lower = layer.lower()
    names_lc = {n.lower(): n for n in wfs_names}
    candidates = [
        "geoportal:simcar_d_%s" % lower,
        "geoportal:simcar_%s" % lower,
        "geoportal:simcar_car_%s" % lower,
        "semamt:simcar_d_%s" % lower,
        "semamt:simcar_%s" % lower,
    ]
    for alias in SIMCAR_TYPENAME_ALIASES.get(layer, []):
        candidates += ["geoportal:simcar_d_%s" % alias,
                       "geoportal:simcar_%s" % alias,
                       "geoportal:%s" % alias]
    for c in candidates:
        if c.lower() in names_lc:
            return names_lc[c.lower()]
    # Fallback: casa pelo sufixo do typeName
    suffixes = {"simcar_d_%s" % lower, "simcar_%s" % lower, "simcar_car_%s" % lower}
    for alias in SIMCAR_TYPENAME_ALIASES.get(layer, []):
        suffixes.add("simcar_d_%s" % alias)
        suffixes.add("simcar_%s" % alias)
    for n in wfs_names:
        if n.split(":")[-1].lower() in suffixes:
            return n
    return None


def _simcar_geometry_field(typename):
    """Descobre o nome do campo de geometria (DescribeFeatureType)."""
    params = {"service": "WFS", "version": "2.0.0", "request": "DescribeFeatureType",
              "typeNames": typename, "authkey": SIMCAR_AUTHKEY}
    try:
        r = requests.get(SIMCAR_WFS_URL, params=params, timeout=60, verify=False)
        m = re.search(
            r'name="([^"]+)"[^>]*type="gml:[^"]*'
            r'(?:Geometry|Point|Curve|Surface|Multi|Polygon|Line)[^"]*"', r.text)
        if m:
            return m.group(1)
    except Exception:
        pass
    return "geom"


def _simcar_fetch_geojson(typename, geom_field, bbox):
    """Busca feições por BBOX (minx,miny,maxx,maxy em EPSG:4674) → GeoJSON."""
    minx, miny, maxx, maxy = bbox
    cql = "BBOX(%s,%s,%s,%s,%s)" % (geom_field, minx, miny, maxx, maxy)
    params = {
        "service": "WFS", "version": "2.0.0", "request": "GetFeature",
        "typeNames": typename, "outputFormat": "application/json",
        "srsName": "EPSG:4674", "CQL_FILTER": cql, "authkey": SIMCAR_AUTHKEY,
    }
    r = requests.get(SIMCAR_WFS_URL, params=params, timeout=180, verify=False)
    try:
        return r.json()
    except Exception:
        return {"features": []}


def _simcar_geojson_to_fc(geojson, out_fc):
    """Converte um GeoJSON em feature class (na scratch GDB). Retorna a contagem."""
    feats = geojson.get("features", []) if isinstance(geojson, dict) else []
    if not feats:
        return 0
    tmp = arcpy.CreateUniqueName("simcar_gj.geojson", arcpy.env.scratchFolder)
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(geojson, f)
    try:
        arcpy.conversion.JSONToFeatures(tmp, out_fc)
    finally:
        try:
            os.remove(tmp)
        except Exception:
            pass
    try:
        arcpy.management.DefineProjection(out_fc, arcpy.SpatialReference(4674))
    except Exception:
        pass
    return int(arcpy.management.GetCount(out_fc).getOutput(0))


def _simcar_bbox(fc):
    """Bounding box (XMin, YMin, XMax, YMax) de uma feature class."""
    ext = arcpy.Describe(fc).extent
    return (ext.XMin, ext.YMin, ext.XMax, ext.YMax)


def _simcar_recorte(property_fc, output_folder, recortar_tipologia=False, buffer_m=SIMCAR_BUFFER_M):
    """Recorta as camadas SIMCAR Digital nos limites do imóvel e grava shapefiles
    descompactados em output_folder. Porte fiel do fluxo do GeoForest-IA."""
    os.makedirs(output_folder, exist_ok=True)
    sr4674 = arcpy.SpatialReference(4674)
    scratch = arcpy.env.scratchGDB

    # 1. Imóvel → EPSG:4674 + reparo de geometria
    prop_4674 = arcpy.CreateUniqueName("simcar_prop", scratch)
    arcpy.management.Project(property_fc, prop_4674, sr4674)
    try:
        arcpy.management.RepairGeometry(prop_4674, "DELETE_NULL")
    except Exception:
        pass

    # AIR e ATP = cópia direta do polígono do imóvel
    for direct in SIMCAR_DIRECT_LAYERS:
        out_shp = os.path.join(output_folder, direct + ".shp")
        arcpy.management.CopyFeatures(prop_4674, out_shp)
        _simcar_log("  [{}] copia do imovel".format(direct))

    # 2. Buffer de proximidade (rios/reservatórios/lagoas/nascentes)
    buffer_fc = arcpy.CreateUniqueName("simcar_buf", scratch)
    arcpy.analysis.Buffer(prop_4674, buffer_fc, "{} Meters".format(int(buffer_m)),
                          dissolve_option="ALL")

    prop_bbox = _simcar_bbox(prop_4674)
    buf_bbox  = _simcar_bbox(buffer_fc)

    # 3. Capabilities do WFS
    wfs_names = _simcar_capabilities_names()
    if not wfs_names:
        return "Erro: nao foi possivel obter as camadas do WFS da SEMA-MT (GetCapabilities)."

    # 4. Lista de camadas (tipologia vegetal só se marcado)
    layers = list(SIMCAR_WFS_LAYERS)
    if not recortar_tipologia:
        layers = [l for l in layers if l != SIMCAR_VEG_LAYER]

    resumo = []
    rivers_clipped = []  # rios recortados (para validar nascentes)

    for layer in layers:
        tn = _simcar_resolve_typename(layer, wfs_names)
        if not tn:
            resumo.append((layer, 0, "sem correspondencia no WFS"))
            _simcar_log("  [{}] sem correspondencia no WFS".format(layer))
            continue

        is_river  = layer in SIMCAR_RIVER_LAYERS
        is_whole  = layer in SIMCAR_WHOLE_LAYERS
        is_spring = layer == SIMCAR_SPRING_LAYER
        usa_buffer = is_river or is_whole or is_spring
        bbox = buf_bbox if usa_buffer else prop_bbox

        gfield = _simcar_geometry_field(tn)
        try:
            gj = _simcar_fetch_geojson(tn, gfield, bbox)
        except Exception as ex:
            resumo.append((layer, 0, "erro WFS: {}".format(str(ex)[:60])))
            continue

        raw_fc = arcpy.CreateUniqueName("simcar_raw", scratch)
        try:
            cnt = _simcar_geojson_to_fc(gj, raw_fc)
        except Exception as ex:
            resumo.append((layer, 0, "erro conversao: {}".format(str(ex)[:60])))
            continue
        if cnt == 0:
            resumo.append((layer, 0, "vazio"))
            continue
        try:
            arcpy.management.RepairGeometry(raw_fc, "DELETE_NULL")
        except Exception:
            pass

        out_shp = os.path.join(output_folder, layer + ".shp")
        try:
            if is_whole:
                # mantém feições INTEIRAS que intersectam o buffer
                lyr = arcpy.management.MakeFeatureLayer(raw_fc, "simcar_whole_lyr")
                arcpy.management.SelectLayerByLocation(lyr, "INTERSECT", buffer_fc)
                arcpy.management.CopyFeatures(lyr, out_shp)
                arcpy.management.Delete(lyr)
            elif is_river:
                arcpy.analysis.Clip(raw_fc, buffer_fc, out_shp)
                rivers_clipped.append(out_shp)
            elif is_spring:
                # pontos dentro do imóvel OU dentro de rios já recortados
                alvo = prop_4674
                if rivers_clipped:
                    alvo = arcpy.CreateUniqueName("simcar_springsel", scratch)
                    arcpy.management.Merge([prop_4674] + rivers_clipped, alvo)
                lyr = arcpy.management.MakeFeatureLayer(raw_fc, "simcar_spring_lyr")
                arcpy.management.SelectLayerByLocation(lyr, "INTERSECT", alvo)
                arcpy.management.CopyFeatures(lyr, out_shp)
                arcpy.management.Delete(lyr)
            else:
                arcpy.analysis.Clip(raw_fc, prop_4674, out_shp)
        except Exception as ex:
            resumo.append((layer, 0, "erro recorte: {}".format(str(ex)[:60])))
            continue

        n_out = int(arcpy.management.GetCount(out_shp).getOutput(0))
        if n_out == 0:
            # nada dentro do imóvel: remove o shapefile vazio
            try:
                arcpy.management.Delete(out_shp)
            except Exception:
                pass
            resumo.append((layer, 0, "sem feicoes na area"))
        else:
            resumo.append((layer, n_out, "ok"))
            _simcar_log("  [{}] {} feicao(oes) recortada(s)".format(layer, n_out))

    com_dados = sum(1 for _, n, _ in resumo if n > 0)
    total_feats = sum(n for _, n, _ in resumo if n > 0)
    linhas = ["SIMCAR recorte concluido. Saida (descompactada): {}".format(output_folder),
              "Camadas com dados: {} | Feicoes recortadas: {}".format(com_dados, total_feats),
              "Tipologia vegetal: {}".format("RECORTADA" if recortar_tipologia else "ignorada (opcao desmarcada)"),
              "Buffer de proximidade: {} m".format(int(buffer_m)),
              "AIR e ATP gerados a partir do imovel.", ""]
    for layer, n, st in resumo:
        linhas.append("  - {}: {}".format(layer, "{} feicao(oes)".format(n) if n else st))
    return "\n".join(linhas)


# ── Executor das ferramentas ──────────────────────────────────────────────────
def _resolve_out(reference, output):
    """Se output não tiver caminho absoluto, salva na mesma pasta da referência."""
    if os.path.isabs(output):
        return output
    folder = os.path.dirname(os.path.abspath(reference))
    return os.path.join(folder, output)


def run_tool(name, args):
    try:
        if name == "resolve_path":
            ref  = args["reference"]
            folder = os.path.dirname(os.path.abspath(ref))
            result = os.path.join(folder, args["filename"])
            return result

        elif name == "clip_features":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.analysis.Clip(args["input_features"], args["clip_features"], out)
            return "Recorte conclu\u00eddo: {}".format(out)

        elif name == "buffer_features":
            out = _resolve_out(args["input_features"], args["output"])
            dissolve = args.get("dissolve", "NONE")
            arcpy.analysis.Buffer(args["input_features"], out, args["distance"],
                                  dissolve_option=dissolve)
            return "Buffer conclu\u00eddo: {}".format(out)

        elif name == "dissolve_features":
            out    = _resolve_out(args["input_features"], args["output"])
            fields = args.get("dissolve_fields", "") or ""
            field_list = [f.strip() for f in fields.split(";") if f.strip()] or None
            arcpy.management.Dissolve(args["input_features"], out, field_list)
            return "Dissolve conclu\u00eddo: {}".format(out)

        elif name == "project_features":
            out = _resolve_out(args["input_features"], args["output"])
            srs = str(args["out_coor_system"]).strip()
            sr = None
            m = re.search(r"(\d{4,6})", srs) if srs.upper().startswith("EPSG") else None
            try:
                if m:
                    sr = arcpy.SpatialReference(int(m.group(1)))
                elif srs.isdigit():
                    sr = arcpy.SpatialReference(int(srs))
                else:
                    sr = arcpy.SpatialReference(srs)
            except Exception:
                sr = arcpy.SpatialReference()
                sr.loadFromString(srs)
            arcpy.management.Project(args["input_features"], out, sr)
            return "Reproje\u00e7\u00e3o conclu\u00edda: {}".format(out)

        elif name == "intersect_features":
            inputs = [f.strip() for f in args["input_features"].split(";")]
            out    = _resolve_out(inputs[0], args["output"])
            arcpy.analysis.Intersect(inputs, out)
            return "Interse\u00e7\u00e3o conclu\u00edda: {}".format(out)

        elif name == "erase_features":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.analysis.Erase(args["input_features"], args["erase_features"], out)
            return "Erase conclu\u00eddo: {}".format(out)

        elif name == "union_features":
            inputs = [f.strip() for f in args["input_features"].split(";")]
            out    = _resolve_out(inputs[0], args["output"])
            arcpy.analysis.Union(inputs, out)
            return "Union conclu\u00eddo: {}".format(out)

        elif name == "merge_features":
            inputs = [f.strip() for f in args["input_features"].split(";")]
            out    = _resolve_out(inputs[0], args["output"])
            arcpy.management.Merge(inputs, out)
            return "Merge conclu\u00eddo: {}".format(out)

        elif name == "spatial_join":
            out   = _resolve_out(args["target_features"], args["output"])
            join_op = args.get("join_operation", "JOIN_ONE_TO_ONE")
            match   = args.get("match_option", "INTERSECT")
            arcpy.analysis.SpatialJoin(args["target_features"], args["join_features"],
                                       out, join_op, match_option=match)
            return "Spatial Join conclu\u00eddo: {}".format(out)

        elif name == "select_by_attribute":
            out = _resolve_out(args["input_features"], args["output"])
            lyr = arcpy.management.MakeFeatureLayer(args["input_features"], "sel_lyr",
                                                     args["where_clause"])
            arcpy.management.CopyFeatures(lyr, out)
            arcpy.management.Delete(lyr)
            count = int(arcpy.management.GetCount(out).getOutput(0))
            return "Sele\u00e7\u00e3o exportada ({} fei\u00e7\u00f5es): {}".format(count, out)

        elif name == "add_field":
            alias  = args.get("field_alias", args["field_name"])
            length = args.get("field_length", 100)
            arcpy.management.AddField(args["feature_class"], args["field_name"],
                                      args["field_type"],
                                      field_length=length if args["field_type"] == "TEXT" else None,
                                      field_alias=alias)
            return "Campo '{}' adicionado.".format(args["field_name"])

        elif name == "calculate_field":
            arcpy.management.CalculateField(args["feature_class"], args["field_name"],
                                            args["expression"], "PYTHON3")
            return "Campo '{}' calculado.".format(args["field_name"])

        elif name == "delete_field":
            fields = [f.strip() for f in args["fields"].split(";")]
            arcpy.management.DeleteField(args["feature_class"], fields)
            return "Campo(s) removido(s): {}".format(args["fields"])

        elif name == "list_fields":
            fields = arcpy.ListFields(args["feature_class"])
            lines  = ["{} ({}, {})".format(f.name, f.type, f.length) for f in fields]
            return "\n".join(lines)

        elif name == "get_count":
            count = int(arcpy.management.GetCount(args["feature_class"]).getOutput(0))
            return "{} fei\u00e7\u00f5es.".format(count)

        elif name == "get_info":
            fc   = args["feature_class"]
            desc = arcpy.Describe(fc)
            count = int(arcpy.management.GetCount(fc).getOutput(0))
            fields = arcpy.ListFields(fc)
            field_names = [f.name for f in fields]
            info = (
                "Fei\u00e7\u00e3o: {}\n"
                "Tipo de geometria: {}\n"
                "SRC: {}\n"
                "Fei\u00e7\u00f5es: {}\n"
                "Campos: {}"
            ).format(fc, desc.shapeType,
                     desc.spatialReference.name if desc.spatialReference else "Desconhecido",
                     count, ", ".join(field_names))
            return info

        elif name == "calculate_geometry":
            fc = args["feature_class"]
            msgs = []
            if args.get("add_area_ha", True):
                try:
                    arcpy.management.AddField(fc, "AREA_HA", "DOUBLE", field_alias="\u00c1rea (ha)")
                except Exception:
                    pass
                arcpy.management.CalculateField(fc, "AREA_HA",
                    "!shape.geodesicArea@HECTARES!", "PYTHON3")
                msgs.append("AREA_HA calculado")
            if args.get("add_area_km2", False):
                try:
                    arcpy.management.AddField(fc, "AREA_KM2", "DOUBLE", field_alias="\u00c1rea (km\u00b2)")
                except Exception:
                    pass
                arcpy.management.CalculateField(fc, "AREA_KM2",
                    "!shape.geodesicArea@SQUAREKILOMETERS!", "PYTHON3")
                msgs.append("AREA_KM2 calculado")
            if args.get("add_perimeter", False):
                try:
                    arcpy.management.AddField(fc, "PERIMETRO", "DOUBLE", field_alias="Per\u00edmetro (m)")
                except Exception:
                    pass
                arcpy.management.CalculateField(fc, "PERIMETRO",
                    "!shape.geodesicLength@METERS!", "PYTHON3")
                msgs.append("PERIMETRO calculado")
            return "Geometria calculada: " + ", ".join(msgs)

        elif name == "add_xy_coordinates":
            fc = args["feature_class"]
            try:
                arcpy.management.AddField(fc, "LONGITUDE", "DOUBLE", field_alias="Longitude")
                arcpy.management.AddField(fc, "LATITUDE",  "DOUBLE", field_alias="Latitude")
            except Exception:
                pass
            # POINT_X/POINT_Y só valem para pontos; polígonos/linhas usam o centroide
            if arcpy.Describe(fc).shapeType == "Point":
                gx, gy = "POINT_X", "POINT_Y"
            else:
                gx, gy = "CENTROID_X", "CENTROID_Y"
            arcpy.management.CalculateGeometryAttributes(fc,
                [["LONGITUDE", gx], ["LATITUDE", gy]],
                coordinate_system=arcpy.SpatialReference(4674))
            return "Campos LONGITUDE e LATITUDE adicionados e calculados."

        elif name == "copy_features":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.management.CopyFeatures(args["input_features"], out)
            return "C\u00f3pia conclu\u00edda: {}".format(out)

        elif name == "multipart_to_singlepart":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.management.MultipartToSinglepart(args["input_features"], out)
            count = int(arcpy.management.GetCount(out).getOutput(0))
            return "Explode conclu\u00eddo ({} fei\u00e7\u00f5es): {}".format(count, out)

        elif name == "feature_to_point":
            out = _resolve_out(args["input_features"], args["output"])
            loc = args.get("point_location", "CENTROID")
            inside = "INSIDE" if loc == "INSIDE" else "#"
            arcpy.management.FeatureToPoint(args["input_features"], out, inside)
            return "Pontos criados: {}".format(out)

        # ── Utilitários de vetor/tabela ───────────────────────────────────────
        elif name == "repair_geometry":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.management.CopyFeatures(args["input_features"], out)
            arcpy.management.RepairGeometry(out, "DELETE_NULL")
            return "Geometria reparada: {}".format(out)

        elif name == "select_by_location":
            out  = _resolve_out(args["input_features"], args["output"])
            rel  = args.get("relationship", "INTERSECT")
            dist = args.get("search_distance", "") or ""
            lyr  = arcpy.management.MakeFeatureLayer(args["input_features"], "sel_loc_lyr")
            arcpy.management.SelectLayerByLocation(lyr, rel, args["selecting_features"],
                                                   dist, "NEW_SELECTION")
            arcpy.management.CopyFeatures(lyr, out)
            arcpy.management.Delete(lyr)
            count = int(arcpy.management.GetCount(out).getOutput(0))
            return "Seleção espacial exportada ({} feições): {}".format(count, out)

        elif name == "tabulate_intersection":
            output_excel = args["output_excel"]
            zone_fields  = [f.strip() for f in args["zone_fields"].split(";") if f.strip()]
            class_fields = [f.strip() for f in (args.get("class_fields") or "").split(";") if f.strip()]
            tmp = arcpy.CreateUniqueName("tabinter", arcpy.env.scratchGDB)
            arcpy.analysis.TabulateIntersection(
                args["zone_features"], zone_fields, args["class_features"], tmp,
                class_fields if class_fields else None, out_units="HECTARES")
            os.makedirs(os.path.dirname(os.path.abspath(output_excel)), exist_ok=True)
            arcpy.conversion.TableToExcel(tmp, output_excel)
            arcpy.management.Delete(tmp)
            return "Cruzamento de áreas concluído (área em ha): {}".format(output_excel)

        elif name == "summary_statistics":
            output_excel = args["output_excel"]
            pares = [p.strip().split() for p in args["stat_fields"].split(";") if p.strip()]
            stat_list = [[p[0], p[1]] for p in pares if len(p) >= 2]
            case_field = args.get("case_field", "") or None
            tmp = arcpy.CreateUniqueName("stats", arcpy.env.scratchGDB)
            arcpy.analysis.Statistics(args["input_features"], tmp, stat_list, case_field)
            os.makedirs(os.path.dirname(os.path.abspath(output_excel)), exist_ok=True)
            arcpy.conversion.TableToExcel(tmp, output_excel)
            arcpy.management.Delete(tmp)
            return "Estatísticas exportadas: {}".format(output_excel)

        elif name == "table_to_excel":
            output_excel = args["output_excel"]
            os.makedirs(os.path.dirname(os.path.abspath(output_excel)), exist_ok=True)
            arcpy.conversion.TableToExcel(args["input_table"], output_excel)
            return "Tabela exportada para Excel: {}".format(output_excel)

        elif name == "layer_to_kml":
            out = _resolve_out(args["input_features"], args["output_kmz"])
            lyr = arcpy.management.MakeFeatureLayer(args["input_features"], "kml_lyr")
            arcpy.conversion.LayerToKML(lyr, out)
            arcpy.management.Delete(lyr)
            return "KMZ gerado (abra no Google Earth): {}".format(out)

        elif name == "kml_to_layer":
            os.makedirs(args["output_folder"], exist_ok=True)
            arcpy.conversion.KMLToLayer(args["input_kml"], args["output_folder"])
            return "KML convertido. Geodatabase criada em: {}".format(args["output_folder"])

        elif name == "delete_identical":
            out    = _resolve_out(args["input_features"], args["output"])
            fields = [f.strip() for f in args.get("fields", "Shape").split(";") if f.strip()] or ["Shape"]
            arcpy.management.CopyFeatures(args["input_features"], out)
            antes  = int(arcpy.management.GetCount(out).getOutput(0))
            arcpy.management.DeleteIdentical(out, fields)
            depois = int(arcpy.management.GetCount(out).getOutput(0))
            return "Duplicados removidos: {} → {} feições. {}".format(antes, depois, out)

        elif name == "near_analysis":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.management.CopyFeatures(args["input_features"], out)
            arcpy.analysis.Near(out, args["near_features"])
            return "Proximidade concluída (campos NEAR_DIST/NEAR_FID): {}".format(out)

        elif name == "minimum_bounding_geometry":
            out   = _resolve_out(args["input_features"], args["output"])
            gtype = args.get("geometry_type", "ENVELOPE")
            group = args.get("group_option", "ALL")
            arcpy.management.MinimumBoundingGeometry(args["input_features"], out, gtype, group)
            return "Geometria envoltória criada: {}".format(out)

        elif name == "polygon_to_line":
            out = _resolve_out(args["input_features"], args["output"])
            arcpy.management.PolygonToLine(args["input_features"], out)
            return "Polígonos convertidos em linhas: {}".format(out)

        elif name == "xy_table_to_point":
            in_tbl = args["input_table"]
            out    = _resolve_out(in_tbl, args["output"])
            epsg   = int(args.get("epsg", 4674))
            xf, yf = args["x_field"], args["y_field"]
            numeric = ("Double", "Single", "Integer", "SmallInteger", "Long", "Float", "Short")
            ftypes = {f.name: f.type for f in arcpy.ListFields(in_tbl)}
            if ftypes.get(xf) in numeric and ftypes.get(yf) in numeric:
                arcpy.management.XYTableToPoint(in_tbl, out, xf, yf,
                                                coordinate_system=arcpy.SpatialReference(epsg))
            else:
                # Coordenadas em texto (comum em CSV/Excel): converte para numérico
                # numa cópia, tratando vírgula decimal.
                tmp = arcpy.CreateUniqueName("xytbl", arcpy.env.scratchGDB)
                arcpy.management.CopyRows(in_tbl, tmp)
                arcpy.management.AddField(tmp, "XX_", "DOUBLE")
                arcpy.management.AddField(tmp, "YY_", "DOUBLE")
                arcpy.management.CalculateField(tmp, "XX_",
                    "float(str(!{}!).replace(',', '.'))".format(xf), "PYTHON3")
                arcpy.management.CalculateField(tmp, "YY_",
                    "float(str(!{}!).replace(',', '.'))".format(yf), "PYTHON3")
                arcpy.management.XYTableToPoint(tmp, out, "XX_", "YY_",
                                                coordinate_system=arcpy.SpatialReference(epsg))
                arcpy.management.Delete(tmp)
            count = int(arcpy.management.GetCount(out).getOutput(0))
            return "{} ponto(s) criado(s): {}".format(count, out)

        # ══════════════════════════════════════════════════════════════════════
        #  NOVAS FERRAMENTAS: AUTOMAÇÕES AMBIENTAIS / FUNDIÁRIAS
        # ══════════════════════════════════════════════════════════════════════

        elif name == "consultar_apf_simcar":
            car_input = args["car_input"]
            output_excel = args["output_excel"]

            # Resolve códigos CAR
            car_codes = []
            if os.path.exists(car_input) and car_input.lower().endswith((".shp", ".SHP")):
                codes, field_name, _ = _extract_car_codes_from_shape(car_input)
                car_codes = [(c, "shape") for c in codes]
            else:
                car_codes = [(car_input.strip(), "direto")]

            if not car_codes:
                return "Nenhum c\u00f3digo CAR encontrado no shapefile."

            all_rows = []
            for code, source in car_codes:
                combinado = {}
                mode = _detect_car_mode(code)
                modos = [(code, mode)] if mode else [(code, "FEDERAL"), (code, "ESTADUAL")]
                for numero, modo in modos:
                    try:
                        _, _, entries = _apf_consultar(numero, modo)
                        for e in entries:
                            e = dict(e)
                            e["__busca"] = modo
                            combinado[e["ApfNumero"]] = e
                    except Exception as ex:
                        arcpy.AddWarning("Erro ao consultar {} ({}): {}".format(numero, modo, ex))
                    time.sleep(0.5)
                for e in combinado.values():
                    all_rows.append((code, e))

            if not all_rows:
                return "Nenhuma APF encontrada para o(s) CAR(s) informado(s)."

            # Gerar Excel
            os.makedirs(os.path.dirname(os.path.abspath(output_excel)), exist_ok=True)
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "APFs por CAR"
            azul = "FF1F4E79"
            branco = XlFont(color="FFFFFFFF", bold=True)
            titulo = XlFont(color="FFFFFFFF", bold=True, size=14)
            center = XlAlign(horizontal="center", vertical="center", wrap_text=True)
            left = XlAlign(horizontal="left", vertical="center", wrap_text=True)
            thin = Side(style="thin", color="FFBFBFBF")
            brd = Border(left=thin, right=thin, top=thin, bottom=thin)

            headers = ["CAR (c\u00f3digo)", "N\u00ba APF", "Situa\u00e7\u00e3o", "Atividade", "Respons\u00e1vel",
                       "Munic\u00edpio", "Data Emiss\u00e3o", "Data Validade", "\u00daltima Atualiza\u00e7\u00e3o",
                       "N\u00ba CAR (consulta)", "Buscado por"]
            ws.merge_cells("A1:K1")
            ws["A1"] = "APFs por CAR \u2014 Consulta SEMA-MT (APF Rural)"
            ws["A1"].font = titulo
            ws["A1"].fill = PatternFill("solid", fgColor=azul)
            ws["A1"].alignment = center
            ws.row_dimensions[1].height = 28

            for c, h in enumerate(headers, start=1):
                cell = ws.cell(row=2, column=c, value=h)
                cell.font = branco
                cell.fill = PatternFill("solid", fgColor=azul)
                cell.alignment = center
                cell.border = brd
            ws.row_dimensions[2].height = 28

            keymap = ["__car", "ApfNumero", "Situacao", "Atividade", "Responsavel",
                      "Municipio", "DataEmissao", "DataValidade", "UltimaAtualizacao", "CarNumero", "__busca"]
            all_rows.sort(key=lambda t: (t[0], t[1].get("ApfNumero", "")))
            r = 3
            for car_code, e in all_rows:
                e2 = dict(e)
                e2["__car"] = car_code
                for c, k in enumerate(keymap, start=1):
                    cell = ws.cell(row=r, column=c, value=e2.get(k, ""))
                    cell.border = brd
                    cell.alignment = center if k in ("ApfNumero", "Situacao", "DataEmissao",
                                                     "DataValidade", "UltimaAtualizacao", "__busca") else left
                    if r % 2 == 1:
                        cell.fill = PatternFill("solid", fgColor="FFF2F2F2")
                r += 1

            widths = [46, 12, 14, 22, 34, 14, 13, 13, 16, 46, 12]
            for i, w in enumerate(widths, start=1):
                ws.column_dimensions[get_column_letter(i)].width = w
            ws.freeze_panes = "A3"

            wb.save(output_excel)
            return "Consulta conclu\u00edda: {} APF(s) encontrada(s). Salvo em: {}".format(len(all_rows), output_excel)

        elif name == "baixar_apf_pdf":
            car_input = args["car_input"]
            output_folder = args["output_folder"]
            os.makedirs(output_folder, exist_ok=True)

            car_codes = []
            if os.path.exists(car_input) and car_input.lower().endswith((".shp", ".SHP")):
                codes, _, _ = _extract_car_codes_from_shape(car_input)
                car_codes = codes
            else:
                car_codes = [car_input.strip()]

            if not car_codes:
                return "Nenhum c\u00f3digo CAR encontrado."

            baixados = []
            for code in car_codes:
                achou = {}
                mode = _detect_car_mode(code)
                modos = [(code, mode)] if mode else [(code, "ESTADUAL"), (code, "FEDERAL")]
                for numero, modo in modos:
                    try:
                        S, html, entries = _apf_consultar(numero, modo)
                        regulares = _apf_entradas_regular(html)
                        for i, apf, tgt in regulares:
                            if apf in achou or not tgt:
                                continue
                            # Slug do código para nome do arquivo
                            slug = re.sub(r"[^A-Za-z0-9]+", "_", code).strip("_")
                            fname = "APF_{}_{}.pdf".format(slug, apf.replace("/", "-"))
                            dest = os.path.join(output_folder, fname)
                            # Baixar PDF
                            d = {"__EVENTTARGET": tgt, "__EVENTARGUMENT": "", "__LASTFOCUS": "",
                                 "rblNumeroCar": modo, "txtNumeroSicar": numero}
                            d.update(_apf_base_fields(html))
                            rp = S.post(APF_URL, data=d, verify=False, timeout=180)
                            ct = rp.headers.get("Content-Type", "")
                            if "pdf" in ct.lower() and rp.content[:4] == b"%PDF":
                                with open(dest, "wb") as f:
                                    f.write(rp.content)
                                achou[apf] = fname
                                baixados.append(fname)
                                arcpy.AddMessage("  PDF baixado: {}".format(fname))
                    except Exception as ex:
                        arcpy.AddWarning("Erro ao baixar APF de {} ({}): {}".format(numero, modo, ex))
                    time.sleep(0.5)

            if not baixados:
                return "Nenhuma APF REGULAR encontrada para download."
            return "{} PDF(s) baixado(s) em: {}".format(len(baixados), output_folder)

        elif name == "baixar_recibo_car":
            car_input = args["car_input"]
            output_folder = args["output_folder"]
            os.makedirs(output_folder, exist_ok=True)

            # Monta a lista de códigos a processar
            codigos = []
            if os.path.exists(car_input) and car_input.lower().endswith(".shp"):
                codes, _, _ = _extract_car_codes_from_shape(car_input)
                codigos = codes
            else:
                codigos = [c.strip() for c in re.split(r"[;\n]", car_input) if c.strip()]

            if not codigos:
                return "Nenhum código/numero de CAR informado."

            baixados, falhas = [], []
            for code in codigos:
                req_id = _sema_requerimento_id(code)
                if not req_id:
                    falhas.append("{} (requerimento não encontrado)".format(code))
                    continue
                slug = re.sub(r"[^A-Za-z0-9]+", "_", str(code)).strip("_") or req_id
                dest = os.path.join(output_folder, "recibo_{}.pdf".format(slug))
                n = _download_recibo_car(req_id, dest)
                if n:
                    baixados.append(os.path.basename(dest))
                    try:
                        arcpy.AddMessage("  recibo baixado: {} ({} KB)".format(os.path.basename(dest), n // 1024))
                    except Exception:
                        pass
                else:
                    falhas.append("{} (req {} sem PDF)".format(code, req_id))
                time.sleep(0.3)

            partes = ["{} recibo(s) baixado(s) em: {}".format(len(baixados), output_folder)]
            if falhas:
                partes.append("Não baixados: " + "; ".join(falhas))
            return "\n".join(partes)

        elif name == "gerar_contexto_ambiental":
            if DocxDocument is None:
                return "Erro: biblioteca python-docx n\u00e3o instalada."

            car_shape = args["car_shape"]
            output_docx = args["output_docx"]
            recibos_folder = args.get("recibos_folder", "")

            # Ler registros do shape
            registros = _extract_car_info_from_shape(car_shape)
            if not registros:
                return "Nenhum registro encontrado no shapefile."

            data_consulta = time.strftime("%d/%m/%Y")
            dados = []

            for reg in registros:
                numest = reg.get("NUMEROESTA", reg.get("cod_imovel", ""))
                area = reg.get("AREA_HA", "")
                nome = reg.get("NOME_IMOVE", numest)

                # WFS SEMA-MT
                props = {}
                situacao = ""
                propr = ""
                try:
                    props = _sema_wfs_consulta(numest) or {}
                    sit_raw = re.sub(r"[\[\]]", "", str(props.get("SITUACAO", ""))).strip()
                    situacao = SIT_MAP.get(sit_raw, sit_raw.replace("_", " ").capitalize())
                    propr = _formata_proprietario(props.get("NOMESPROPRIETARIOS") or "")
                except Exception as ex:
                    arcpy.AddWarning("WFS SEMA erro para {}: {}".format(numest, ex))

                # APF (consulta online)
                apf_info = None
                car_federal = reg.get("CAR_FEDERA", "")
                try:
                    for numero, modo in [(numest, "ESTADUAL")] + ([(car_federal, "FEDERAL")] if car_federal else []):
                        _, _, entries = _apf_consultar(numero, modo)
                        for e in entries:
                            if e.get("Situacao", "").upper() == "REGULAR":
                                apf_info = (e["ApfNumero"], e.get("DataValidade", ""))
                                break
                        if apf_info:
                            break
                        time.sleep(0.5)
                except Exception as ex:
                    arcpy.AddWarning("APF consulta erro para {}: {}".format(numest, ex))

                # Recibos PDF
                areas_rec = []
                if recibos_folder and os.path.isdir(recibos_folder):
                    for pdf_file in os.listdir(recibos_folder):
                        if pdf_file.lower().endswith(".pdf"):
                            areas_rec = _parse_recibo_areas(os.path.join(recibos_folder, pdf_file))
                            if areas_rec:
                                break

                dados.append({
                    "nome": nome, "car": numest, "proprietario": propr,
                    "situacao": situacao, "apf": apf_info, "areas_recibo": areas_rec,
                })
                arcpy.AddMessage("  {} | {} | APF={}".format(nome, situacao, apf_info))

            # Gerar Word
            AZUL = RGBColor(0x1F, 0x4E, 0x79)
            PRETO = RGBColor(0x00, 0x00, 0x00)

            doc = DocxDocument()
            normal = doc.styles["Normal"]
            normal.font.name = "Tahoma"
            normal.font.size = Pt(11)
            NUMID = _docx_setup_bullets(doc)

            # Cabeçalho
            h = doc.add_paragraph()
            h.alignment = WD_ALIGN_PARAGRAPH.LEFT
            rh = h.add_run("CONTEXTO AMBIENTAL")
            rh.font.name = "Tahoma"
            rh.font.bold = True
            rh.font.size = Pt(14)
            rh.font.color.rgb = AZUL
            _docx_add_bottom_border(h)

            # Título
            t = doc.add_paragraph()
            t.alignment = WD_ALIGN_PARAGRAPH.CENTER
            t.paragraph_format.space_before = Pt(10)
            t.paragraph_format.space_after = Pt(8)
            rt = t.add_run("CADASTRO AMBIENTAL RURAL (CAR)")
            rt.font.bold = True
            rt.font.size = Pt(13)
            rt.font.color.rgb = PRETO

            # Lista de fazendas
            for f in dados:
                p = doc.add_paragraph()
                _docx_set_bullet(p, 0, NUMID)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(0)
                rn = p.add_run(f["nome"])
                rn.font.bold = True
                resto = " - {}".format(f["car"])
                if f["proprietario"]:
                    resto += " - {}".format(f["proprietario"])
                p.add_run(resto)

                # Documentos do recibo
                if f["areas_recibo"]:
                    cab = doc.add_paragraph()
                    _docx_set_bullet(cab, 1, NUMID)
                    cab.paragraph_format.space_before = Pt(4)
                    cab.paragraph_format.space_after = Pt(0)
                    rc = cab.add_run("Dados das \u00c1reas dos Im\u00f3veis Rurais:")
                    rc.font.bold = True
                    for documento, tipo, area in f["areas_recibo"]:
                        it = doc.add_paragraph()
                        _docx_set_bullet(it, 2, NUMID)
                        it.paragraph_format.space_after = Pt(0)
                        it.add_run("{} \u2013 {} \u2013 {} ha".format(documento, tipo, area))

                # Situação
                s = doc.add_paragraph()
                _docx_set_bullet(s, 1, NUMID)
                s.paragraph_format.space_after = Pt(0)
                rb = s.add_run("Situa\u00e7\u00e3o: ")
                rb.font.bold = True
                s.add_run("Ativo \u2013 {}.".format(f["situacao"] or "N/D"))

                # APF
                a = doc.add_paragraph()
                _docx_set_bullet(a, 1, NUMID)
                a.paragraph_format.space_after = Pt(0)
                ra = a.add_run("APF: ")
                ra.font.bold = True
                if f["apf"]:
                    a.add_run("n\u00ba {} \u2013 Regular".format(f["apf"][0]))
                else:
                    rnp = a.add_run("N\u00e3o possui.")
                    rnp.font.bold = True

            # Nota de fonte
            nota = doc.add_paragraph()
            nota.paragraph_format.space_before = Pt(16)
            rn = nota.add_run(
                "Fonte: situa\u00e7\u00e3o do CAR extra\u00edda do SIMCAR/SEMA-MT "
                "(camada Geoportal:MVW_REQUERIMENTO_ATP) e APFs da consulta p\u00fablica APF Rural \u2013 "
                "SEMA-MT, em {}.".format(data_consulta)
            )
            rn.font.size = Pt(8)
            rn.font.italic = True
            rn.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

            os.makedirs(os.path.dirname(os.path.abspath(output_docx)), exist_ok=True)
            doc.save(output_docx)
            return "Contexto ambiental gerado com {} im\u00f3vel(is): {}".format(len(dados), output_docx)

        elif name == "gerar_contexto_fundiario":
            if DocxDocument is None:
                return "Erro: biblioteca python-docx n\u00e3o instalada."
            if shp_shape is None:
                return "Erro: bibliotecas shapely/pyproj n\u00e3o instaladas."
            if pyshp is None:
                return "Erro: biblioteca pyshp n\u00e3o instalada."

            car_shape = args["car_shape"]
            output_docx = args["output_docx"]
            data_consulta = time.strftime("%d/%m/%Y")

            TO_UTM = Transformer.from_crs(4326, 31982, always_xy=True)

            def _area_ha(geom_lonlat):
                return shp_transform(lambda x, y, z=None: TO_UTM.transform(x, y), geom_lonlat).area / 10000.0

            # Ler geometrias do shapefile via pyshp (coordenadas geográficas)
            shp_path = car_shape
            if shp_path.lower().endswith(".shp"):
                shp_path_base = shp_path
            else:
                shp_path_base = shp_path + ".shp"

            reader = pyshp.Reader(shp_path_base, encoding="latin-1")
            field_names = [f[0] for f in reader.fields[1:]]
            farms = []
            for i, shape_rec in enumerate(reader.iterShapeRecords()):
                rec = dict(zip(field_names, shape_rec.record))
                geom = shp_shape(shape_rec.shape.__geo_interface__)
                nome = rec.get("NOME_IMOVE", rec.get("NUMEROESTA", rec.get("cod_imovel", "Im\u00f3vel {}".format(i + 1))))
                farms.append({"idx": i, "nome": nome, "geom": geom, "rec": rec})

            if not farms:
                return "Nenhuma fei\u00e7\u00e3o encontrada no shapefile."

            # BBOX de todos os imóveis
            all_geoms = unary_union([f["geom"] for f in farms])
            bounds = all_geoms.bounds

            # Consulta WFS INCRA
            brutos = []
            arcpy.AddMessage("  Consultando SIGEF...")
            for g, props in _incra_wfs_parcelas(SIGEF_TEMA, bounds):
                if g:
                    brutos.append(("SIGEF", g, props))
            arcpy.AddMessage("  Consultando SNCI...")
            for g, props in _incra_wfs_parcelas(SNCI_TEMA, bounds):
                if g:
                    brutos.append(("SNCI", g, props))

            arcpy.AddMessage("  {} parcelas brutas encontradas".format(len(brutos)))

            # Atribuir parcelas às fazendas
            por_fazenda = {f["idx"]: [] for f in farms}
            for sistema, g, props in brutos:
                melhor, melhor_frac = None, 0.0
                for f in farms:
                    try:
                        inter = g.intersection(f["geom"])
                        if not inter.is_empty:
                            frac = inter.area / g.area
                            if frac > melhor_frac:
                                melhor_frac, melhor = frac, f["idx"]
                    except Exception:
                        continue
                if melhor is None or melhor_frac < 0.5:
                    continue
                if sistema == "SIGEF":
                    reg = props.get("registro_matricula")
                    cert = {
                        "sistema": "SIGEF",
                        "codigo": props.get("parcela_codigo"),
                        "data_label": "Data de Aprova\u00e7\u00e3o",
                        "data": _br_data(props.get("data_aprovacao")),
                        "area": _area_ha(g),
                        "situacao": "SIGEF averbado na matr\u00edcula." if reg else "SIGEF n\u00e3o averbado na matr\u00edcula.",
                    }
                else:
                    cert = {
                        "sistema": "SNCI",
                        "codigo": props.get("num_certificacao"),
                        "data_label": "Data de Certifica\u00e7\u00e3o",
                        "data": _br_data(props.get("data_certificacao")),
                        "area": float(props.get("qtd_area_peca_tecnica") or 0),
                        "situacao": "SNCI n\u00e3o averbado na matr\u00edcula.",
                    }
                por_fazenda[melhor].append(cert)

            for idx in por_fazenda:
                por_fazenda[idx].sort(key=lambda c: (c["sistema"] != "SIGEF", c["data"]))

            n_sigef = sum(1 for idx in por_fazenda for c in por_fazenda[idx] if c["sistema"] == "SIGEF")
            n_snci = sum(1 for idx in por_fazenda for c in por_fazenda[idx] if c["sistema"] == "SNCI")
            total = n_sigef + n_snci

            # Gerar Word
            PRETO = RGBColor(0x00, 0x00, 0x00)
            doc = DocxDocument()
            normal = doc.styles["Normal"]
            normal.font.name = "Tahoma"
            normal.font.size = Pt(11)
            NUMID = _docx_setup_bullets(doc)

            h = doc.add_paragraph()
            rh = h.add_run("CONTEXTO FUNDI\u00c1RIO")
            rh.font.name = "Tahoma"
            rh.font.bold = True
            rh.font.size = Pt(14)
            rh.font.color.rgb = PRETO
            _docx_add_bottom_border(h)

            intro = doc.add_paragraph()
            intro.paragraph_format.space_before = Pt(8)
            intro.add_run("Possui ")
            rb = intro.add_run(str(total))
            rb.font.bold = True
            intro.add_run(" certifica\u00e7\u00f5es no INCRA (SIGEF e SNCI):")

            for f in farms:
                certs = por_fazenda[f["idx"]]
                if not certs:
                    continue
                area_tot = sum(c["area"] for c in certs)
                p = doc.add_paragraph()
                _docx_set_bullet(p, 0, NUMID)
                p.paragraph_format.space_before = Pt(6)
                p.paragraph_format.space_after = Pt(0)
                rn = p.add_run(f["nome"])
                rn.font.bold = True
                p.add_run(" com {} ha".format(_br_number(area_tot)))

                for c in certs:
                    sc = doc.add_paragraph()
                    _docx_set_bullet(sc, 1, NUMID)
                    sc.paragraph_format.space_after = Pt(0)
                    rc = sc.add_run("Certifica\u00e7\u00e3o ({}): ".format(c["sistema"]))
                    rc.font.bold = True
                    sc.add_run("{} - {}: {}".format(c["codigo"], c["data_label"], c["data"]))

                    ss = doc.add_paragraph()
                    _docx_set_bullet(ss, 1, NUMID)
                    ss.paragraph_format.space_after = Pt(0)
                    rs = ss.add_run("Situa\u00e7\u00e3o: ")
                    rs.font.bold = True
                    ss.add_run(c["situacao"])

            nota = doc.add_paragraph()
            nota.paragraph_format.space_before = Pt(16)
            rn = nota.add_run(
                "Fonte: Acervo Fundi\u00e1rio INCRA \u2014 camadas SIGEF (certificada_sigef_particular_mt) e "
                "SNCI (imoveiscertificados_privado_mt), por interse\u00e7\u00e3o com o per\u00edmetro de cada im\u00f3vel. "
                "\u00c1reas SIGEF calculadas da geometria certificada (UTM 22S). Consulta em {}.".format(data_consulta)
            )
            rn.font.size = Pt(8)
            rn.font.italic = True
            rn.font.color.rgb = RGBColor(0x59, 0x59, 0x59)

            os.makedirs(os.path.dirname(os.path.abspath(output_docx)), exist_ok=True)
            doc.save(output_docx)
            return "Contexto fundi\u00e1rio gerado ({} certifica\u00e7\u00f5es, {} SIGEF + {} SNCI): {}".format(
                total, n_sigef, n_snci, output_docx)

        elif name == "recortar_simcar":
            return _simcar_recorte(
                args["property_features"],
                args["output_folder"],
                recortar_tipologia=bool(args.get("recortar_tipologia", False)),
                buffer_m=float(args.get("buffer_m", SIMCAR_BUFFER_M)),
            )

        else:
            return "Ferramenta desconhecida: {}".format(name)

    except arcpy.ExecuteError:
        return "Erro ArcGIS: {}".format(arcpy.GetMessages(2))
    except Exception as e:
        return "Erro: {}".format(str(e))


# ── Loop do agente ────────────────────────────────────────────────────────────
def run_agent(api_key, history):
    if not api_key or not str(api_key).strip():
        return ("Nenhuma chave de API informada. Defina a variável de ambiente "
                "DEEPSEEK_API_KEY ou cole a chave no campo 'Chave API DeepSeek'. "
                "As ferramentas da categoria 'Utilitários' funcionam sem chave.")
    client   = OpenAI(api_key=api_key, base_url=DEEPSEEK_BASE_URL)
    messages = [{"role": "system", "content": AGENT_SYSTEM}] + history
    log      = []

    for _ in range(10):  # máximo de 10 rodadas de tool-use
        resp = client.chat.completions.create(
            model=DEEPSEEK_MODEL,
            messages=messages,
            tools=AGENT_TOOLS,
            tool_choice="auto",
            temperature=0.2,
            max_tokens=2048,
        )

        msg = resp.choices[0].message

        if msg.tool_calls:
            messages.append(msg)
            for tc in msg.tool_calls:
                fn   = tc.function.name
                args = json.loads(tc.function.arguments)
                arcpy.AddMessage("  \u2192 Executando: {}({})".format(fn, args))
                result = run_tool(fn, args)
                arcpy.AddMessage("     \u2713 {}".format(result))
                log.append("\u2022 {}({})\n  {}".format(fn, args, result))
                messages.append({
                    "role":         "tool",
                    "tool_call_id": tc.id,
                    "content":      result,
                })
        else:
            return msg.content or ""

    return "Limite de opera\u00e7\u00f5es atingido."


# ─────────────────────────────────────────────────────────────────────────────
def _p_key():
    p = arcpy.Parameter(displayName="Chave API DeepSeek",
                        name="api_key", datatype="GPString",
                        parameterType="Required", direction="Input")
    p.value = DEEPSEEK_API_KEY
    return p


class Toolbox:
    def __init__(self):
        self.label = "DeepSeek GIS"
        self.alias = "deepseekgis"
        self.tools = [
            # Assistente IA
            ChatAgente,
            # Geoprocessamento
            RecortarShape,
            GerarBuffer,
            DissolverShape,
            ProjetarShape,
            IntersectShape,
            EraseShape,
            SpatialJoinTool,
            SelecionarAtributo,
            # Tabela e geometria
            GerenciarCampos,
            CalcularGeometria,
            # Utilitários (execução direta, sem custo de IA)
            RepararGeometria,
            SelecionarPorLocalizacao,
            CruzamentoAreas,
            EstatisticasResumo,
            ExportarExcel,
            ExportarKML,
            ImportarKML,
            # Automação ambiental/fundiária
            RecortarSimcar,
            ConsultarAPF,
            BaixarAPFPDF,
            BaixarReciboCAR,
            ContextoAmbiental,
            ContextoFundiario,
        ]


# ═════════════════════════════════════════════════════════════════════════════
class ChatAgente:
    def __init__(self):
        self.label = "\U0001f4ac Chat com DeepSeek (agente GIS)"
        self.description = (
            "Converse em portugu\u00eas com a IA. Descreva o que precisa em linguagem "
            "natural e o agente encadeia as opera\u00e7\u00f5es automaticamente.\n\n"
            "Exemplos:\n"
            "  - \"Recorte C:/dados/uso.shp com C:/dados/fazenda.shp e calcule a \u00e1rea em ha\"\n"
            "  - \"Fa\u00e7a um buffer de 50 m nos rios e veja quanto invade a fazenda\"\n"
            "  - \"Consulte as APFs do shape C:/dados/car.shp e salve o Excel na mesma pasta\"\n\n"
            "Requer chave de API DeepSeek. Para continuar uma conversa, cole o conte\u00fado "
            "do par\u00e2metro de sa\u00edda 'hist\u00f3rico' no campo de hist\u00f3rico."
        )
        self.category = "1 - Assistente IA"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Mensagem",
            name="mensagem",
            datatype="GPString",
            parameterType="Required",
            direction="Input",
        )
        p1.value = (
            "Ex: Consulte as APFs do shape C:/dados/meu_car.shp e salve o Excel na mesma pasta"
        )

        p2 = arcpy.Parameter(
            displayName="Hist\u00f3rico da conversa (cole aqui para continuar)",
            name="historico",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
        )

        p3 = arcpy.Parameter(
            displayName="Resposta do agente",
            name="resposta",
            datatype="GPString",
            parameterType="Derived",
            direction="Output",
        )

        return [_p_key(), p1, p2, p3]

    def execute(self, parameters, messages):
        api_key   = parameters[0].valueAsText
        mensagem  = parameters[1].valueAsText
        historico = parameters[2].valueAsText or ""

        history = []
        if historico.strip():
            try:
                history = json.loads(historico.strip())
            except Exception:
                pass

        history.append({"role": "user", "content": mensagem})

        arcpy.AddMessage("DeepSeek pensando...\n")
        resposta = run_agent(api_key, history)

        arcpy.AddMessage("\n\u2500\u2500 Resposta \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\n")
        arcpy.AddMessage(resposta)
        arcpy.AddMessage("\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500")

        history.append({"role": "assistant", "content": resposta})
        parameters[3].value = json.dumps(history, ensure_ascii=False)


# ═════════════════════════════════════════════════════════════════════════════
class RecortarShape:
    def __init__(self):
        self.label = "Recortar Shape (Clip)"
        self.description = (
            "Recorta (Clip) uma camada usando outra como molde, mantendo apenas a "
            "parte que cai dentro da m\u00e1scara. Ex: recortar o uso do solo pelo limite "
            "da fazenda. Opcionalmente calcula a \u00e1rea em hectares no resultado."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada",  name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="M\u00e1scara",            name="mascara", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p3 = arcpy.Parameter(displayName="Sa\u00edda",              name="saida",   datatype="DEFeatureClass", parameterType="Required", direction="Output")
        p4 = arcpy.Parameter(displayName="Calcular \u00e1rea (ha) ap\u00f3s recorte?", name="calc_area", datatype="GPBoolean", parameterType="Optional", direction="Input")
        p4.value = True
        return [_p_key(), p1, p2, p3, p4]

    def execute(self, parameters, messages):
        api_key   = parameters[0].valueAsText
        entrada   = parameters[1].valueAsText
        mascara   = parameters[2].valueAsText
        saida     = parameters[3].valueAsText
        calc_area = parameters[4].value

        msg = "Recorte '{}' com '{}', salve em '{}'.".format(entrada, mascara, saida)
        if calc_area:
            msg += " Depois calcule a \u00e1rea em hectares (campo AREA_HA)."

        history = [{"role": "user", "content": msg}]
        resposta = run_agent(api_key, history)
        arcpy.AddMessage(resposta)


# ═════════════════════════════════════════════════════════════════════════════
class GerarBuffer:
    def __init__(self):
        self.label = "Gerar Buffer"
        self.description = (
            "Cria uma zona de influ\u00eancia (buffer) a uma dist\u00e2ncia definida ao redor "
            "das fei\u00e7\u00f5es. Ex: faixa de APP de 30 m ao longo de um rio. Informe a "
            "dist\u00e2ncia com a unidade (ex: '500 Meters', '1 Kilometers'). Use "
            "'Dissolver' para unir buffers sobrepostos em um s\u00f3 pol\u00edgono."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada", name="entrada",   datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Dist\u00e2ncia",         name="distancia", datatype="GPString",       parameterType="Required", direction="Input")
        p2.value = "500 Meters"
        p3 = arcpy.Parameter(displayName="Dissolver?",        name="dissolver", datatype="GPBoolean",      parameterType="Optional", direction="Input")
        p3.value = False
        p4 = arcpy.Parameter(displayName="Sa\u00edda",             name="saida",     datatype="DEFeatureClass", parameterType="Required", direction="Output")
        p5 = arcpy.Parameter(displayName="Calcular \u00e1rea ap\u00f3s buffer?", name="calc_area", datatype="GPBoolean", parameterType="Optional", direction="Input")
        p5.value = False
        return [_p_key(), p1, p2, p3, p4, p5]

    def execute(self, parameters, messages):
        api_key   = parameters[0].valueAsText
        entrada   = parameters[1].valueAsText
        distancia = parameters[2].valueAsText
        dissolve  = "ALL" if parameters[3].value else "NONE"
        saida     = parameters[4].valueAsText
        calc_area = parameters[5].value

        msg = "Buffer de '{}' em '{}', dissolve={}, salve em '{}'.".format(
            distancia, entrada, dissolve, saida)
        if calc_area:
            msg += " Depois calcule \u00e1rea em hectares."

        history = [{"role": "user", "content": msg}]
        resposta = run_agent(api_key, history)
        arcpy.AddMessage(resposta)


# ═════════════════════════════════════════════════════════════════════════════
class DissolverShape:
    def __init__(self):
        self.label = "Dissolver Shape (Dissolve)"
        self.description = (
            "Funde feições em uma só, removendo divisas internas. Deixe os campos "
            "vazios para dissolver tudo em um único polígono, ou informe um campo "
            "(ex: MUNICIPIO) para agrupar por categoria."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada",                                name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Campo(s) para dissolver (separar por ;, ou vazio)", name="campos",  datatype="GPString",       parameterType="Optional", direction="Input")
        p3 = arcpy.Parameter(displayName="Sa\u00edda",                                             name="saida",   datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [_p_key(), p1, p2, p3]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        entrada = parameters[1].valueAsText
        campos  = parameters[2].valueAsText or ""
        saida   = parameters[3].valueAsText
        history = [{"role": "user", "content": "Dissolva '{}' pelos campos [{}] e salve em '{}'.".format(entrada, campos, saida)}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class ProjetarShape:
    def __init__(self):
        self.label = "Reprojetar Shape (Project)"
        self.description = (
            "Converte a camada para outro sistema de coordenadas. Informe o nome "
            "(ex: 'SIRGAS 2000 UTM Zone 22S') ou o código EPSG (ex: 'EPSG:31982'). "
            "Para MT, as zonas UTM mais comuns são 21S (EPSG:31981) e 22S (EPSG:31982)."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada",         name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Sistema de coordenadas alvo", name="srs",    datatype="GPString",       parameterType="Required", direction="Input")
        p2.value = "SIRGAS 2000 UTM Zone 22S"
        p3 = arcpy.Parameter(displayName="Sa\u00edda",                     name="saida",   datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [_p_key(), p1, p2, p3]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        entrada = parameters[1].valueAsText
        srs     = parameters[2].valueAsText
        saida   = parameters[3].valueAsText
        history = [{"role": "user", "content": "Reprojecte '{}' para '{}' e salve em '{}'.".format(entrada, srs, saida)}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class IntersectShape:
    def __init__(self):
        self.label = "Intersectar Shapes (Intersect)"
        self.description = (
            "Calcula a sobreposição geométrica entre duas camadas, mantendo apenas a "
            "área comum e combinando os atributos de ambas. Ex: descobrir a área de "
            "Reserva Legal que coincide com determinado uso do solo."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada 1", name="entrada1", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Camada 2", name="entrada2", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p3 = arcpy.Parameter(displayName="Sa\u00edda",    name="saida",    datatype="DEFeatureClass", parameterType="Required", direction="Output")
        p4 = arcpy.Parameter(displayName="Calcular \u00e1rea ap\u00f3s interse\u00e7\u00e3o?", name="calc_area", datatype="GPBoolean", parameterType="Optional", direction="Input")
        p4.value = True
        return [_p_key(), p1, p2, p3, p4]

    def execute(self, parameters, messages):
        api_key   = parameters[0].valueAsText
        entrada1  = parameters[1].valueAsText
        entrada2  = parameters[2].valueAsText
        saida     = parameters[3].valueAsText
        calc_area = parameters[4].value
        msg = "Intersecte '{};{}' e salve em '{}'.".format(entrada1, entrada2, saida)
        if calc_area:
            msg += " Depois calcule \u00e1rea em hectares."
        history = [{"role": "user", "content": msg}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class EraseShape:
    def __init__(self):
        self.label = "Apagar \u00c1rea (Erase)"
        self.description = (
            "Recorta para FORA: remove da camada de entrada a parte que se sobrep\u00f5e "
            "\u00e0 fei\u00e7\u00e3o de apagar, mantendo o restante. Ex: retirar as APPs de dentro "
            "da \u00e1rea de uso, sobrando a \u00e1rea dispon\u00edvel."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada",  name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o a apagar",    name="erase",   datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p3 = arcpy.Parameter(displayName="Sa\u00edda",              name="saida",   datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [_p_key(), p1, p2, p3]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        entrada = parameters[1].valueAsText
        erase   = parameters[2].valueAsText
        saida   = parameters[3].valueAsText
        history = [{"role": "user", "content": "Erase de '{}' usando '{}' e salve em '{}'.".format(entrada, erase, saida)}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class GerenciarCampos:
    def __init__(self):
        self.label = "Gerenciar Tabela de Atributos"
        self.description = (
            "Adiciona, calcula ou remove campos descrevendo o que quer em português. "
            "Ex: \"Adicione um campo MUNICIPIO (texto 100) e um campo AREA_HA (double) "
            "e calcule a área em hectares\". Requer chave de API DeepSeek."
        )
        self.category = "3 - Tabela e Geometria"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Fei\u00e7\u00e3o",
            name="feature_class",
            datatype="DEFeatureClass",
            parameterType="Required",
            direction="Input",
        )
        p2 = arcpy.Parameter(
            displayName="O que fazer com a tabela?",
            name="instrucao",
            datatype="GPString",
            parameterType="Required",
            direction="Input",
        )
        p2.value = "Ex: Adicione um campo chamado 'MUNICIPIO' (texto 100), um campo 'AREA_HA' (double) e calcule a \u00e1rea em hectares"
        return [_p_key(), p1, p2]

    def execute(self, parameters, messages):
        api_key  = parameters[0].valueAsText
        fc       = parameters[1].valueAsText
        instrucao = parameters[2].valueAsText
        msg = "Na fei\u00e7\u00e3o '{}': {}".format(fc, instrucao)
        history = [{"role": "user", "content": msg}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class CalcularGeometria:
    def __init__(self):
        self.label = "Calcular \u00c1rea e Per\u00edmetro"
        self.description = (
            "Adiciona e calcula automaticamente campos de geometria geod\u00e9sica: \u00e1rea "
            "em hectares (AREA_HA) e/ou km\u00b2 (AREA_KM2) e per\u00edmetro em metros "
            "(PERIMETRO_M). C\u00e1lculo geod\u00e9sico, independente da proje\u00e7\u00e3o da camada."
        )
        self.category = "3 - Tabela e Geometria"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o",          name="fc",          datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="\u00c1rea em hectares?", name="area_ha",   datatype="GPBoolean",      parameterType="Optional", direction="Input")
        p2.value = True
        p3 = arcpy.Parameter(displayName="\u00c1rea em km\u00b2?",    name="area_km2",    datatype="GPBoolean",      parameterType="Optional", direction="Input")
        p3.value = False
        p4 = arcpy.Parameter(displayName="Per\u00edmetro em metros?", name="perim",  datatype="GPBoolean",      parameterType="Optional", direction="Input")
        p4.value = False
        return [_p_key(), p1, p2, p3, p4]

    def execute(self, parameters, messages):
        api_key  = parameters[0].valueAsText
        fc       = parameters[1].valueAsText
        area_ha  = parameters[2].value
        area_km2 = parameters[3].value
        perim    = parameters[4].value

        partes = []
        if area_ha:  partes.append("\u00e1rea em hectares (AREA_HA)")
        if area_km2: partes.append("\u00e1rea em km\u00b2 (AREA_KM2)")
        if perim:    partes.append("per\u00edmetro em metros (PERIMETRO_M)")

        msg = "Na fei\u00e7\u00e3o '{}' calcule: {}.".format(fc, ", ".join(partes))
        history = [{"role": "user", "content": msg}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class SelecionarAtributo:
    def __init__(self):
        self.label = "Selecionar por Atributo e Exportar"
        self.description = (
            "Filtra fei\u00e7\u00f5es por uma condi\u00e7\u00e3o escrita em portugu\u00eas e exporta o "
            "resultado para um novo arquivo. Ex: \"\u00e1rea maior que 500 hectares\" ou "
            "\"munic\u00edpio igual a Sinop\". Requer chave de API DeepSeek."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o de entrada",    name="entrada",  datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Condi\u00e7\u00e3o (portugu\u00eas)", name="condicao", datatype="GPString",       parameterType="Required", direction="Input")
        p2.value = "Ex: \u00e1rea maior que 500 hectares"
        p3 = arcpy.Parameter(displayName="Sa\u00edda",                name="saida",    datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [_p_key(), p1, p2, p3]

    def execute(self, parameters, messages):
        api_key  = parameters[0].valueAsText
        entrada  = parameters[1].valueAsText
        condicao = parameters[2].valueAsText
        saida    = parameters[3].valueAsText
        msg = "Selecione de '{}' onde {} e exporte para '{}'.".format(entrada, condicao, saida)
        history = [{"role": "user", "content": msg}]
        arcpy.AddMessage(run_agent(api_key, history))


# ═════════════════════════════════════════════════════════════════════════════
class SpatialJoinTool:
    def __init__(self):
        self.label = "Spatial Join (Jun\u00e7\u00e3o Espacial)"
        self.description = (
            "Transfere os atributos de uma camada para outra com base na posi\u00e7\u00e3o "
            "geogr\u00e1fica. Ex: atribuir o nome do munic\u00edpio a cada propriedade que cai "
            "dentro dele. Escolha a rela\u00e7\u00e3o espacial (INTERSECT, WITHIN, CLOSEST...)."
        )
        self.category = "2 - Geoprocessamento"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o alvo (recebe atributos)", name="alvo",   datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o de jun\u00e7\u00e3o",               name="juncao", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p3 = arcpy.Parameter(displayName="Tipo de correspond\u00eancia",        name="match",  datatype="GPString",       parameterType="Optional", direction="Input")
        p3.filter.type = "ValueList"
        p3.filter.list = ["INTERSECT", "WITHIN", "CONTAINS", "CLOSEST"]
        p3.value = "INTERSECT"
        p4 = arcpy.Parameter(displayName="Sa\u00edda", name="saida", datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [_p_key(), p1, p2, p3, p4]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        alvo    = parameters[1].valueAsText
        juncao  = parameters[2].valueAsText
        match   = parameters[3].valueAsText
        saida   = parameters[4].valueAsText
        msg = "Spatial Join de '{}' com '{}', match='{}', salve em '{}'.".format(
            alvo, juncao, match, saida)
        history = [{"role": "user", "content": msg}]
        arcpy.AddMessage(run_agent(api_key, history))


# ══════════════════════════════════════════════════════════════════════════════
#  NOVAS FERRAMENTAS: AUTOMAÇÕES AMBIENTAIS / FUNDIÁRIAS
# ══════════════════════════════════════════════════════════════════════════════

class ConsultarAPF:
    def __init__(self):
        self.label = "\U0001f4cb Consultar APF no SIMCAR"
        self.description = (
            "Consulta as Autoriza\u00e7\u00f5es Provis\u00f3rias de Funcionamento (APFs) de um ou "
            "mais CARs no portal p\u00fablico APF Rural da SEMA-MT e exporta o resultado "
            "para Excel. Aceita um shapefile do CAR (l\u00ea o campo cod_imovel/CAR_FEDERA/"
            "NUMEROESTA) ou o c\u00f3digo do CAR digitado diretamente."
        )
        self.category = "5 - Ambiental / Fundi\u00e1rio (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Shapefile do CAR (ou c\u00f3digo CAR direto)",
            name="car_input",
            datatype=["DEFeatureClass", "GPString"],
            parameterType="Required",
            direction="Input",
        )

        p2 = arcpy.Parameter(
            displayName="Excel de sa\u00edda (.xlsx)",
            name="output_excel",
            datatype="DEFile",
            parameterType="Required",
            direction="Output",
        )
        p2.filter.list = ["xlsx"]

        return [_p_key(), p1, p2]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        car_input = parameters[1].valueAsText
        output_excel = parameters[2].valueAsText

        msg = ("Consulte as APFs do CAR '{}' no portal SEMA-MT e salve o resultado "
               "no Excel '{}'.").format(car_input, output_excel)
        history = [{"role": "user", "content": msg}]
        resposta = run_agent(api_key, history)
        arcpy.AddMessage(resposta)


class BaixarAPFPDF:
    def __init__(self):
        self.label = "\U0001f4e5 Baixar PDFs de APF"
        self.description = (
            "Baixa automaticamente os PDFs das APFs com situa\u00e7\u00e3o REGULAR de um CAR "
            "no portal SEMA-MT, salvando-os em uma pasta. Aceita shapefile do CAR ou "
            "o c\u00f3digo digitado diretamente."
        )
        self.category = "5 - Ambiental / Fundi\u00e1rio (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Shapefile do CAR (ou c\u00f3digo CAR direto)",
            name="car_input",
            datatype=["DEFeatureClass", "GPString"],
            parameterType="Required",
            direction="Input",
        )

        p2 = arcpy.Parameter(
            displayName="Pasta de sa\u00edda para os PDFs",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input",
        )

        return [_p_key(), p1, p2]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        car_input = parameters[1].valueAsText
        output_folder = parameters[2].valueAsText

        msg = ("Baixe os PDFs das APFs REGULAR do CAR '{}' e salve na pasta '{}'."
               ).format(car_input, output_folder)
        history = [{"role": "user", "content": msg}]
        resposta = run_agent(api_key, history)
        arcpy.AddMessage(resposta)


class BaixarReciboCAR:
    def __init__(self):
        self.label = "\U0001f4c4 Baixar Recibo do CAR (demonstrativo)"
        self.description = (
            "Baixa o PDF do RECIBO (demonstrativo) do CAR direto do SIMCAR/SEMA-MT, "
            "sem login.\n\n"
            "Aceita, no campo de entrada:\n"
            "  - o número do requerimento (numérico), ou\n"
            "  - um ou mais CARs estaduais separados por ; (ex: MT233007/2023), ou\n"
            "  - um shapefile do CAR (lê cod_imovel/CAR_FEDERA/NUMEROESTA).\n\n"
            "Quando recebe o CAR (e não o número do requerimento), resolve o número "
            "do requerimento automaticamente pela consulta WFS da SEMA-MT. "
            "Não requer chave de API."
        )
        self.category = "5 - Ambiental / Fundiário (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Nº do requerimento, CAR(s) estadual(is) ou shapefile",
            name="car_input",
            datatype=["DEFeatureClass", "GPString"],
            parameterType="Required",
            direction="Input",
        )
        p2 = arcpy.Parameter(
            displayName="Pasta de saída para os recibos PDF",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input",
        )
        return [p1, p2]

    def execute(self, parameters, messages):
        r = run_tool("baixar_recibo_car", {
            "car_input":     parameters[0].valueAsText,
            "output_folder": parameters[1].valueAsText,
        })
        arcpy.AddMessage(r)


class ContextoAmbiental:
    def __init__(self):
        self.label = "\U0001f4c4 Contexto Ambiental (Word)"
        self.description = (
            "Gera um documento Word formatado com o contexto ambiental do(s) imóvel(is) "
            "do shapefile: situação no SIMCAR e proprietário (WFS SEMA-MT), APFs "
            "regulares e, se houver pasta de recibos PDF, as áreas declaradas no CAR."
        )
        self.category = "5 - Ambiental / Fundiário (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Shapefile do CAR",
            name="car_shape",
            datatype="DEFeatureClass",
            parameterType="Required",
            direction="Input",
        )

        p2 = arcpy.Parameter(
            displayName="Documento Word de sa\u00edda (.docx)",
            name="output_docx",
            datatype="DEFile",
            parameterType="Required",
            direction="Output",
        )
        p2.filter.list = ["docx"]

        p3 = arcpy.Parameter(
            displayName="Pasta com recibos PDF do CAR (opcional)",
            name="recibos_folder",
            datatype="DEFolder",
            parameterType="Optional",
            direction="Input",
        )

        return [_p_key(), p1, p2, p3]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        car_shape = parameters[1].valueAsText
        output_docx = parameters[2].valueAsText
        recibos_folder = parameters[3].valueAsText or ""

        msg = "Gere o contexto ambiental para o CAR em '{}' e salve em '{}'.".format(
            car_shape, output_docx)
        if recibos_folder:
            msg += " Os recibos PDF est\u00e3o em '{}'.".format(recibos_folder)
        history = [{"role": "user", "content": msg}]
        resposta = run_agent(api_key, history)
        arcpy.AddMessage(resposta)


class ContextoFundiario:
    def __init__(self):
        self.label = "\U0001f4c4 Contexto Fundi\u00e1rio (Word)"
        self.description = (
            "Gera um documento Word com o contexto fundi\u00e1rio do im\u00f3vel: consulta as "
            "certifica\u00e7\u00f5es SIGEF e SNCI do INCRA (WFS Acervo Fundi\u00e1rio) que intersectam "
            "o per\u00edmetro e lista c\u00f3digo, data e situa\u00e7\u00e3o de cada uma."
        )
        self.category = "5 - Ambiental / Fundi\u00e1rio (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Shapefile do im\u00f3vel",
            name="car_shape",
            datatype="DEFeatureClass",
            parameterType="Required",
            direction="Input",
        )

        p2 = arcpy.Parameter(
            displayName="Documento Word de sa\u00edda (.docx)",
            name="output_docx",
            datatype="DEFile",
            parameterType="Required",
            direction="Output",
        )
        p2.filter.list = ["docx"]

        return [_p_key(), p1, p2]

    def execute(self, parameters, messages):
        api_key = parameters[0].valueAsText
        car_shape = parameters[1].valueAsText
        output_docx = parameters[2].valueAsText

        msg = "Gere o contexto fundi\u00e1rio para o im\u00f3vel em '{}' e salve em '{}'.".format(
            car_shape, output_docx)
        history = [{"role": "user", "content": msg}]
        resposta = run_agent(api_key, history)
        arcpy.AddMessage(resposta)


# \u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550
#  FERRAMENTAS UTILIT\u00c1RIAS (execu\u00e7\u00e3o direta, sem custo de IA)
#  Chamam run_tool() diretamente \u2014 n\u00e3o exigem chave de API.
# \u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550\u2550

class RepararGeometria:
    def __init__(self):
        self.label = "Reparar Geometria"
        self.description = (
            "Corrige geometrias inv\u00e1lidas (auto-interse\u00e7\u00f5es, v\u00e9rtices duplicados, "
            "an\u00e9is abertos) que causam erros em Clip, Intersect, Union e c\u00e1lculo de "
            "\u00e1rea. Gera uma c\u00f3pia reparada, preservando o arquivo original.\n\n"
            "Use sempre que uma opera\u00e7\u00e3o de sobreposi\u00e7\u00e3o falhar com erro de geometria."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada", name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Sa\u00edda (c\u00f3pia reparada)", name="saida", datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [p1, p2]

    def execute(self, parameters, messages):
        r = run_tool("repair_geometry", {
            "input_features": parameters[0].valueAsText,
            "output":         parameters[1].valueAsText,
        })
        arcpy.AddMessage(r)


class SelecionarPorLocalizacao:
    def __init__(self):
        self.label = "Selecionar por Localiza\u00e7\u00e3o e Exportar"
        self.description = (
            "Seleciona as fei\u00e7\u00f5es de uma camada com base na rela\u00e7\u00e3o espacial com "
            "outra (intersecta, est\u00e1 dentro, cont\u00e9m, ou a uma dist\u00e2ncia) e exporta o "
            "resultado.\n\n"
            "Ex: exportar apenas as propriedades que intersectam uma \u00e1rea embargada, "
            "ou os pontos que est\u00e3o a at\u00e9 500 m de um rio."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de onde selecionar", name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Camada de refer\u00eancia espacial", name="ref", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p3 = arcpy.Parameter(displayName="Rela\u00e7\u00e3o espacial", name="rel", datatype="GPString", parameterType="Required", direction="Input")
        p3.filter.type = "ValueList"
        p3.filter.list = ["INTERSECT", "WITHIN_A_DISTANCE", "CONTAINS", "WITHIN", "COMPLETELY_CONTAINS", "HAVE_THEIR_CENTER_IN"]
        p3.value = "INTERSECT"
        p4 = arcpy.Parameter(displayName="Dist\u00e2ncia (s\u00f3 p/ WITHIN_A_DISTANCE, ex: 500 Meters)", name="dist", datatype="GPString", parameterType="Optional", direction="Input")
        p5 = arcpy.Parameter(displayName="Sa\u00edda", name="saida", datatype="DEFeatureClass", parameterType="Required", direction="Output")
        return [p1, p2, p3, p4, p5]

    def execute(self, parameters, messages):
        r = run_tool("select_by_location", {
            "input_features":     parameters[0].valueAsText,
            "selecting_features": parameters[1].valueAsText,
            "relationship":       parameters[2].valueAsText,
            "search_distance":    parameters[3].valueAsText or "",
            "output":             parameters[4].valueAsText,
        })
        arcpy.AddMessage(r)


class CruzamentoAreas:
    def __init__(self):
        self.label = "Cruzamento de \u00c1reas (Tabulate Intersection)"
        self.description = (
            "Cruza duas camadas e calcula a \u00c1REA (em hectares) e o PERCENTUAL de cada "
            "classe dentro de cada zona, exportando para Excel.\n\n"
            "Ex: quantos hectares de APP, Reserva Legal, uso consolidado ou "
            "desmatamento existem dentro de cada fazenda. A 'zona' \u00e9 a camada que voc\u00ea "
            "quer resumir (ex: fazendas) e a 'classe' \u00e9 o tema a cruzar (ex: uso do solo)."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Zonas (ex: fazendas/im\u00f3veis)", name="zona", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Campo(s) identificador da zona (separar por ;)", name="zona_campos", datatype="GPString", parameterType="Required", direction="Input")
        p3 = arcpy.Parameter(displayName="Classes a cruzar (ex: uso do solo)", name="classe", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p4 = arcpy.Parameter(displayName="Campo(s) de classe (separar por ;, opcional)", name="classe_campos", datatype="GPString", parameterType="Optional", direction="Input")
        p5 = arcpy.Parameter(displayName="Excel de sa\u00edda (.xlsx)", name="saida", datatype="DEFile", parameterType="Required", direction="Output")
        p5.filter.list = ["xlsx"]
        return [p1, p2, p3, p4, p5]

    def execute(self, parameters, messages):
        r = run_tool("tabulate_intersection", {
            "zone_features":  parameters[0].valueAsText,
            "zone_fields":    parameters[1].valueAsText,
            "class_features": parameters[2].valueAsText,
            "class_fields":   parameters[3].valueAsText or "",
            "output_excel":   parameters[4].valueAsText,
        })
        arcpy.AddMessage(r)


class EstatisticasResumo:
    def __init__(self):
        self.label = "Estat\u00edsticas Resumidas (para Excel)"
        self.description = (
            "Calcula estat\u00edsticas (soma, m\u00e9dia, m\u00ednimo, m\u00e1ximo, contagem) de campos "
            "num\u00e9ricos, opcionalmente agrupando por um campo de categoria, e exporta "
            "para Excel.\n\n"
            "Ex: \u00e1rea total (SUM de AREA_HA) por munic\u00edpio (campo de agrupamento). "
            "Informe os pares 'campo estat\u00edstica' separados por ; \u2014 ex: "
            "'AREA_HA SUM; AREA_HA MEAN'."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o de entrada", name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Estat\u00edsticas ('campo ESTAT' separados por ;)", name="stats", datatype="GPString", parameterType="Required", direction="Input")
        p2.value = "AREA_HA SUM; AREA_HA MEAN"
        p3 = arcpy.Parameter(displayName="Agrupar por campo (opcional)", name="case", datatype="GPString", parameterType="Optional", direction="Input")
        p4 = arcpy.Parameter(displayName="Excel de sa\u00edda (.xlsx)", name="saida", datatype="DEFile", parameterType="Required", direction="Output")
        p4.filter.list = ["xlsx"]
        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        r = run_tool("summary_statistics", {
            "input_features": parameters[0].valueAsText,
            "stat_fields":    parameters[1].valueAsText,
            "case_field":     parameters[2].valueAsText or "",
            "output_excel":   parameters[3].valueAsText,
        })
        arcpy.AddMessage(r)


class ExportarExcel:
    def __init__(self):
        self.label = "Exportar Tabela para Excel"
        self.description = (
            "Exporta a tabela de atributos de uma fei\u00e7\u00e3o (ou uma tabela) para um "
            "arquivo Excel (.xlsx), pronto para abrir e editar."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Fei\u00e7\u00e3o ou tabela de entrada", name="entrada", datatype=["DEFeatureClass", "DETable"], parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Excel de sa\u00edda (.xlsx)", name="saida", datatype="DEFile", parameterType="Required", direction="Output")
        p2.filter.list = ["xlsx"]
        return [p1, p2]

    def execute(self, parameters, messages):
        r = run_tool("table_to_excel", {
            "input_table":  parameters[0].valueAsText,
            "output_excel": parameters[1].valueAsText,
        })
        arcpy.AddMessage(r)


class ExportarKML:
    def __init__(self):
        self.label = "Exportar para KML (Google Earth)"
        self.description = (
            "Exporta uma fei\u00e7\u00e3o para um arquivo KMZ, que pode ser aberto diretamente "
            "no Google Earth para visualiza\u00e7\u00e3o e compartilhamento."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Camada de entrada", name="entrada", datatype="DEFeatureClass", parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(displayName="Arquivo KMZ de sa\u00edda (.kmz)", name="saida", datatype="DEFile", parameterType="Required", direction="Output")
        p2.filter.list = ["kmz"]
        return [p1, p2]

    def execute(self, parameters, messages):
        r = run_tool("layer_to_kml", {
            "input_features": parameters[0].valueAsText,
            "output_kmz":     parameters[1].valueAsText,
        })
        arcpy.AddMessage(r)


class ImportarKML:
    def __init__(self):
        self.label = "Importar KML/KMZ (Google Earth)"
        self.description = (
            "Converte um arquivo KML ou KMZ (ex: criado no Google Earth) em fei\u00e7\u00f5es "
            "do ArcGIS, gerando uma geodatabase dentro da pasta de sa\u00edda escolhida."
        )
        self.category = "4 - Utilit\u00e1rios"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(displayName="Arquivo KML/KMZ", name="kml", datatype="DEFile", parameterType="Required", direction="Input")
        p1.filter.list = ["kml", "kmz"]
        p2 = arcpy.Parameter(displayName="Pasta de sa\u00edda", name="pasta", datatype="DEFolder", parameterType="Required", direction="Input")
        return [p1, p2]

    def execute(self, parameters, messages):
        r = run_tool("kml_to_layer", {
            "input_kml":     parameters[0].valueAsText,
            "output_folder": parameters[1].valueAsText,
        })
        arcpy.AddMessage(r)


class RecortarSimcar:
    def __init__(self):
        self.label = "\U0001f5fa️ Recortar SIMCAR Digital (por polígono)"
        self.description = (
            "Recorta automaticamente as camadas do SIMCAR Digital (SEMA-MT) nos "
            "limites de um polígono de imóvel importado.\n\n"
            "O sistema busca cada camada no serviço da SEMA-MT (GeoServer/WFS), "
            "recorta nos limites do imóvel e grava os resultados como shapefiles "
            "DESCOMPACTADOS (não .zip) na pasta de saída.\n\n"
            "Regras aplicadas (iguais às do GeoForest):\n"
            "  - AIR e ATP recebem o próprio polígono do imóvel.\n"
            "  - Rios são recortados contra o limite expandido pelo buffer (padrão 500 m).\n"
            "  - Reservatórios e lagoas que tocam o buffer entram INTEIROS (sem corte).\n"
            "  - Nascentes são mantidas se estão no imóvel ou em um rio recortado.\n"
            "  - A TIPOLOGIA VEGETAL só é recortada se a opção for marcada (padrão: NÃO).\n\n"
            "Não requer chave de API."
        )
        self.category = "5 - Ambiental / Fundiário (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Polígono do imóvel (shapefile/feição)",
            name="property_features",
            datatype="DEFeatureClass",
            parameterType="Required",
            direction="Input",
        )
        p2 = arcpy.Parameter(
            displayName="Pasta de saída (shapefiles descompactados)",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input",
        )
        p3 = arcpy.Parameter(
            displayName="Recortar Tipologia Vegetal?",
            name="recortar_tipologia",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
        )
        p3.value = False  # desmarcado por padrão
        p4 = arcpy.Parameter(
            displayName="Buffer de proximidade (m) — rios, reservatórios, lagoas, nascentes",
            name="buffer_m",
            datatype="GPDouble",
            parameterType="Optional",
            direction="Input",
        )
        p4.value = SIMCAR_BUFFER_M  # 500 m
        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        buffer_m = parameters[3].value if parameters[3].value is not None else SIMCAR_BUFFER_M
        r = run_tool("recortar_simcar", {
            "property_features":  parameters[0].valueAsText,
            "output_folder":      parameters[1].valueAsText,
            "recortar_tipologia": bool(parameters[2].value),
            "buffer_m":           float(buffer_m),
        })
        arcpy.AddMessage(r)
