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
  Execute "Configurar chave DeepSeek" uma única vez. A chave fica cifrada pelo
  Windows DPAPI no perfil local do usuário. DEEPSEEK_API_KEY continua aceita
  como alternativa. As ferramentas utilitárias funcionam sem chave de API.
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
import base64
import ctypes
import json

# Função para instalar dependências do Python 3 de forma silenciosa e segura
def _install_package(package_name):
    """Instala um pacote com pip --user (sem admin). Retorna True se instalou."""
    import subprocess
    exe = os.path.join(sys.exec_prefix, "python.exe")
    if not os.path.exists(exe):
        exe = sys.executable
    try:
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        subprocess.check_call(
            [exe, "-m", "pip", "install", "--user", "--quiet", package_name],
            timeout=300, creationflags=flags)
        return True
    except Exception:
        return False

try:
    from openai import OpenAI
except ImportError:
    OpenAI = None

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

import re
import time

# requests/openpyxl podem faltar em ambientes recém-clonados: o toolbox deve
# carregar mesmo assim, e cada ferramenta que depende deles avisa na execução.
try:
    import requests
    import urllib3
    urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
except ImportError:
    requests = None

try:
    import openpyxl
    from openpyxl.styles import Font as XlFont, PatternFill, Alignment as XlAlign, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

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
# A chave pode vir da variavel de ambiente ou do cofre local do usuario. O
# arquivo local guarda somente o valor cifrado pelo Windows DPAPI e nunca deve
# ser copiado para o repositorio.
DEEPSEEK_CONFIG_DIR = os.path.join(
    os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "DeepSeekGIS"
)
DEEPSEEK_CONFIG_FILE = os.path.join(DEEPSEEK_CONFIG_DIR, "config.json")
_DEEPSEEK_DPAPI_ENTROPY = b"DeepSeekGIS-Toolbox/API-Key/v1"


class _DataBlob(ctypes.Structure):
    _fields_ = [("cbData", ctypes.c_ulong),
                ("pbData", ctypes.POINTER(ctypes.c_ubyte))]


def _blob(data):
    raw = bytes(data or b"")
    buf = ctypes.create_string_buffer(raw)
    value = _DataBlob(len(raw), ctypes.cast(buf, ctypes.POINTER(ctypes.c_ubyte)))
    value._buffer = buf
    return value


def _dpapi_protect(text):
    """Cifra texto para o usuario Windows atual usando DPAPI."""
    if os.name != "nt":
        raise RuntimeError("O armazenamento seguro da chave requer Windows.")
    source = _blob(str(text).encode("utf-8"))
    entropy = _blob(_DEEPSEEK_DPAPI_ENTROPY)
    output = _DataBlob()
    ok = ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(source), "DeepSeekGIS API key", ctypes.byref(entropy),
        None, None, 0, ctypes.byref(output)
    )
    if not ok:
        raise ctypes.WinError()
    try:
        encrypted = ctypes.string_at(output.pbData, output.cbData)
        return base64.b64encode(encrypted).decode("ascii")
    finally:
        ctypes.windll.kernel32.LocalFree(output.pbData)


def _dpapi_unprotect(encoded):
    """Decifra um valor DPAPI para o usuario Windows atual."""
    if os.name != "nt":
        return ""
    source = _blob(base64.b64decode(str(encoded).encode("ascii")))
    entropy = _blob(_DEEPSEEK_DPAPI_ENTROPY)
    output = _DataBlob()
    ok = ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(source), None, ctypes.byref(entropy), None, None, 0,
        ctypes.byref(output)
    )
    if not ok:
        raise ctypes.WinError()
    try:
        return ctypes.string_at(output.pbData, output.cbData).decode("utf-8")
    finally:
        ctypes.windll.kernel32.LocalFree(output.pbData)


def _load_deepseek_config():
    try:
        with open(DEEPSEEK_CONFIG_FILE, "r", encoding="utf-8") as stream:
            data = json.load(stream)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError, TypeError):
        return {}


def _saved_api_key():
    """Retorna a chave do ambiente ou do cofre local sem expo-la na UI."""
    env_key = str(os.environ.get("DEEPSEEK_API_KEY", "") or "").strip()
    if env_key:
        return env_key
    encrypted = _load_deepseek_config().get("api_key_dpapi", "")
    if not encrypted:
        return ""
    try:
        return _dpapi_unprotect(encrypted).strip()
    except Exception as ex:
        try:
            arcpy.AddWarning("Nao foi possivel ler a chave DeepSeek salva: {}".format(ex))
        except Exception:
            pass
        return ""


def save_deepseek_api_key(api_key):
    """Valida e salva a chave uma unica vez no perfil local do Windows."""
    key = str(api_key or "").strip()
    if not key or len(key) < 20:
        raise ValueError("Informe uma chave DeepSeek valida.")
    os.makedirs(DEEPSEEK_CONFIG_DIR, exist_ok=True)
    data = _load_deepseek_config()
    data["api_key_dpapi"] = _dpapi_protect(key)
    data["version"] = 1
    temp_path = DEEPSEEK_CONFIG_FILE + ".tmp"
    with open(temp_path, "w", encoding="utf-8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
        stream.flush()
        os.fsync(stream.fileno())
    os.replace(temp_path, DEEPSEEK_CONFIG_FILE)
    return DEEPSEEK_CONFIG_FILE


def _effective_api_key(optional_key="", persist_if_provided=True):
    key = str(optional_key or "").strip()
    if key:
        if persist_if_provided:
            save_deepseek_api_key(key)
        return key
    return _saved_api_key()


DEEPSEEK_API_KEY = _saved_api_key()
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
Para recortar as camadas do SIMCAR Digital nos limites de um imóvel (ATP/AIR), use recortar_simcar (cria a pasta SIMCAR_Recorte_<data-hora> na saída com as 28 camadas do Arquivo Modelo preenchidas + QUANTITATIVOS.xlsx; só recorta tipologia vegetal se recortar_tipologia=true).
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
                    "car_code": {"type": "string", "description": "Codigo CAR opcional quando o shapefile nao tiver NUMEROESTA/CAR_FEDERA valido"},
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
            "description": "Recorta automaticamente as camadas do SIMCAR Digital (SEMA-MT) nos limites de um polígono de imóvel (ATP/AIR), seguindo o mesmo fluxo do GeoForest-IA: cria uma pasta SIMCAR_Recorte_<data-hora> na saída com as 28 camadas do Arquivo Modelo (shapefiles descompactados com esquema oficial), preenche as camadas recortadas (AIR/ATP com um registro por lote; rios contra o buffer de 500 m; reservatórios/lagoas inteiros; nascentes dentro do imóvel ou de rio recortado; demais camadas lote a lote) e gera o relatório QUANTITATIVOS.xlsx. A camada TIPOLOGIA_VEGETAL só é recortada se recortar_tipologia=true.",
            "parameters": {
                "type": "object",
                "properties": {
                    "property_features":  {"type": "string", "description": "Polígono do imóvel — ATP ou AIR (shapefile/feature class)"},
                    "output_folder":      {"type": "string", "description": "Pasta onde a subpasta SIMCAR_Recorte_<data-hora> será criada"},
                    "recortar_tipologia": {"type": "boolean", "description": "Se true, recorta também a Tipologia Vegetal", "default": False},
                    "buffer_m":           {"type": "number", "description": "Buffer de proximidade em metros (rios/reservatórios/lagoas/nascentes)", "default": 500},
                    "air_identific":      {"type": "string", "description": "Nº de identificação da AIR (preenche o campo IDENTIFIC em todos os registros da AIR)"},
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


def _detect_car_mode(code):
    """Detecta se o codigo parece CAR Federal ou Estadual (None se nenhum)."""
    code = str(code or "").strip()
    if re.match(r'^MT-\d{7}-[A-Za-z0-9.]+$', code):
        return "FEDERAL"
    if re.match(r'^MT\d+/\d{4}$', code):
        return "ESTADUAL"
    return None


def _valid_car_codes(codes):
    out = []
    for code in codes:
        code = str(code or "").strip()
        if code and _detect_car_mode(code):
            out.append(code)
    return list(dict.fromkeys(out))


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
    return _valid_car_codes(codes), car_field, fields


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
    for f in ["NUMEROESTA", "cod_imovel", "CAR_FEDERA", "NUM_CAR", "AREA_HA",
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
            mt = (
                re.search(r'id="repeater_btnPdfApf_%d"[^>]*__doPostBack\(&#39;([^&]+)&#39;' % i, html)
                or re.search(r"id=\"repeater_btnPdfApf_%d\"[^>]*__doPostBack\('([^']+)'" % i, html)
            )
            out.append((i, apf, mt.group(1) if mt else None))
    return out


def _apf_paginas_com_regulares(S, html, modo, numero):
    """Retorna (html_da_pagina, indice, apf_numero, target_pdf) em todas as paginas."""
    out = [(html, i, apf, tgt) for i, apf, tgt in _apf_entradas_regular(html)]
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
        novos = _apf_entradas_regular(html)
        if not _apf_parse_entries(html):
            break
        out.extend((html, i, apf, tgt) for i, apf, tgt in novos)
        seen += 1
    return out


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
                # o WFS pode devolver numero, texto ou texto decimal ("123.0")
                return str(int(float(rid)))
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


def _ensure_docx_path(path):
    path = os.path.abspath(str(path or "").strip().strip('"'))
    if not path:
        raise ValueError("Informe um caminho de saida para o documento .docx.")
    if os.path.isdir(path):
        path = os.path.join(path, "contexto.docx")
    if not path.lower().endswith(".docx"):
        path += ".docx"
    return path


def _save_docx_checked(doc, output_docx):
    output_docx = _ensure_docx_path(output_docx)
    folder = os.path.dirname(output_docx)
    if folder:
        os.makedirs(folder, exist_ok=True)
    doc.save(output_docx)
    if not os.path.exists(output_docx) or os.path.getsize(output_docx) <= 0:
        raise IOError("O Word foi salvo sem arquivo valido em: {}".format(output_docx))
    return output_docx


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

# Arquivo Modelo do SIMCAR (28 shapefiles vazios com esquema DBF e .prj oficiais)
# — o MESMO usado pelo GeoForest-IA. A saída é o modelo extraído com as camadas
# recortadas preenchidas; camadas sem dados permanecem como shapefiles vazios.
try:
    _MODULE_DIR = os.path.dirname(os.path.abspath(__file__))
except NameError:
    _MODULE_DIR = os.getcwd()
SIMCAR_TEMPLATE_ZIP = os.path.join(_MODULE_DIR, "modelos", "Arquivo Modelo.zip")

# Apelidos de nomes de camada no WFS (idênticos ao discoverLayerMapping do GeoForest)
SIMCAR_TYPENAME_ALIASES = {
    "vereda":             ["simcar_d_veredas", "simcar_d_vereda"],
    "area_uso_restrito":  ["simcar_d_area_uso_restrito", "areas_uso_restrito"],
    "area_altitude_1800": ["simcar_d_area_altitude_1800", "simcar_d_altitude_1800"],
    "rio_acima_600":      ["simcar_d_rio_acima_600", "simcar_d_rio_maior_600"],
    "arlrem":             ["simcar_d_arlrem", "simcar_arld", "simcar_d_arld"],
}


def _simcar_log(s):
    try:
        arcpy.AddMessage(s)
    except Exception:
        pass


_SCRATCH_GDB_CACHE = [None]


def _scratch_gdb():
    """GDB de rascunho PRÓPRIA da sessão (criada uma vez e reutilizada).

    Não usa o arcpy.env.scratchGDB de propósito: o scratch.gdb global do
    %TEMP% é compartilhado com o ArcGIS Pro aberto e, quando está ausente,
    corrompido ou com o cache de catálogo desatualizado, qualquer ferramenta
    falha com ERROR 999999/000110 ('Create output feature class failed')."""
    if _SCRATCH_GDB_CACHE[0] and arcpy.Exists(_SCRATCH_GDB_CACHE[0]):
        return _SCRATCH_GDB_CACHE[0]
    import tempfile
    folder = tempfile.mkdtemp(prefix="deepseekgis_")
    gdb = os.path.join(folder, "scratch.gdb")
    arcpy.management.CreateFileGDB(folder, "scratch.gdb")
    _SCRATCH_GDB_CACHE[0] = gdb
    return gdb


def _simcar_capabilities_names():
    """Lista os typeNames disponíveis no WFS da SEMA-MT (GetCapabilities)."""
    params = {"service": "WFS", "version": "2.0.0", "request": "GetCapabilities",
              "authkey": SIMCAR_AUTHKEY}
    r = requests.get(SIMCAR_WFS_URL, params=params, timeout=120, verify=False)
    names = re.findall(r"<(?:wfs:)?Name>([^<]+)</(?:wfs:)?Name>", r.text)
    return [n.strip() for n in names if ":" in n]


def _simcar_resolve_typename(layer, wfs_names):
    """Resolve o nome da camada do modelo para o typeName real do WFS.
    Porte fiel do discoverLayerMapping do GeoForest-IA (candidatos diretos,
    apelidos, sufixo exato e, por último, sufixo parcial contendo 'simcar')."""
    lower = layer.lower()
    names_lc = {n.lower(): n for n in wfs_names}
    candidates = [
        "geoportal:simcar_d_%s" % lower,   # padrão das camadas SIMCAR Digital
        "geoportal:simcar_%s" % lower,
        "geoportal:simcar_car_%s" % lower,
        "geoportal:car_%s" % lower,
        "geoportal:%s" % lower,
        "semamt:simcar_d_%s" % lower,
        "semamt:simcar_%s" % lower,
        "semamt:%s" % lower,
    ]
    for alias in SIMCAR_TYPENAME_ALIASES.get(lower, []):
        candidates.append("geoportal:%s" % alias)
    for c in candidates:
        if c in names_lc:
            return names_lc[c]
    # Fallback 1: sufixo exato do typeName
    exact = {"simcar_d_%s" % lower, "simcar_%s" % lower,
             "simcar_car_%s" % lower, "car_%s" % lower, lower}
    for n_low, n in names_lc.items():
        if n_low.split(":")[-1] in exact:
            return n
    # Fallback 2: sufixo parcial _<nome> em camada 'simcar'
    for n_low, n in names_lc.items():
        suffix = n_low.split(":")[-1]
        if suffix.endswith("_%s" % lower) and "simcar" in suffix:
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


def _simcar_apply_rules(layer, shp):
    """Regras de atributo do GeoForest-IA aplicadas apos preencher a camada:
    AVN: SITUACAO='P' | ARL: AVERBACAO='NA', SITUACAO='P', IDENTIFIC sequencial |
    RESERVATORIO_ARTIFICIAL: FAIXA_APP=30."""
    regras = {
        "AVN": {"SITUACAO": "P"},
        "ARL": {"AVERBACAO": "NA", "SITUACAO": "P", "IDENTIFIC": "__seq__"},
        "RESERVATORIO_ARTIFICIAL": {"FAIXA_APP": 30},
    }
    valores = regras.get(layer)
    if not valores:
        return
    campos = {f.name.upper(): f for f in arcpy.ListFields(shp)}
    alvo = {c: v for c, v in valores.items() if c in campos}
    if not alvo:
        return
    nomes = list(alvo.keys())
    seq = 0
    with arcpy.da.UpdateCursor(shp, nomes) as cur:
        for row in cur:
            seq += 1
            novos = []
            for c in nomes:
                v = alvo[c]
                if v == "__seq__":
                    v = seq
                if campos[c].type == "String":
                    v = str(v)
                novos.append(v)
            cur.updateRow(novos)


def _simcar_area_ha(shp):
    """Soma da area geodesica (ha) das feicoes poligonais de um shapefile."""
    try:
        if arcpy.Describe(shp).shapeType != "Polygon":
            return 0.0
        total = 0.0
        with arcpy.da.SearchCursor(shp, ["SHAPE@"]) as cur:
            for (geom,) in cur:
                if geom:
                    total += geom.getArea("GEODESIC", "HECTARES")
        return total
    except Exception:
        return 0.0


def _simcar_limpar_atributos(shp, id_um=True, identific=""):
    """Zera os atributos das feicoes (o modelo pede campos nulos), define ID=1
    e, quando informado, IDENTIFIC — mesmo comportamento do AIR/ATP no GeoForest."""
    campos = [f for f in arcpy.ListFields(shp)
              if f.type not in ("OID", "Geometry")
              and f.name.lower() not in ("shape_length", "shape_area")]
    if not campos:
        return
    with arcpy.da.UpdateCursor(shp, [f.name for f in campos]) as cur:
        for row in cur:
            novos = []
            for f in campos:
                nome = f.name.upper()
                if nome == "ID" and id_um:
                    novos.append(1)
                elif nome == "IDENTIFIC" and identific:
                    novos.append(str(identific) if f.type == "String" else identific)
                else:
                    # Os DBFs do Arquivo Modelo marcam varios campos como nao
                    # nulos (por exemplo AIR.TIPO e AIR.IDENTIFIC). Gravar None
                    # neles interrompe o fluxo com "The field is not nullable".
                    if not f.isNullable:
                        if f.type == "String":
                            novos.append("")
                        elif f.type in ("Double", "Single", "Integer", "SmallInteger"):
                            novos.append(0)
                        else:
                            novos.append(f.defaultValue)
                    else:
                        novos.append(None)
            cur.updateRow(novos)


def _simcar_append_lots_to_template(lots_fc, target_shp, identific=""):
    """Insere os lotes no schema AIR/ATP preenchendo campos obrigatorios.

    Append(NO_TEST) nao consegue criar registros no AIR vazio porque TIPO e
    IDENTIFIC sao nao nulos e nao existem no poligono de entrada. O cursor de
    insercao mantem o schema oficial e fornece valores validos desde o inicio.
    """
    fields = [f for f in arcpy.ListFields(target_shp)
              if f.type not in ("OID", "Geometry")
              and f.name.lower() not in ("shape_length", "shape_area")]
    cursor_fields = ["SHAPE@"] + [f.name for f in fields]
    with arcpy.da.SearchCursor(lots_fc, ["SHAPE@"]) as source:
        with arcpy.da.InsertCursor(target_shp, cursor_fields) as target:
            for (geom,) in source:
                values = [geom]
                for field in fields:
                    name = field.name.upper()
                    if name == "ID":
                        value = 1
                    elif name == "IDENTIFIC":
                        value = str(identific or "")
                    elif field.type == "String":
                        value = ""
                    elif field.type in ("Double", "Single", "Integer", "SmallInteger"):
                        value = 0
                    else:
                        value = field.defaultValue
                    values.append(value)
                target.insertRow(values)


def _simcar_quantitativos_xlsx(caminho, resumo, area_imovel_ha, air_identific=""):
    """Gera o QUANTITATIVOS.xlsx no mesmo formato do GeoForest-IA
    (aba Resumo + aba Camadas, estilo esmeralda)."""
    if openpyxl is None:
        return False
    wb = openpyxl.Workbook()

    titulo_font = XlFont(bold=True, size=14, color="FF065F46")
    header_font = XlFont(bold=True, size=11, color="FFFFFFFF")
    header_fill = PatternFill("solid", fgColor="FF10B981")   # emerald-500
    zebra_fill = PatternFill("solid", fgColor="FFF0FDF4")    # emerald-50
    thin = Side(style="thin", color="FFD1D5DB")
    brd = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws = wb.active
    ws.title = "Resumo"
    ws.merge_cells("A1:B1")
    ws["A1"] = "Relatório Quantitativo — Recorte SIMCAR"
    ws["A1"].font = titulo_font
    ws["A1"].alignment = XlAlign(horizontal="center")

    com_dados = sum(1 for r in resumo if r["features"] > 0)
    total_feats = sum(r["features"] for r in resumo)
    dados = [
        ("Data do Processamento", time.strftime("%d/%m/%Y %H:%M:%S")),
        ("Nº Identificação AIR", air_identific or "—"),
        ("Área do Imóvel (ha)", round(float(area_imovel_ha), 4)),
        ("Sistema de Referência", "EPSG:4674 (SIRGAS 2000)"),
        ("Total de Camadas", len(resumo)),
        ("Camadas com Dados", com_dados),
        ("Total de Feições Recortadas", total_feats),
    ]
    for i, (rotulo, valor) in enumerate(dados):
        r = i + 3
        ws.cell(row=r, column=1, value=rotulo).font = XlFont(bold=True, size=11)
        ws.cell(row=r, column=2, value=valor).alignment = XlAlign(horizontal="left")
        ws.cell(row=r, column=1).border = brd
        ws.cell(row=r, column=2).border = brd
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 40

    wc = wb.create_sheet("Camadas")
    headers = ["Camada", "Origem", "Feições", "Área (ha)", "% do Imóvel", "Observações"]
    for c, h in enumerate(headers, start=1):
        cell = wc.cell(row=1, column=c, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = XlAlign(horizontal="center", vertical="center")
        cell.border = brd
    wc.row_dimensions[1].height = 24

    for i, r in enumerate(resumo):
        lin = i + 2
        pct = round(r["area_ha"] / area_imovel_ha * 100, 2) if area_imovel_ha > 0 and r["area_ha"] else 0
        obs = r.get("warning") or ("Sem dados" if r["features"] == 0 else "OK")
        valores = [r["name"],
                   "Imóvel" if r["source"] == "property" else "WFS",
                   r["features"],
                   round(r["area_ha"], 4),
                   pct,
                   obs]
        for c, v in enumerate(valores, start=1):
            cell = wc.cell(row=lin, column=c, value=v)
            cell.border = brd
            if i % 2 == 1:
                cell.fill = zebra_fill
        wc.cell(row=lin, column=3).alignment = XlAlign(horizontal="center")
        wc.cell(row=lin, column=4).number_format = "#,##0.0000"
        wc.cell(row=lin, column=5).number_format = "#,##0.00"
    for col, w in zip("ABCDEF", (28, 12, 10, 14, 14, 36)):
        wc.column_dimensions[col].width = w
    wc.auto_filter.ref = "A1:F{}".format(len(resumo) + 1)

    wb.save(caminho)
    return True


def _simcar_recorte(property_fc, output_folder, recortar_tipologia=False,
                    buffer_m=SIMCAR_BUFFER_M, air_identific=""):
    """Recorta as camadas do SIMCAR Digital seguindo EXATAMENTE o fluxo do
    GeoForest-IA (backend/simcar-clip.ts):

      1. Cria a pasta SIMCAR_Recorte_<data-hora> na saida e extrai nela o
         Arquivo Modelo (28 shapefiles vazios com esquema DBF e .prj oficiais).
      2. AIR e ATP recebem um registro POR LOTE do imovel (sem unir os lotes),
         com atributos zerados (ID=1; IDENTIFIC da AIR quando informado).
      3. Rios sao recortados contra o limite expandido pelo buffer (500 m).
      4. Reservatorios/lagoas que tocam o buffer entram INTEIROS (sem recorte).
      5. Nascentes sao mantidas se dentro do imovel OU de um rio recortado.
      6. Demais camadas sao recortadas LOTE A LOTE: feicao que cruza a divisa
         de dois lotes gera uma peca por lote, todas no mesmo shapefile.
      7. Regras de atributo: AVN SITUACAO='P'; ARL AVERBACAO='NA'/SITUACAO='P'/
         IDENTIFIC sequencial; RESERVATORIO_ARTIFICIAL FAIXA_APP=30.
      8. Camadas sem dados permanecem como shapefiles VAZIOS do modelo.
      9. Gera QUANTITATIVOS.xlsx (abas Resumo e Camadas)."""
    import zipfile

    if not os.path.exists(SIMCAR_TEMPLATE_ZIP):
        return ("Erro: Arquivo Modelo.zip nao encontrado em {}. Ele e obrigatorio "
                "para gerar a saida no padrao GeoForest (28 camadas).".format(SIMCAR_TEMPLATE_ZIP))

    # 0. Pasta de saida com o modelo extraido (shapefiles descompactados)
    stamp = time.strftime("%Y-%m-%d_%H-%M-%S")
    out_dir = os.path.join(output_folder, "SIMCAR_Recorte_{}".format(stamp))
    os.makedirs(out_dir, exist_ok=True)
    with zipfile.ZipFile(SIMCAR_TEMPLATE_ZIP) as zf:
        zf.extractall(out_dir)
    _simcar_log("Modelo extraido em: {}".format(out_dir))

    sr4674 = arcpy.SpatialReference(4674)
    scratch = _scratch_gdb()

    # 1. Imovel -> EPSG:4674 + reparo + explosao em lotes individuais
    prop_4674 = arcpy.CreateUniqueName("simcar_prop", scratch)
    arcpy.management.Project(property_fc, prop_4674, sr4674)
    try:
        arcpy.management.RepairGeometry(prop_4674, "DELETE_NULL")
    except Exception:
        pass
    lots_fc = arcpy.CreateUniqueName("simcar_lotes", scratch)
    arcpy.management.MultipartToSinglepart(prop_4674, lots_fc)
    n_lots = int(arcpy.management.GetCount(lots_fc).getOutput(0))
    if n_lots == 0:
        return "Erro: o poligono do imovel nao tem feicoes."
    # area do imovel = SOMA das areas dos lotes (sem uniao lossy)
    area_imovel_ha = 0.0
    with arcpy.da.SearchCursor(lots_fc, ["SHAPE@"]) as cur:
        for (geom,) in cur:
            if geom:
                area_imovel_ha += geom.getArea("GEODESIC", "HECTARES")
    _simcar_log("Imovel: {} lote(s), {:.4f} ha".format(n_lots, area_imovel_ha))

    resumo = []  # dicts: name, source, features, area_ha, warning

    # 2. AIR e ATP: um registro por lote, atributos zerados
    for direct in SIMCAR_DIRECT_LAYERS:
        alvo = os.path.join(out_dir, direct + ".shp")
        _simcar_append_lots_to_template(
            lots_fc, alvo,
            identific=air_identific if direct == "AIR" else "",
        )
        resumo.append({"name": direct, "source": "property", "features": n_lots,
                       "area_ha": area_imovel_ha, "warning": ""})
        _simcar_log("  [{}] {} registro(s) do imovel".format(direct, n_lots))

    # 3. Limite expandido para rios/reservatorios/lagoas/nascentes
    buffer_fc = arcpy.CreateUniqueName("simcar_buf", scratch)
    arcpy.analysis.Buffer(prop_4674, buffer_fc, "{} Meters".format(int(buffer_m)),
                          dissolve_option="ALL")
    prop_bbox = _simcar_bbox(prop_4674)
    buf_bbox = _simcar_bbox(buffer_fc)

    # 4. Capabilities do WFS
    wfs_names = _simcar_capabilities_names()
    if not wfs_names:
        return "Erro: nao foi possivel obter as camadas do WFS da SEMA-MT (GetCapabilities)."

    # 5. Camadas WFS (tipologia vegetal so se marcada; o shapefile vazio do
    #    modelo permanece na pasta em qualquer caso)
    layers = list(SIMCAR_WFS_LAYERS)
    if not recortar_tipologia:
        layers = [l for l in layers if l != SIMCAR_VEG_LAYER]

    rivers_clipped = []  # shapefiles de rio com dados (validam as nascentes)

    for layer in layers:
        alvo = os.path.join(out_dir, layer + ".shp")
        tn = _simcar_resolve_typename(layer, wfs_names)
        if not tn:
            resumo.append({"name": layer, "source": "wfs", "features": 0,
                           "area_ha": 0.0,
                           "warning": "Camada nao encontrada no WFS da SEMA-MT"})
            _simcar_log("  [{}] sem correspondencia no WFS".format(layer))
            continue

        is_river = layer in SIMCAR_RIVER_LAYERS
        is_whole = layer in SIMCAR_WHOLE_LAYERS
        is_spring = layer == SIMCAR_SPRING_LAYER
        bbox = buf_bbox if (is_river or is_whole or is_spring) else prop_bbox

        gfield = _simcar_geometry_field(tn)
        try:
            gj = _simcar_fetch_geojson(tn, gfield, bbox)
        except Exception as ex:
            resumo.append({"name": layer, "source": "wfs", "features": 0,
                           "area_ha": 0.0, "warning": "Erro WFS: {}".format(str(ex)[:100])})
            continue

        raw_fc = arcpy.CreateUniqueName("simcar_raw", scratch)
        try:
            cnt = _simcar_geojson_to_fc(gj, raw_fc)
        except Exception as ex:
            resumo.append({"name": layer, "source": "wfs", "features": 0,
                           "area_ha": 0.0, "warning": "Erro conversao: {}".format(str(ex)[:100])})
            continue
        if cnt == 0:
            resumo.append({"name": layer, "source": "wfs", "features": 0,
                           "area_ha": 0.0, "warning": ""})
            continue
        try:
            arcpy.management.RepairGeometry(raw_fc, "DELETE_NULL")
        except Exception:
            pass

        try:
            if is_whole:
                # feicoes INTEIRAS que tocam o buffer (sem recorte na divisa)
                lyr = arcpy.management.MakeFeatureLayer(
                    raw_fc, "simcar_whole_{}".format(layer.lower()))
                try:
                    arcpy.management.SelectLayerByLocation(lyr, "INTERSECT", buffer_fc)
                    arcpy.management.Append(lyr, alvo, "NO_TEST")
                finally:
                    arcpy.management.Delete(lyr)
            elif is_river:
                tmp = arcpy.CreateUniqueName("simcar_rio", scratch)
                arcpy.analysis.Clip(raw_fc, buffer_fc, tmp)
                arcpy.management.Append(tmp, alvo, "NO_TEST")
            elif is_spring:
                # pontos dentro do imovel OU dentro de rios ja recortados
                sel_base = prop_4674
                if rivers_clipped:
                    sel_base = arcpy.CreateUniqueName("simcar_springsel", scratch)
                    arcpy.management.Merge([prop_4674] + rivers_clipped, sel_base)
                lyr = arcpy.management.MakeFeatureLayer(
                    raw_fc, "simcar_spring_{}".format(layer.lower()))
                try:
                    arcpy.management.SelectLayerByLocation(lyr, "INTERSECT", sel_base)
                    arcpy.management.Append(lyr, alvo, "NO_TEST")
                finally:
                    arcpy.management.Delete(lyr)
            else:
                # recorte LOTE A LOTE: o Intersect divide as pecas na divisa dos
                # lotes (uma peca por lote, como o clipFeaturesToPolygon)
                tmp = arcpy.CreateUniqueName("simcar_clip", scratch)
                try:
                    arcpy.analysis.Intersect([raw_fc, lots_fc], tmp)
                except Exception:
                    tmp = arcpy.CreateUniqueName("simcar_clip2", scratch)
                    arcpy.analysis.Clip(raw_fc, prop_4674, tmp)
                arcpy.management.Append(tmp, alvo, "NO_TEST")
        except Exception as ex:
            resumo.append({"name": layer, "source": "wfs", "features": 0,
                           "area_ha": 0.0, "warning": "Erro recorte: {}".format(str(ex)[:100])})
            continue

        n_out = int(arcpy.management.GetCount(alvo).getOutput(0))
        if n_out > 0:
            _simcar_apply_rules(layer, alvo)
            if is_river:
                rivers_clipped.append(alvo)
            resumo.append({"name": layer, "source": "wfs", "features": n_out,
                           "area_ha": _simcar_area_ha(alvo), "warning": ""})
            _simcar_log("  [{}] {} feicao(oes) recortada(s)".format(layer, n_out))
        else:
            resumo.append({"name": layer, "source": "wfs", "features": 0,
                           "area_ha": 0.0, "warning": ""})

    # 6. QUANTITATIVOS.xlsx (identico ao do GeoForest)
    xlsx_path = os.path.join(out_dir, "QUANTITATIVOS.xlsx")
    xlsx_ok = False
    try:
        xlsx_ok = _simcar_quantitativos_xlsx(xlsx_path, resumo, area_imovel_ha, air_identific)
    except Exception as ex:
        _simcar_log("Aviso: falha ao gerar QUANTITATIVOS.xlsx: {}".format(ex))

    com_dados = sum(1 for r in resumo if r["features"] > 0)
    total_feats = sum(r["features"] for r in resumo)
    linhas = ["SIMCAR recorte concluido (fluxo GeoForest).",
              "Pasta de saida: {}".format(out_dir),
              "Imovel: {} lote(s) | {:.4f} ha".format(n_lots, area_imovel_ha),
              "Camadas com dados: {}/{} | Feicoes: {}".format(com_dados, len(resumo), total_feats),
              "Tipologia vegetal: {}".format("RECORTADA" if recortar_tipologia else "ignorada (opcao desmarcada)"),
              "Buffer de proximidade: {} m".format(int(buffer_m)),
              "Relatorio: {}".format(xlsx_path if xlsx_ok else "nao gerado (openpyxl ausente)"),
              "Camadas sem dados permanecem como shapefiles vazios do modelo.", ""]
    for r in resumo:
        st = ("{} feicao(oes)".format(r["features"]) if r["features"]
              else (r["warning"] or "sem feicoes na area"))
        linhas.append("  - {}: {}".format(r["name"], st))
    return "\n".join(linhas)


# ── Executor das ferramentas ──────────────────────────────────────────────────
def _resolve_out(reference, output):
    """Se output não tiver caminho absoluto, salva na mesma pasta da referência."""
    if os.path.isabs(output):
        return output
    folder = os.path.dirname(os.path.abspath(reference))
    return os.path.join(folder, output)


# Ferramentas que consultam serviços online (exigem a biblioteca requests)
_NETWORK_TOOLS = {
    "consultar_apf_simcar", "baixar_apf_pdf", "baixar_recibo_car",
    "gerar_contexto_ambiental", "gerar_contexto_fundiario", "recortar_simcar",
}


def run_tool(name, args):
    try:
        if name in _NETWORK_TOOLS and requests is None:
            return ("Erro: biblioteca 'requests' nao instalada no Python do ArcGIS Pro. "
                    "Instale com: python -m pip install --user requests")
        if name == "consultar_apf_simcar" and openpyxl is None:
            return ("Erro: biblioteca 'openpyxl' nao instalada no Python do ArcGIS Pro. "
                    "Instale com: python -m pip install --user openpyxl")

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
            try:
                arcpy.management.CopyFeatures(lyr, out)
            finally:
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
            try:
                arcpy.management.SelectLayerByLocation(lyr, rel, args["selecting_features"],
                                                       dist, "NEW_SELECTION")
                arcpy.management.CopyFeatures(lyr, out)
            finally:
                arcpy.management.Delete(lyr)
            count = int(arcpy.management.GetCount(out).getOutput(0))
            return "Seleção espacial exportada ({} feições): {}".format(count, out)

        elif name == "tabulate_intersection":
            output_excel = args["output_excel"]
            zone_fields  = [f.strip() for f in args["zone_fields"].split(";") if f.strip()]
            class_fields = [f.strip() for f in (args.get("class_fields") or "").split(";") if f.strip()]
            tmp = arcpy.CreateUniqueName("tabinter", _scratch_gdb())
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
            tmp = arcpy.CreateUniqueName("stats", _scratch_gdb())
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
            try:
                arcpy.conversion.LayerToKML(lyr, out)
            finally:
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
                tmp = arcpy.CreateUniqueName("xytbl", _scratch_gdb())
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
            if os.path.exists(car_input) and car_input.lower().endswith(".shp"):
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
            if os.path.exists(car_input) and car_input.lower().endswith(".shp"):
                codes, _, _ = _extract_car_codes_from_shape(car_input)
                car_codes = codes
            else:
                car_codes = [car_input.strip()]

            if not os.path.exists(car_input):
                car_codes = _valid_car_codes(car_codes)
            if not car_codes:
                return ("Nenhum codigo CAR valido encontrado. Use um shapefile com NUMEROESTA/CAR_FEDERA "
                        "ou informe diretamente um codigo como MT123456/2024 ou MT-5100000-...")

            baixados = []
            for code in car_codes:
                achou = {}
                mode = _detect_car_mode(code)
                modos = [(code, mode)] if mode else [(code, "ESTADUAL"), (code, "FEDERAL")]
                for numero, modo in modos:
                    try:
                        S, html, entries = _apf_consultar(numero, modo)
                        regulares = _apf_paginas_com_regulares(S, html, modo, numero)
                        arcpy.AddMessage("  {} APF(s) REGULAR encontrada(s) para {} ({})".format(
                            len(regulares), numero, modo))
                        for page_html, i, apf, tgt in regulares:
                            if apf in achou or not tgt:
                                continue
                            # Slug do código para nome do arquivo
                            slug = re.sub(r"[^A-Za-z0-9]+", "_", code).strip("_")
                            fname = "APF_{}_{}.pdf".format(slug, apf.replace("/", "-"))
                            dest = os.path.join(output_folder, fname)
                            # Baixar PDF
                            d = {"__EVENTTARGET": tgt, "__EVENTARGUMENT": "", "__LASTFOCUS": "",
                                 "rblNumeroCar": modo, "txtNumeroSicar": numero}
                            d.update(_apf_base_fields(page_html))
                            rp = S.post(APF_URL, data=d, verify=False, timeout=180)
                            ct = rp.headers.get("Content-Type", "")
                            if "pdf" in ct.lower() and rp.content[:4] == b"%PDF":
                                with open(dest, "wb") as f:
                                    f.write(rp.content)
                                achou[apf] = fname
                                baixados.append(fname)
                                arcpy.AddMessage("  PDF baixado: {}".format(fname))
                            else:
                                arcpy.AddWarning(
                                    "Portal nao retornou PDF para APF {}. Content-Type={}, bytes={}".format(
                                        apf, ct, len(rp.content)))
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

            if not os.path.exists(car_input):
                invalidos = [c for c in codigos if not (c.isdigit() or _detect_car_mode(c))]
                if invalidos:
                    return ("Codigo CAR/requerimento invalido: {}. Use numero de requerimento, "
                            "MT123456/2024 ou MT-5100000-...").format("; ".join(invalidos))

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
            car_code_arg = str(args.get("car_code", "") or "").strip()
            car_code_fallback = car_code_arg if _detect_car_mode(car_code_arg) else ""
            if car_code_arg and not car_code_fallback:
                return "Erro: codigo CAR invalido: {}. Use formato MT123456/2024 ou MT-5100000-...".format(car_code_arg)

            # Ler registros do shape
            registros = _extract_car_info_from_shape(car_shape)
            if not registros:
                return "Nenhum registro encontrado no shapefile."

            data_consulta = time.strftime("%d/%m/%Y")
            dados = []

            for reg in registros:
                numest = str(reg.get("NUMEROESTA", reg.get("cod_imovel", "")) or "").strip()
                car_federal = str(reg.get("CAR_FEDERA", "") or "").strip()
                if not _detect_car_mode(numest) and car_code_fallback:
                    numest = car_code_fallback
                if not _detect_car_mode(car_federal) and car_code_fallback and _detect_car_mode(car_code_fallback) == "FEDERAL":
                    car_federal = car_code_fallback
                if not _detect_car_mode(numest) and not _detect_car_mode(car_federal):
                    fields = [f.name for f in arcpy.ListFields(car_shape)]
                    return ("Erro: o shapefile nao contem codigo CAR valido. "
                            "Campos encontrados: {}. Informe o Codigo CAR opcional "
                            "ou use um shapefile com NUMEROESTA/CAR_FEDERA valido.").format(", ".join(fields))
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
                try:
                    consultas = []
                    if _detect_car_mode(numest):
                        consultas.append((numest, _detect_car_mode(numest)))
                    if car_federal and car_federal != numest and _detect_car_mode(car_federal):
                        consultas.append((car_federal, _detect_car_mode(car_federal)))
                    for numero, modo in consultas:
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

            output_docx = _save_docx_checked(doc, output_docx)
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

            output_docx = _save_docx_checked(doc, output_docx)
            return "Contexto fundi\u00e1rio gerado ({} certifica\u00e7\u00f5es, {} SIGEF + {} SNCI): {}".format(
                total, n_sigef, n_snci, output_docx)

        elif name == "recortar_simcar":
            return _simcar_recorte(
                args["property_features"],
                args["output_folder"],
                recortar_tipologia=bool(args.get("recortar_tipologia", False)),
                buffer_m=float(args.get("buffer_m", SIMCAR_BUFFER_M)),
                air_identific=str(args.get("air_identific", "") or ""),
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
        return ("Nenhuma chave de API configurada. Execute 'Configurar chave "
                "DeepSeek (uma unica vez)' ou defina DEEPSEEK_API_KEY. "
                "As ferramentas da categoria 'Utilitários' funcionam sem chave.")
    if OpenAI is None:
        return ("Dependencia 'openai' nao instalada no Python do ArcGIS Pro. "
                "Instale com: python -m pip install --user openai")
    client   = OpenAI(api_key=api_key, base_url=DEEPSEEK_BASE_URL)
    agent_system = AGENT_SYSTEM + """

Regras de sucesso de arquivo:
- Nunca diga que PDF, Word, Excel, shapefile ou KMZ foi gerado se a ferramenta retornou
  "Erro:", "Nenhum..." ou se o arquivo de saida nao foi confirmado no retorno.
- Se uma ferramenta retornar erro, repasse o erro literalmente e diga qual entrada/campo falta.
"""
    messages = [{"role": "system", "content": agent_system}] + history
    log      = []

    for _ in range(10):  # máximo de 10 rodadas de tool-use
        try:
            resp = client.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=messages,
                tools=AGENT_TOOLS,
                tool_choice="auto",
                temperature=0.2,
                max_tokens=2048,
            )
        except Exception as e:
            return ("Erro na chamada da API DeepSeek (modelo '{}'): {}. "
                    "Verifique a chave de API, o saldo da conta e a conexao "
                    "com a internet.".format(DEEPSEEK_MODEL, e))

        msg = resp.choices[0].message

        if msg.tool_calls:
            messages.append(msg)
            for tc in msg.tool_calls:
                fn = tc.function.name
                try:
                    args = json.loads(tc.function.arguments or "{}")
                except Exception:
                    args = {}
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
def _is_error_response(text):
    text = str(text or "").strip()
    error_prefixes = (
        "Erro:",
        "Erro ArcGIS:",
        "Erro na chamada da API",
        "Ferramenta desconhecida",
        "Nenhum codigo",
        "Nenhum código",
        "Nenhum registro",
        "Nenhuma fei",
        "Codigo CAR/requerimento invalido",
        "Código CAR/requerimento inválido",
    )
    return any(text.startswith(prefix) for prefix in error_prefixes)


def _emit_tool_response(text):
    if _is_error_response(text):
        arcpy.AddError(text)
        raise arcpy.ExecuteError
    arcpy.AddMessage(text)


def _emit_file_tool_response(text, output_path):
    if _is_error_response(text):
        arcpy.AddError(text)
        raise arcpy.ExecuteError
    if output_path and not os.path.exists(output_path):
        msg = "Erro: a ferramenta terminou sem criar o arquivo de saida: {}".format(output_path)
        arcpy.AddError(msg)
        raise arcpy.ExecuteError
    arcpy.AddMessage(text)


def _p_key():
    p = arcpy.Parameter(
        displayName="Chave API DeepSeek (opcional; configure uma vez)",
        name="api_key", datatype="GPStringHidden",
        parameterType="Optional", direction="Input")
    return p


class Toolbox:
    def __init__(self):
        self.label = "DeepSeek GIS"
        self.alias = "deepseekgis"
        self.tools = [
            # Assistente IA
            ConfigurarDeepSeek,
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


class ConfigurarDeepSeek:
    def __init__(self):
        self.label = "Configurar chave DeepSeek (uma unica vez)"
        self.description = (
            "Salva a chave da API para o usuario Windows atual. A chave e "
            "cifrada pelo Windows DPAPI e as demais ferramentas passam a usa-la "
            "automaticamente, sem pedir novamente."
        )
        self.category = "1 - Assistente IA"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Chave API DeepSeek",
            name="api_key", datatype="GPStringHidden",
            parameterType="Required", direction="Input")
        p2 = arcpy.Parameter(
            displayName="Testar a chave agora?",
            name="testar", datatype="GPBoolean",
            parameterType="Optional", direction="Input")
        p2.value = True
        p3 = arcpy.Parameter(
            displayName="Status",
            name="status", datatype="GPString",
            parameterType="Derived", direction="Output")
        return [p1, p2, p3]

    def execute(self, parameters, messages):
        key = str(parameters[0].valueAsText or "").strip()
        if not key.startswith("sk-") or len(key) < 20:
            raise ValueError(
                "A chave recebida nao esta no formato esperado (sk-...). "
                "Tamanho recebido: {}.".format(len(key))
            )
        status = "Chave DeepSeek salva com seguranca para este usuario do Windows."
        if bool(parameters[1].value):
            if OpenAI is None:
                raise RuntimeError("Dependencia 'openai' nao instalada.")
            client = OpenAI(api_key=key, base_url=DEEPSEEK_BASE_URL)
            # Algumas contas/chaves aceitam chat completions, mas nao permitem
            # listar /models. Valide exatamente o endpoint usado pela toolbox.
            client.chat.completions.create(
                model=DEEPSEEK_MODEL,
                messages=[{"role": "user", "content": "Responda somente OK."}],
                temperature=0,
                max_tokens=4,
            )
            status += " Conexao com a API validada."
        # So substitui a configuracao persistida depois de o teste opcional
        # passar; uma chave digitada incorretamente nao estraga a chave anterior.
        save_deepseek_api_key(key)
        parameters[2].value = status
        arcpy.AddMessage(status)


# ═════════════════════════════════════════════════════════════════════════════
class ChatAgente:
    def __init__(self):
        self.label = "Chat com DeepSeek (agente GIS)"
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
        api_key   = _effective_api_key(parameters[0].valueAsText, persist_if_provided=False)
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
        _emit_tool_response(resposta)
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
        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        entrada   = parameters[0].valueAsText
        mascara   = parameters[1].valueAsText
        saida     = parameters[2].valueAsText
        calc_area = parameters[3].value

        _emit_tool_response(run_tool("clip_features", {
            "input_features": entrada, "clip_features": mascara, "output": saida}))
        if calc_area:
            _emit_tool_response(run_tool("calculate_geometry", {
                "feature_class": saida, "add_area_ha": True}))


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
        return [p1, p2, p3, p4, p5]

    def execute(self, parameters, messages):
        entrada   = parameters[0].valueAsText
        distancia = parameters[1].valueAsText
        dissolve  = "ALL" if parameters[2].value else "NONE"
        saida     = parameters[3].valueAsText
        calc_area = parameters[4].value

        _emit_tool_response(run_tool("buffer_features", {
            "input_features": entrada, "output": saida,
            "distance": distancia, "dissolve": dissolve}))
        if calc_area:
            _emit_tool_response(run_tool("calculate_geometry", {
                "feature_class": saida, "add_area_ha": True}))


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
        return [p1, p2, p3]

    def execute(self, parameters, messages):
        _emit_tool_response(run_tool("dissolve_features", {
            "input_features":  parameters[0].valueAsText,
            "output":          parameters[2].valueAsText,
            "dissolve_fields": parameters[1].valueAsText or "",
        }))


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
        return [p1, p2, p3]

    def execute(self, parameters, messages):
        _emit_tool_response(run_tool("project_features", {
            "input_features":  parameters[0].valueAsText,
            "output":          parameters[2].valueAsText,
            "out_coor_system": parameters[1].valueAsText,
        }))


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
        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        entrada1  = parameters[0].valueAsText
        entrada2  = parameters[1].valueAsText
        saida     = parameters[2].valueAsText
        calc_area = parameters[3].value

        _emit_tool_response(run_tool("intersect_features", {
            "input_features": "{};{}".format(entrada1, entrada2), "output": saida}))
        if calc_area:
            _emit_tool_response(run_tool("calculate_geometry", {
                "feature_class": saida, "add_area_ha": True}))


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
        return [p1, p2, p3]

    def execute(self, parameters, messages):
        _emit_tool_response(run_tool("erase_features", {
            "input_features": parameters[0].valueAsText,
            "erase_features": parameters[1].valueAsText,
            "output":         parameters[2].valueAsText,
        }))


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
        api_key  = _effective_api_key(parameters[0].valueAsText, persist_if_provided=False)
        fc       = parameters[1].valueAsText
        instrucao = parameters[2].valueAsText
        msg = "Na fei\u00e7\u00e3o '{}': {}".format(fc, instrucao)
        history = [{"role": "user", "content": msg}]
        _emit_tool_response(run_agent(api_key, history))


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
        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        _emit_tool_response(run_tool("calculate_geometry", {
            "feature_class": parameters[0].valueAsText,
            "add_area_ha":   bool(parameters[1].value),
            "add_area_km2":  bool(parameters[2].value),
            "add_perimeter": bool(parameters[3].value),
        }))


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
        api_key  = _effective_api_key(parameters[0].valueAsText, persist_if_provided=False)
        entrada  = parameters[1].valueAsText
        condicao = parameters[2].valueAsText
        saida    = parameters[3].valueAsText
        msg = "Selecione de '{}' onde {} e exporte para '{}'.".format(entrada, condicao, saida)
        history = [{"role": "user", "content": msg}]
        _emit_tool_response(run_agent(api_key, history))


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
        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        _emit_tool_response(run_tool("spatial_join", {
            "target_features": parameters[0].valueAsText,
            "join_features":   parameters[1].valueAsText,
            "match_option":    parameters[2].valueAsText or "INTERSECT",
            "output":          parameters[3].valueAsText,
        }))


# ══════════════════════════════════════════════════════════════════════════════
#  NOVAS FERRAMENTAS: AUTOMAÇÕES AMBIENTAIS / FUNDIÁRIAS
# ══════════════════════════════════════════════════════════════════════════════

class ConsultarAPF:
    def __init__(self):
        self.label = "Consultar APF no SIMCAR"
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

        return [p1, p2]

    def execute(self, parameters, messages):
        _emit_tool_response(run_tool("consultar_apf_simcar", {
            "car_input":    parameters[0].valueAsText,
            "output_excel": parameters[1].valueAsText,
        }))


class BaixarAPFPDF:
    def __init__(self):
        self.label = "Baixar PDFs de APF"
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

        return [p1, p2]

    def execute(self, parameters, messages):
        car_input = parameters[0].valueAsText
        output_folder = parameters[1].valueAsText

        resposta = run_tool("baixar_apf_pdf", {
            "car_input": car_input,
            "output_folder": output_folder,
        })
        _emit_tool_response(resposta)


class BaixarReciboCAR:
    def __init__(self):
        self.label = "Baixar Recibo do CAR (demonstrativo)"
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
        _emit_tool_response(r)


class ContextoAmbiental:
    def __init__(self):
        self.label = "Contexto Ambiental (Word)"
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
            displayName="Codigo CAR opcional (se o shapefile nao tiver NUMEROESTA/CAR_FEDERA)",
            name="car_code",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
        )

        p4 = arcpy.Parameter(
            displayName="Pasta com recibos PDF do CAR (opcional)",
            name="recibos_folder",
            datatype="DEFolder",
            parameterType="Optional",
            direction="Input",
        )

        return [p1, p2, p3, p4]

    def execute(self, parameters, messages):
        car_shape = parameters[0].valueAsText
        output_docx = parameters[1].valueAsText
        car_code = parameters[2].valueAsText or ""
        recibos_folder = parameters[3].valueAsText or ""

        resposta = run_tool("gerar_contexto_ambiental", {
            "car_shape": car_shape,
            "output_docx": output_docx,
            "car_code": car_code,
            "recibos_folder": recibos_folder,
        })
        _emit_file_tool_response(resposta, output_docx)


class ContextoFundiario:
    def __init__(self):
        self.label = "Contexto Fundi\u00e1rio (Word)"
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

        return [p1, p2]

    def execute(self, parameters, messages):
        car_shape = parameters[0].valueAsText
        output_docx = parameters[1].valueAsText

        resposta = run_tool("gerar_contexto_fundiario", {
            "car_shape": car_shape,
            "output_docx": output_docx,
        })
        _emit_file_tool_response(resposta, output_docx)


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
        _emit_tool_response(r)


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
        _emit_tool_response(r)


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
        _emit_tool_response(r)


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
        _emit_tool_response(r)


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
        _emit_tool_response(r)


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
        _emit_tool_response(r)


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
        _emit_tool_response(r)


class RecortarSimcar:
    def __init__(self):
        self.label = "Recortar SIMCAR Digital (por poligono)"
        self.description = (
            "Recorta automaticamente as camadas do SIMCAR Digital (SEMA-MT) nos "
            "limites do polígono do imóvel (ATP ou AIR), seguindo EXATAMENTE o "
            "mesmo fluxo do site GeoForest-IA.\n\n"
            "Selecione o polígono e a pasta de saída: a ferramenta cria uma "
            "subpasta SIMCAR_Recorte_<data-hora> contendo as 28 camadas do "
            "Arquivo Modelo (shapefiles descompactados, com o esquema de "
            "atributos e a projeção oficiais) já preenchidas com o recorte, "
            "além do relatório QUANTITATIVOS.xlsx.\n\n"
            "Regras aplicadas (idênticas às do GeoForest):\n"
            "  - AIR e ATP recebem um registro POR LOTE do imóvel (sem unir), com "
            "atributos zerados; a AIR recebe o nº de identificação (IDENTIFIC) se informado.\n"
            "  - Rios são recortados contra o limite expandido pelo buffer (padrão 500 m).\n"
            "  - Reservatórios e lagoas que tocam o buffer entram INTEIROS (sem corte).\n"
            "  - Nascentes são mantidas se estão no imóvel ou em um rio recortado.\n"
            "  - Demais camadas são recortadas LOTE A LOTE (peça independente por lote).\n"
            "  - AVN: SITUACAO='P' | ARL: AVERBACAO='NA', SITUACAO='P', IDENTIFIC "
            "sequencial | RESERVATORIO_ARTIFICIAL: FAIXA_APP=30.\n"
            "  - Camadas sem dados permanecem como shapefiles VAZIOS do modelo.\n"
            "  - A TIPOLOGIA VEGETAL só é recortada se a opção for marcada (padrão: NÃO).\n\n"
            "Não requer chave de API."
        )
        self.category = "5 - Ambiental / Fundiário (MT)"
        self.canRunInBackground = False

    def getParameterInfo(self):
        p1 = arcpy.Parameter(
            displayName="Polígono do imóvel — ATP ou AIR (shapefile/feição)",
            name="property_features",
            datatype="DEFeatureClass",
            parameterType="Required",
            direction="Input",
        )
        p2 = arcpy.Parameter(
            displayName="Pasta de saída (será criada a subpasta SIMCAR_Recorte_<data-hora>)",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input",
        )
        p3 = arcpy.Parameter(
            displayName="Nº de identificação da AIR (opcional, preenche IDENTIFIC)",
            name="air_identific",
            datatype="GPString",
            parameterType="Optional",
            direction="Input",
        )
        p4 = arcpy.Parameter(
            displayName="Recortar Tipologia Vegetal?",
            name="recortar_tipologia",
            datatype="GPBoolean",
            parameterType="Optional",
            direction="Input",
        )
        p4.value = False  # desmarcado por padrão
        p5 = arcpy.Parameter(
            displayName="Buffer de proximidade (m) — rios, reservatórios, lagoas, nascentes",
            name="buffer_m",
            datatype="GPDouble",
            parameterType="Optional",
            direction="Input",
        )
        p5.value = SIMCAR_BUFFER_M  # 500 m
        return [p1, p2, p3, p4, p5]

    def execute(self, parameters, messages):
        buffer_m = parameters[4].value if parameters[4].value is not None else SIMCAR_BUFFER_M
        r = run_tool("recortar_simcar", {
            "property_features":  parameters[0].valueAsText,
            "output_folder":      parameters[1].valueAsText,
            "air_identific":      parameters[2].valueAsText or "",
            "recortar_tipologia": bool(parameters[3].value),
            "buffer_m":           float(buffer_m),
        })
        _emit_tool_response(r)
