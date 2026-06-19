# -*- coding: utf-8 -*-
"""
DeepSeekGIS.pyt — Wrapper de Compatibilidade para ArcGIS Pro
Descarta execução no ArcMap (Python 2) de forma limpa e sem erros.
"""

import sys
import os

if sys.version_info.major == 2:
    # No ArcMap (Python 2.7), define um Toolbox vazio para carregar sem erros no catálogo.
    class Toolbox(object):
        def __init__(self):
            self.label = "DeepSeek GIS (Somente ArcGIS Pro)"
            self.alias = "deepseekgis"
            self.tools = []
else:
    # No ArcGIS Pro (Python 3), importa dinamicamente o Toolbox real
    sys.path.append(os.path.dirname(os.path.abspath(__file__)))
    try:
        from DeepSeekGIS_pro import Toolbox
    except Exception as e:
        import arcpy
        arcpy.AddError("Erro ao carregar o toolbox DeepSeekGIS_pro: {}".format(e))
