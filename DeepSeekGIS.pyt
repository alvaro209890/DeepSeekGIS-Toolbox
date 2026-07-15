# -*- coding: utf-8 -*-
"""
DeepSeekGIS.pyt - Python toolbox entrypoint for ArcGIS Pro.

ArcGIS Pro registers Python toolbox tools from the .pyt module namespace. The
implementation lives in DeepSeekGIS_pro.py, so this entrypoint executes that
file in this module instead of only importing a Toolbox class from another
module.
"""

import os
import sys
import traceback


if sys.version_info.major == 2:
    class Toolbox(object):
        def __init__(self):
            self.label = "DeepSeek GIS (Somente ArcGIS Pro)"
            self.alias = "deepseekgis"
            self.tools = []
else:
    _HERE = os.path.dirname(os.path.abspath(__file__))
    _IMPL = os.path.join(_HERE, "DeepSeekGIS_pro.py")

    try:
        with open(_IMPL, "r", encoding="utf-8-sig") as _f:
            _code = compile(_f.read(), _IMPL, "exec")
        exec(_code, globals())
    except Exception:
        _LOAD_ERROR = traceback.format_exc()

        import arcpy

        class Toolbox(object):
            def __init__(self):
                self.label = "DeepSeek GIS"
                self.alias = "deepseekgis"
                self.tools = [ErroCarregamento]

        class ErroCarregamento(object):
            def __init__(self):
                self.label = "Diagnostico de carregamento"
                self.description = (
                    "Mostra o erro que impediu o carregamento das ferramentas "
                    "do DeepSeek GIS."
                )
                self.canRunInBackground = False

            def getParameterInfo(self):
                p = arcpy.Parameter(
                    displayName="Erro detectado",
                    name="erro_detectado",
                    datatype="GPString",
                    parameterType="Derived",
                    direction="Output",
                )
                return [p]

            def execute(self, parameters, messages):
                arcpy.AddError(_LOAD_ERROR)
                parameters[0].value = _LOAD_ERROR
