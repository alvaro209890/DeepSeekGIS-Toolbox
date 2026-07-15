# -*- coding: utf-8 -*-
"""
Teste do DeepSeekGIS fora do ArcGIS Pro.

O que testa:
  1. Import do modulo DeepSeekGIS_pro (com um stub de arcpy).
  2. Funcoes puras (deteccao de CAR, formatacao BR, resolucao de caminhos).
  3. O loop do agente (run_agent) contra a API DeepSeek REAL, usando apenas a
     ferramenta resolve_path (que nao precisa de arcpy de verdade).

Uso:
    python testes/teste_api_deepseek.py            # tudo
    python testes/teste_api_deepseek.py --offline  # pula o teste com a API

A chave e lida de .env.test na raiz do projeto (DEEPSEEK_API_KEY=...) ou da
variavel de ambiente DEEPSEEK_API_KEY. Veja TESTES.md.
"""
import os
import sys
import types

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)


def _load_env_test():
    """Carrega .env.test (KEY=VALUE por linha) sem sobrescrever o ambiente."""
    caminho = os.path.join(ROOT, ".env.test")
    if not os.path.exists(caminho):
        return
    with open(caminho, encoding="utf-8") as f:
        for linha in f:
            linha = linha.strip()
            if linha and not linha.startswith("#") and "=" in linha:
                chave, valor = linha.split("=", 1)
                os.environ.setdefault(chave.strip(), valor.strip())


def _stub_arcpy():
    """Injeta um arcpy falso, suficiente para importar o modulo e rodar as
    ferramentas que nao tocam em geoprocessamento."""
    def _print_seguro(prefixo, s):
        # o console do Windows (cp1252) pode nao aceitar setas/checks unicode
        texto = "{} {}".format(prefixo, s)
        enc = sys.stdout.encoding or "utf-8"
        print(texto.encode(enc, errors="replace").decode(enc))

    arcpy = types.ModuleType("arcpy")
    arcpy.AddMessage = lambda s: _print_seguro("[arcpy]", s)
    arcpy.AddWarning = lambda s: _print_seguro("[arcpy][aviso]", s)
    arcpy.AddError = lambda s: _print_seguro("[arcpy][ERRO]", s)

    class _ExecuteError(Exception):
        pass

    arcpy.ExecuteError = _ExecuteError
    arcpy.GetMessages = lambda *_a: ""
    arcpy.env = types.SimpleNamespace(scratchGDB="", scratchFolder="")
    arcpy.management = types.SimpleNamespace()
    arcpy.analysis = types.SimpleNamespace()
    arcpy.conversion = types.SimpleNamespace()
    arcpy.da = types.SimpleNamespace()
    sys.modules["arcpy"] = arcpy
    return arcpy


def teste_funcoes_puras(ds):
    assert ds._detect_car_mode("MT-5107065-ABC123.XYZ") == "FEDERAL"
    assert ds._detect_car_mode("MT29241/2017") == "ESTADUAL"
    assert ds._detect_car_mode("") is None
    assert ds._detect_car_mode(None) is None
    assert ds._detect_car_mode(12345) is None

    assert ds._valid_car_codes(["MT29241/2017", "lixo", "MT29241/2017", ""]) == ["MT29241/2017"]

    assert ds._br_number(1234.5, 2) == "1.234,50"
    assert ds._br_data("2023-05-09") == "09/05/2023"
    assert ds._br_data("") == ""

    saida = ds._resolve_out(os.path.join("C:", os.sep, "dados", "a.shp"), "b.shp")
    assert saida.lower().endswith(os.path.join("dados", "b.shp").lower())

    assert ds.run_tool("resolve_path", {
        "reference": "C:/dados/entrada.shp", "filename": "resultado.shp"
    }).replace("\\", "/").lower().endswith("dados/resultado.shp")

    # ferramenta desconhecida deve ser tratada como erro pelo emissor
    assert ds._is_error_response(ds.run_tool("nao_existe", {}))
    assert ds._is_error_response("Erro: qualquer coisa")
    assert ds._is_error_response("Erro ArcGIS: falhou")
    assert not ds._is_error_response("Recorte concluido: C:/x.shp")
    print("OK  1/3  funcoes puras e run_tool basico")


def teste_simcar(ds):
    """Valida o porte do fluxo do GeoForest: modelo de 28 camadas e a
    resolucao de typenames do WFS (discoverLayerMapping)."""
    import zipfile

    # Arquivo Modelo: precisa existir e ter as 28 camadas (shp/shx/dbf/prj)
    assert os.path.exists(ds.SIMCAR_TEMPLATE_ZIP), ds.SIMCAR_TEMPLATE_ZIP
    with zipfile.ZipFile(ds.SIMCAR_TEMPLATE_ZIP) as zf:
        nomes = zf.namelist()
    bases = {os.path.splitext(n)[0].upper() for n in nomes}
    todas = set(ds.SIMCAR_DIRECT_LAYERS) | set(ds.SIMCAR_WFS_LAYERS)
    faltando = todas - bases
    assert not faltando, "camadas ausentes no modelo: {}".format(faltando)
    assert len(nomes) == 112, "modelo deveria ter 112 arquivos (28 x 4)"

    # Resolucao de typenames (mesmos casos do discoverLayerMapping)
    caps = [
        "Geoportal:SIMCAR_D_AVN",
        "Geoportal:SIMCAR_D_VEREDAS",           # alias vereda -> veredas
        "Geoportal:SIMCAR_ARLD",                # alias arlrem -> simcar_arld
        "Geoportal:CAR_AREA_CONSOLIDADA",       # prefixo car_
        "semamt:simcar_d_rio_ate_10",           # namespace semamt
        "Outro:QUALQUER_SIMCAR_D_NASCENTE",     # fallback sufixo parcial
        "Geoportal:NADA_A_VER",
    ]
    r = ds._simcar_resolve_typename
    assert r("AVN", caps) == "Geoportal:SIMCAR_D_AVN"
    assert r("VEREDA", caps) == "Geoportal:SIMCAR_D_VEREDAS"
    assert r("ARLREM", caps) == "Geoportal:SIMCAR_ARLD"
    assert r("AREA_CONSOLIDADA", caps) == "Geoportal:CAR_AREA_CONSOLIDADA"
    assert r("RIO_ATE_10", caps) == "semamt:simcar_d_rio_ate_10"
    assert r("NASCENTE", caps) == "Outro:QUALQUER_SIMCAR_D_NASCENTE"
    assert r("MANGUEZAL", caps) is None
    print("OK  2/3  SIMCAR: modelo de 28 camadas e resolucao de typenames")


def teste_agente_api_real(ds, api_key):
    historico = [{
        "role": "user",
        "content": ("Use a ferramenta resolve_path para descobrir o caminho completo "
                    "para salvar 'resultado.shp' na mesma pasta de C:/dados/entrada.shp "
                    "e responda apenas com o caminho final."),
    }]
    resposta = ds.run_agent(api_key, historico)
    print("[agente] {}".format(resposta))
    assert resposta, "agente nao respondeu"
    assert not ds._is_error_response(resposta), "agente devolveu erro: {}".format(resposta)
    assert "resultado.shp" in resposta.replace("\\", "/"), resposta
    print("OK  3/3  run_agent com a API DeepSeek real (tool-calling)")


def main():
    _load_env_test()
    _stub_arcpy()

    import DeepSeekGIS_pro as ds

    print("modelo configurado: {}".format(ds.DEEPSEEK_MODEL))
    teste_funcoes_puras(ds)
    teste_simcar(ds)

    if "--offline" in sys.argv:
        print("(teste com API real pulado: --offline)")
        return

    api_key = os.environ.get("DEEPSEEK_API_KEY", "") or ds._saved_api_key()
    if not api_key:
        print("ERRO: defina DEEPSEEK_API_KEY em .env.test ou no ambiente.")
        sys.exit(1)
    teste_agente_api_real(ds, api_key)
    print("\nTODOS OS TESTES PASSARAM")


if __name__ == "__main__":
    main()
