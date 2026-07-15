# -*- coding: utf-8 -*-
"""Teste de integracao completo do DeepSeekGIS no Python do ArcGIS Pro.

Executa as 40 operacoes publicadas para o agente, valida o catalogo da Python
toolbox, a chave persistida, a chamada real da API e os artefatos gerados.
Os shapefiles de origem sao somente leitura; todas as saidas vao para uma pasta
nova de teste.
"""
import argparse
import json
import os
import sys
import time
import traceback

import arcpy


ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import DeepSeekGIS_pro as ds  # noqa: E402


CAR_PADRAO = os.path.join(
    os.path.expanduser("~"), "Downloads", "CAR", "Arquivo Car Digital (9) (2)"
)
CAR_TESTE = "MT102042/2017"


def _novo_shp(pasta, nome):
    return os.path.join(pasta, nome + ".shp")


def _existe(path):
    assert os.path.exists(path), "saida ausente: {}".format(path)
    assert os.path.getsize(path) > 0, "saida vazia: {}".format(path)


def _run(resultados, name, args, check=None):
    inicio = time.time()
    resposta = ds.run_tool(name, args)
    duracao = round(time.time() - inicio, 2)
    if ds._is_error_response(resposta):
        raise AssertionError("{} falhou: {}".format(name, resposta))
    if check:
        check(resposta)
    resultados.append({"ferramenta": name, "segundos": duracao, "resultado": resposta})
    print("OK {:<32} {:>7.2f}s  {}".format(name, duracao, resposta.splitlines()[0]))
    return resposta


def _contagem(path, minimo=1):
    n = int(arcpy.management.GetCount(path).getOutput(0))
    assert n >= minimo, "{} deveria ter ao menos {} feicao(oes), tem {}".format(path, minimo, n)


def executar(args):
    arcpy.env.overwriteOutput = True
    origem = os.path.abspath(args.car)
    atp = os.path.join(origem, "ATP.shp")
    avn = os.path.join(origem, "AVN.shp")
    air = os.path.join(origem, "AIR.shp")
    for path in (atp, avn, air):
        _existe(path)

    stamp = time.strftime("%Y%m%d_%H%M%S")
    saida = os.path.abspath(os.path.join(args.saida, "integracao_" + stamp))
    os.makedirs(saida, exist_ok=False)
    gdb = arcpy.management.CreateFileGDB(saida, "teste.gdb").getOutput(0)

    resultados = []
    falhas = []
    inicio_total = time.time()

    # Catalogo e seguranca da chave.
    arcpy.ImportToolbox(os.path.join(ROOT, "DeepSeekGIS.pyt"), "deepseekgis")
    catalogo = arcpy.ListTools("*_deepseekgis")
    assert len(catalogo) == 25, "esperadas 25 ferramentas; encontradas {}".format(len(catalogo))
    assert "ConfigurarDeepSeek_deepseekgis" in catalogo
    assert ds.ConfigurarDeepSeek().getParameterInfo()[0].datatype == "String Hidden"
    key = ds._saved_api_key()
    assert key, "chave DeepSeek nao configurada no cofre local"
    assert key not in open(ds.DEEPSEEK_CONFIG_FILE, encoding="utf-8").read()
    resultados.append({"ferramenta": "catalogo_toolbox", "segundos": 0, "resultado": "25 ferramentas"})

    # Chamada real da API sem repetir a chave nos parametros.
    resposta_api = ds.run_agent(key, [{
        "role": "user",
        "content": ("Use obrigatoriamente resolve_path para salvar teste.shp na mesma "
                    "pasta de C:/dados/entrada.shp e responda com o caminho."),
    }])
    assert not ds._is_error_response(resposta_api), resposta_api
    assert "teste.shp" in resposta_api.lower()
    resultados.append({"ferramenta": "api_deepseek_real", "segundos": 0, "resultado": "tool-calling OK"})

    # Dados de trabalho (nunca altera os shapefiles originais).
    atp_work = os.path.join(gdb, "atp_work")
    avn_work = os.path.join(gdb, "avn_work")
    arcpy.management.CopyFeatures(atp, atp_work)
    arcpy.management.CopyFeatures(avn, avn_work)

    try:
        # 1-10: geoprocessamento base.
        esperado = os.path.join(os.path.dirname(atp), "teste.shp")
        _run(resultados, "resolve_path", {"reference": atp, "filename": "teste.shp"},
             lambda r: (_ for _ in ()).throw(AssertionError(r)) if os.path.normcase(r) != os.path.normcase(esperado) else None)

        clip = _novo_shp(saida, "clip")
        _run(resultados, "clip_features", {"input_features": avn, "clip_features": atp, "output": clip},
             lambda _r: (_existe(clip), _contagem(clip)))

        buffer = _novo_shp(saida, "buffer")
        _run(resultados, "buffer_features", {"input_features": atp, "output": buffer,
             "distance": "100 Meters", "dissolve": "ALL"}, lambda _r: _existe(buffer))

        dissolve = _novo_shp(saida, "dissolve")
        _run(resultados, "dissolve_features", {"input_features": avn, "output": dissolve},
             lambda _r: (_existe(dissolve), _contagem(dissolve)))

        projetado = _novo_shp(saida, "atp_31982")
        _run(resultados, "project_features", {"input_features": atp, "output": projetado,
             "out_coor_system": "EPSG:31982"},
             lambda _r: (_existe(projetado),
                         (_ for _ in ()).throw(AssertionError("EPSG incorreto"))
                         if arcpy.Describe(projetado).spatialReference.factoryCode != 31982 else None))

        inter = _novo_shp(saida, "intersect")
        _run(resultados, "intersect_features", {"input_features": atp + ";" + avn, "output": inter},
             lambda _r: (_existe(inter), _contagem(inter)))

        erase = _novo_shp(saida, "erase")
        _run(resultados, "erase_features", {"input_features": atp, "erase_features": avn,
             "output": erase}, lambda _r: _existe(erase))

        union = _novo_shp(saida, "union")
        _run(resultados, "union_features", {"input_features": atp + ";" + avn, "output": union},
             lambda _r: (_existe(union), _contagem(union)))

        merge = _novo_shp(saida, "merge")
        _run(resultados, "merge_features", {"input_features": atp + ";" + dissolve, "output": merge},
             lambda _r: (_existe(merge), _contagem(merge, 2)))

        sj = _novo_shp(saida, "spatial_join")
        _run(resultados, "spatial_join", {"target_features": atp, "join_features": avn,
             "output": sj, "match_option": "INTERSECT"}, lambda _r: (_existe(sj), _contagem(sj)))

        # 11-20: atributos, geometria e conversoes vetoriais.
        selecionado = _novo_shp(saida, "selecionado")
        _run(resultados, "select_by_attribute", {"input_features": avn, "where_clause": "1 = 1",
             "output": selecionado}, lambda _r: (_existe(selecionado), _contagem(selecionado)))
        _run(resultados, "add_field", {"feature_class": atp_work, "field_name": "TESTE",
             "field_type": "LONG"})
        _run(resultados, "calculate_field", {"feature_class": atp_work, "field_name": "TESTE",
             "expression": "7"})
        assert next(row[0] for row in arcpy.da.SearchCursor(atp_work, ["TESTE"])) == 7
        _run(resultados, "list_fields", {"feature_class": atp_work}, lambda r: assert_text(r, "TESTE"))
        _run(resultados, "get_count", {"feature_class": atp_work}, lambda r: assert_text(r, "1 fei"))
        _run(resultados, "get_info", {"feature_class": atp_work}, lambda r: assert_text(r, "Polygon"))
        _run(resultados, "calculate_geometry", {"feature_class": atp_work, "add_area_ha": True,
             "add_area_km2": True, "add_perimeter": True})
        for campo in ("AREA_HA", "AREA_KM2", "PERIMETRO"):
            assert campo in [f.name for f in arcpy.ListFields(atp_work)]

        copia = _novo_shp(saida, "copia")
        _run(resultados, "copy_features", {"input_features": avn, "output": copia},
             lambda _r: (_existe(copia), _contagem(copia, 3)))
        single = _novo_shp(saida, "single")
        _run(resultados, "multipart_to_singlepart", {"input_features": avn, "output": single},
             lambda _r: (_existe(single), _contagem(single)))
        pontos = _novo_shp(saida, "pontos")
        _run(resultados, "feature_to_point", {"input_features": avn, "output": pontos,
             "point_location": "INSIDE"}, lambda _r: (_existe(pontos), _contagem(pontos, 3)))
        _run(resultados, "add_xy_coordinates", {"feature_class": pontos})
        for campo in ("LONGITUDE", "LATITUDE"):
            assert campo in [f.name for f in arcpy.ListFields(pontos)]

        # 21-33: utilitarios de analise e arquivos.
        reparado = _novo_shp(saida, "reparado")
        _run(resultados, "repair_geometry", {"input_features": avn, "output": reparado},
             lambda _r: (_existe(reparado), _contagem(reparado)))
        sel_loc = _novo_shp(saida, "sel_local")
        _run(resultados, "select_by_location", {"input_features": avn, "selecting_features": atp,
             "relationship": "INTERSECT", "output": sel_loc},
             lambda _r: (_existe(sel_loc), _contagem(sel_loc)))
        tab_xlsx = os.path.join(saida, "tabulate.xlsx")
        _run(resultados, "tabulate_intersection", {"zone_features": atp, "zone_fields": "ID",
             "class_features": avn, "output_excel": tab_xlsx}, lambda _r: _existe(tab_xlsx))
        stats_xlsx = os.path.join(saida, "stats.xlsx")
        _run(resultados, "summary_statistics", {"input_features": avn, "stat_fields": "AREA_HA SUM",
             "output_excel": stats_xlsx}, lambda _r: _existe(stats_xlsx))
        table_xlsx = os.path.join(saida, "tabela.xlsx")
        _run(resultados, "table_to_excel", {"input_table": avn, "output_excel": table_xlsx},
             lambda _r: _existe(table_xlsx))
        kmz = os.path.join(saida, "avn.kmz")
        _run(resultados, "layer_to_kml", {"input_features": avn, "output_kmz": kmz},
             lambda _r: _existe(kmz))
        kml_folder = os.path.join(saida, "kml_importado")
        _run(resultados, "kml_to_layer", {"input_kml": kmz, "output_folder": kml_folder},
             lambda _r: (_ for _ in ()).throw(AssertionError("GDB KML ausente"))
             if not any(n.lower().endswith(".gdb") for n in os.listdir(kml_folder)) else None)
        sem_dup = _novo_shp(saida, "sem_duplicados")
        _run(resultados, "delete_identical", {"input_features": merge, "output": sem_dup,
             "fields": "Shape"}, lambda _r: (_existe(sem_dup), _contagem(sem_dup, 1)))
        near = _novo_shp(saida, "near")
        _run(resultados, "near_analysis", {"input_features": pontos, "near_features": pontos,
             "output": near}, lambda _r: (_existe(near), _contagem(near, 3)))
        mbg = _novo_shp(saida, "envoltoria")
        _run(resultados, "minimum_bounding_geometry", {"input_features": avn, "output": mbg,
             "geometry_type": "ENVELOPE", "group_option": "ALL"}, lambda _r: (_existe(mbg), _contagem(mbg)))
        linhas = _novo_shp(saida, "linhas")
        _run(resultados, "polygon_to_line", {"input_features": atp, "output": linhas},
             lambda _r: (_existe(linhas), _contagem(linhas)))
        csv_path = os.path.join(saida, "coordenadas.csv")
        with open(csv_path, "w", encoding="utf-8") as stream:
            stream.write("X,Y,NOME\n-55.5,-12.5,Ponto 1\n")
        xy = _novo_shp(saida, "xy")
        _run(resultados, "xy_table_to_point", {"input_table": csv_path, "output": xy,
             "x_field": "X", "y_field": "Y", "epsg": 4674}, lambda _r: (_existe(xy), _contagem(xy)))
        _run(resultados, "delete_field", {"feature_class": atp_work, "fields": "TESTE"})
        assert "TESTE" not in [f.name for f in arcpy.ListFields(atp_work)]

        # 34-39: servicos publicos e documentos reais.
        apf_xlsx = os.path.join(saida, "apfs.xlsx")
        _run(resultados, "consultar_apf_simcar", {"car_input": CAR_TESTE, "output_excel": apf_xlsx},
             lambda _r: _existe(apf_xlsx))
        apf_dir = os.path.join(saida, "pdf_apf")
        _run(resultados, "baixar_apf_pdf", {"car_input": CAR_TESTE, "output_folder": apf_dir},
             lambda _r: validar_pdf_em(apf_dir))
        recibo_dir = os.path.join(saida, "pdf_recibo")
        _run(resultados, "baixar_recibo_car", {"car_input": CAR_TESTE, "output_folder": recibo_dir},
             lambda _r: validar_pdf_em(recibo_dir))
        ambiental = os.path.join(saida, "contexto_ambiental.docx")
        _run(resultados, "gerar_contexto_ambiental", {"car_shape": air, "output_docx": ambiental,
             "car_code": CAR_TESTE, "recibos_folder": recibo_dir}, lambda _r: validar_docx(ambiental))
        fundiario = os.path.join(saida, "contexto_fundiario.docx")
        _run(resultados, "gerar_contexto_fundiario", {"car_shape": atp, "output_docx": fundiario},
             lambda _r: validar_docx(fundiario))

        # 40: recorte integral das 28 camadas SIMCAR.
        if not args.sem_simcar:
            simcar_base = os.path.join(saida, "simcar")
            os.makedirs(simcar_base)
            _run(resultados, "recortar_simcar", {"property_features": atp,
                 "output_folder": simcar_base, "air_identific": "TESTE-CODEX",
                 "recortar_tipologia": False, "buffer_m": 500.0},
                 lambda _r: validar_simcar(simcar_base))
        else:
            resultados.append({"ferramenta": "recortar_simcar", "segundos": 0,
                               "resultado": "PULADO POR --sem-simcar"})
    except Exception as ex:
        falhas.append({"erro": str(ex), "traceback": traceback.format_exc()})

    relatorio = {
        "inicio": stamp,
        "duracao_segundos": round(time.time() - inicio_total, 2),
        "arcgis_pro": arcpy.GetInstallInfo().get("Version"),
        "python": sys.version,
        "origem_car": origem,
        "saida": saida,
        "catalogo": sorted(catalogo),
        "resultados": resultados,
        "falhas": falhas,
    }
    report_path = os.path.join(saida, "RELATORIO_TESTES.json")
    with open(report_path, "w", encoding="utf-8") as stream:
        json.dump(relatorio, stream, ensure_ascii=False, indent=2)
    print("RELATORIO {}".format(report_path))
    if falhas:
        raise AssertionError(falhas[0]["erro"])
    assert len({r["ferramenta"] for r in resultados if r["ferramenta"] in
                {x["function"]["name"] for x in ds.AGENT_TOOLS}}) == 40
    if args.sem_simcar:
        print("39 OPERACOES PASSARAM; RECADASTRO SIMCAR FOI PULADO POR --sem-simcar")
    else:
        print("TODAS AS 40 OPERACOES E AS 25 FERRAMENTAS DA TOOLBOX PASSARAM")
    return report_path


def assert_text(text, expected):
    assert expected.lower() in str(text).lower(), "{} ausente em {}".format(expected, text)


def validar_pdf_em(folder):
    pdfs = [os.path.join(folder, n) for n in os.listdir(folder) if n.lower().endswith(".pdf")]
    assert pdfs, "nenhum PDF em {}".format(folder)
    for path in pdfs:
        with open(path, "rb") as stream:
            assert stream.read(4) == b"%PDF", "PDF invalido: {}".format(path)


def validar_docx(path):
    _existe(path)
    with open(path, "rb") as stream:
        assert stream.read(4) == b"PK\x03\x04", "DOCX invalido: {}".format(path)


def validar_simcar(base):
    pastas = [os.path.join(base, n) for n in os.listdir(base) if n.startswith("SIMCAR_Recorte_")]
    assert len(pastas) == 1, "esperada uma pasta SIMCAR, encontradas {}".format(pastas)
    folder = pastas[0]
    shps = [n for n in os.listdir(folder) if n.lower().endswith(".shp")]
    assert len(shps) == 28, "esperados 28 shapefiles SIMCAR, encontrados {}".format(len(shps))
    _existe(os.path.join(folder, "QUANTITATIVOS.xlsx"))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--car", default=CAR_PADRAO)
    parser.add_argument("--saida", required=True)
    parser.add_argument("--sem-simcar", action="store_true")
    executar(parser.parse_args())
