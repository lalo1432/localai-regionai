"""Pruebas de LocalAI nacional y RegionAI. Las que necesitan los procesados reales se saltan si no existen."""
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

from localai import nacional, validate_nacional as vn  # noqa: E402
from localai.validate import Reporte  # noqa: E402


sin_datos = pytest.mark.skipif(not (nacional.PN / "catalogo_mun.csv").exists(), reason="sin procesados reales")


def test_lista_calificados():
    m = nacional.calificados()   # además valida que el estado coincida con la clave
    assert len(m) == 89 and m.clave_geo.is_unique
    assert m.cve_ent.nunique() == 23


@sin_datos
def test_municipios_son_los_del_catalogo_de_inegi():
    m, cat, cal = nacional.municipios(), nacional.catalogo_inegi(), nacional.calificados()
    assert set(m.clave_geo) == set(cat.clave_geo) and m.clave_geo.is_unique and m.cve_ent.nunique() == 32
    assert list(m.clave_geo[:89]) == list(cal.clave_geo) and list(m.municipio[:89]) == list(cal.municipio)
    assert m.calificado.sum() == 89 and m.calificado[:89].all()
    of = cat.set_index("clave_geo").nombre_oficial
    r = m[~m.calificado]
    assert (r.municipio.values == of[r.clave_geo].values).all()


def test_clave_banxico():
    ent = {8024: {"dr belisario dominguez"}, 8008: {"batopilas de manuel gomez morin"}}
    assert nacional._clave_banxico(8, "Dr. Belisario Domínguez", ent) == 8024
    assert nacional._clave_banxico(8, "Batopilas", ent) == 8008            # prefijo único
    assert nacional._clave_banxico(8, "Otro", ent) is None
    assert nacional._clave_banxico(19, "Dr. Coss", {19015: {"doctor coss"}}) == 19015
    assert nacional._clave_banxico(20, "San Juan Mixtepec - Distr. 26 -", {}) == 20209


@sin_datos
def test_centros_turisticos_estan_en_el_catalogo():
    c = nacional.centros()
    assert set(c.values()) <= set(nacional.municipios().clave_geo)
    assert not set(c) & nacional.CENTROS_VARIOS and not set(nacional.CENTROS) & set(nacional.CENTROS_RESTO)


def test_plantilla_de_formula():
    f = "=IF(E91=\"\",\"\",SUM('Económicas'!$A$2:$A$2479)*E91/$A91+E910)"
    assert vn._plantilla(f, 91, 2479) == "=IF(E<fila>=\"\",\"\",SUM('Económicas'!$A$2:$A$<fin>)*E<fila>/$A<fila>+E910)"


def test_completitud_distingue_no_publicado_de_pendiente():
    R = Reporte()
    vn._completitud(R, [("Económicas", "O9", "Bacalar remesas 2024", "sin serie en Banxico CE166"),
                        ("Económicas", "X2", "IED 2015", "IED: falta descarga manual (SE)")])
    assert sorted(r["nivel"] for r in R.rows) == ["ALERTA", "FALLA"]


def test_backtest_niveles():
    R = Reporte()
    vn._bt(R, "X", "igual", 3.492, 3.49, 0.005, "")
    vn._bt(R, "X", "distinto", 18.30, 18.00, 0.0005, "por qué")
    vn._bt(R, "X", "vacío", None, 1.0, 0.1, "por qué")
    assert [r["nivel"] for r in R.rows] == ["OK", "ALERTA", "ALERTA"]


@sin_datos
def test_remesas_a_pibm_vacio_si_falta_remesa(tmp_path):
    """Bacalar (23010) no tiene serie en Banxico: Remesas a PIBM debe quedar vacío, no 0."""
    from openpyxl import load_workbook
    from localai import build_nacional
    out = tmp_path / "L.xlsx"
    mun = nacional.municipios()
    info = build_nacional.build_localai(out, mun[mun.clave_geo.isin([15002, 23010, 1001])].reset_index(drop=True))
    ws = load_workbook(out)["Económicas"]
    r = 2 + [15002, 23010, 1001].index(23010)
    assert [ws.cell(i, 4).value for i in (2, 3, 4)] == ["Sí", "Sí", "No"]
    for y, c in info["cols"]["eRP"].items():
        f = ws.cell(r, c).value
        assert f.startswith('=IF(') and '=""' in f
        assert ws.cell(r, info["cols"]["eR"][y]).value is None


@sin_datos
def test_regionai_trae_todas_las_entidades(tmp_path):
    from openpyxl import load_workbook
    from localai import build_nacional
    out = tmp_path / "R.xlsx"
    build_nacional.build_regionai(out)
    R = Reporte()
    vn._entidades(R, out)
    assert [r["nivel"] for r in R.rows] == ["OK"]
    wb = load_workbook(out)
    wb["Económicas"].delete_rows(20)        # si falta un estado, debe ser FALLA
    wb.save(out)
    R = Reporte()
    vn._entidades(R, out)
    assert [r["nivel"] for r in R.rows] == ["FALLA"]


@sin_datos
def test_eic_muestra_insuficiente_queda_vacia():
    """INEGI marca '**' a 7 municipios y rellena con ceros: no deben entrar como dato."""
    e = nacional.load("eic2025.csv")
    e = e[e.nivel == "mun"].pivot(index="clave", columns="indicador", values="valor")
    assert (e.escolaridad.dropna() > 0).all() and (e.internet.dropna() > 0).any()
    assert e.loc[7125, ["escolaridad", "internet", "doctorado"]].isna().all() and e.poblacion_eic[7125] == 10579


def test_celda_vacia_del_motor_es_none():
    class XlEmpty:
        def __str__(self):
            return "empty"
    R = {("H", "A1"): XlEmpty(), ("H", "A2"): "", ("H", "A3"): float("nan"), ("H", "A4"): 0, ("H", "A5"): "Medio"}
    assert [vn._v(R, "H", f"A{i}") for i in range(1, 7)] == [None, None, None, 0, "Medio", None]


@sin_datos
def test_claves_imss_cubren_a_los_calificados():
    k = nacional.imss_claves()
    con = k.dropna(subset=["clave_geo"])
    assert set(nacional.calificados().clave_geo) <= set(con.clave_geo)
    assert (con.clave_geo // 1000 == con.cve_entidad).all()                         # la clave cae en su estado
    assert not k.duplicated(["cve_entidad", "cve_municipio"]).any()
    assert k[k.cve_entidad == 9].clave_geo.isna().all()                             # CDMX viene sin alcaldía
    y44 = k[k.cve_municipio == "Y44"].set_index("cve_entidad").clave_geo            # clave repetida en dos estados
    assert y44[21] == 21114 and y44[26] == 26070


def _asg(p, lineas):
    import gzip

    enc = "cve_delegacion|cve_entidad|cve_municipio|ta|ta_sal|masa_sal_ta|masa_sal_tpc"
    p.write_bytes(gzip.compress("\n".join([enc, *lineas, ""]).encode("latin-1")))
    return p


def test_imss_sumas(tmp_path):
    L = ["15|15|C19|10|8|800.5|0", "15|15|C19|5|2|199.5|0", "9|9|NA|7|7|700|0"]
    s = nacional._imss_sumas(_asg(tmp_path / "a.csv.gz", L)).set_index(["cve_entidad", "cve_municipio"])
    assert list(s.loc[(15, "C19")]) == [15, 10, 1000.0, 0] and s.loc[(9, "")].ta == 7
    # final repetido tras un renglón cortado (caso real de diciembre de 2022): se ignora
    s = nacional._imss_sumas(_asg(tmp_path / "b.csv.gz", L + ["|7|700", *L[1:]])).set_index(["cve_entidad", "cve_municipio"])
    assert s.loc[(15, "C19")].ta == 15 and s.loc[(9, "")].ta == 7 and (s.repetidos == 2).all()
    # cualquier otro daño no se usa
    with pytest.raises(ValueError, match="dañado"):
        nacional._imss_sumas(_asg(tmp_path / "c.csv.gz", L + ["|7|700", "9|9|NA|1|1|1|0"]))


@pytest.mark.parametrize("html,codigo,esperado", [
    ('href="https://datos.imss.gob.mx/a/asg-2026-11-30.csv" href="https://datos.imss.gob.mx/a/asg-2026-12-31.csv"', 200,
     "https://datos.imss.gob.mx/a/asg-2026-12-31.csv"),
    ('href="https://datos.imss.gob.mx/a/asg-2026-11-30.csv"', 200, None), ("", 404, None), ("<html>otra cosa", 200, "error")])
def test_imss_encuentra_diciembre(monkeypatch, html, codigo, esperado):
    import requests

    from localai import ediciones

    class R:
        status_code, text, ok = codigo, html, codigo < 400
    monkeypatch.setattr(ediciones, "IMSS_ESPERA", 0)
    monkeypatch.setattr(requests, "get", lambda *a, **k: R)
    if esperado == "error":
        with pytest.raises(RuntimeError):
            ediciones.imss_diciembre(2026)
    else:
        assert ediciones.imss_diciembre(2026) == esperado


@pytest.mark.parametrize("comprimido", [True, False])
def test_fetch_gz_reintenta_y_guarda_lo_mismo(monkeypatch, comprimido):
    """Si la descarga se corta se reintenta, y el resultado es el mismo si el proxy de la empresa quita la compresión."""
    import gzip
    import hashlib
    import time
    from http.server import BaseHTTPRequestHandler, HTTPServer
    from threading import Thread

    from localai.common import fetch_gz

    datos, veces = b"a|b\n1|2\n" * 50_000, []

    class H(BaseHTTPRequestHandler):
        def do_GET(self):
            veces.append(1)
            cuerpo = gzip.compress(datos) if comprimido else datos
            self.send_response(200)
            if comprimido:
                self.send_header("Content-Encoding", "gzip")
            self.send_header("Content-Length", str(len(cuerpo)))
            self.end_headers()
            self.wfile.write(cuerpo[:len(cuerpo) // 2] if len(veces) == 1 else cuerpo)

        def log_message(self, *a):
            pass
    monkeypatch.setattr(time, "sleep", lambda s: None)
    srv = HTTPServer(("127.0.0.1", 0), H)
    Thread(target=srv.serve_forever, daemon=True).start()
    try:
        b, h, n = fetch_gz(f"http://127.0.0.1:{srv.server_port}/x.csv")
    finally:
        srv.shutdown()
    assert gzip.decompress(b) == datos and h == hashlib.sha256(datos).hexdigest() and n == len(datos) and len(veces) == 2


def test_no_empieza_con_un_libro_abierto_ni_con_otra_corrida(monkeypatch, tmp_path):
    import builtins

    from localai import actualizacion as ac

    (tmp_path / "data").mkdir()
    monkeypatch.setattr(ac, "OUTPUT", tmp_path)
    monkeypatch.setattr(ac, "ROOT", tmp_path)
    monkeypatch.setattr(ac, "revisar", lambda avance: pytest.fail("no debe revisar fuentes"))
    libro = tmp_path / "LocalAI_DB_2025.xlsx"
    libro.write_bytes(b"x")
    assert ac.libros_abiertos() == []
    real = builtins.open

    def abrir(p, modo="r", *a, **k):          # lo que hace Windows cuando Excel tiene abierto el archivo
        if str(p) == str(libro) and "+" in modo:
            raise PermissionError(13, "Permission denied")
        return real(p, modo, *a, **k)
    monkeypatch.setattr(builtins, "open", abrir)
    with pytest.raises(ac.NoSePuede, match="LocalAI_DB_2025.xlsx"):
        ac.actualizar("auto", avance=lambda s: None)
    monkeypatch.setattr(builtins, "open", real)
    with ac.una_sola_corrida():
        with pytest.raises(ac.NoSePuede, match="otra actualización"):
            ac.actualizar("auto", avance=lambda s: None)
    with ac.una_sola_corrida():               # el candado se soltó
        pass


@sin_datos
def test_itaee_cuadra_con_la_variacion_publicada():
    d = nacional.itaee_ent()
    assert set(d.cve_ent) == set(range(33)) and not d.duplicated(["cve_ent", "anio", "periodo"]).any()
    s = d.set_index(["cve_ent", "anio", "periodo"]).indice
    x = d[d.anio >= 2015]
    calc = [100 * (r.indice / s[(r.cve_ent, r.anio - 1, r.periodo)] - 1) for r in x.itertuples()]
    assert max(abs(a - b) for a, b in zip(calc, x.var_publicada)) < 1e-6


def test_boton_excel_se_puede_importar():
    """El editor de VBA espera texto sin acentos (ANSI) y fin de línea de Windows."""
    b = (ROOT / "boton_excel.bas").read_bytes()
    b.decode("ascii")
    assert b.startswith(b"Attribute VB_Name") and b.count(b"\n") == b.count(b"\r\n")


@pytest.mark.parametrize("tipos,falta", [
    (["inicio", "revision"], False), (["inicio", "novedad", "inicio", "armado"], False),
    (["inicio"], True),                                            # se apagó durante la revisión
    (["inicio", "novedad", "inicio"], True),                       # se apagó mientras armaba
    (["inicio", "novedad", "revision", "inicio", "revision"], True),   # novedad vista en modo 'revisar'
    (["inicio", "armado", "error_fuente"], True), (["inicio", "novedad", "inicio", "error_armado"], True)])
def test_no_se_pierden_novedades(monkeypatch, tmp_path, tipos, falta):
    from localai import actualizacion as ac

    monkeypatch.setattr(ac, "BITACORA", tmp_path / "b.csv")
    assert not ac._quedo_incompleto()
    ac._bitacora([{"tipo": t, "fuente": "", "detalle": ""} for t in tipos])
    assert ac._quedo_incompleto() is falta


@pytest.fixture
def pub(monkeypatch, tmp_path):
    from localai import publicar as p

    (tmp_path / "output").mkdir()
    (tmp_path / "nube").mkdir()
    monkeypatch.setattr(p, "OUTPUT", tmp_path / "output")
    monkeypatch.setattr(p, "CONFIG", tmp_path / "publicar.txt")
    monkeypatch.setattr(p, "ESTADO", tmp_path / "data" / "publicado.json")
    monkeypatch.setattr(p, "ESPERA", 0)
    for n in p.LIBROS.values():
        (tmp_path / "output" / n).write_bytes(b"version 1 de " + n.encode())
    (tmp_path / "publicar.txt").write_text(f"# nota\nLocalAI={tmp_path / 'nube' / 'L.xlsx'}\nRegionAI=\"{tmp_path / 'nube' / 'R.xlsx'}\"\n")
    return p, tmp_path


SIN_FALLAS = {"LocalAI_DB_2025.xlsx": {"FALLA": 0}, "RegionAI_DB_2025.xlsx": {"FALLA": 0}}


def test_publicar_conserva_el_mismo_archivo(pub):
    p, t = pub
    L, R, src = t / "nube" / "L.xlsx", t / "nube" / "R.xlsx", t / "output" / "LocalAI_DB_2025.xlsx"
    L.write_bytes(b"lo que habia antes, y es mas largo que el libro nuevo " * 5)
    ino = L.stat().st_ino
    p.marcar_listos(SIN_FALLAS, [])
    assert [f["tipo"] for f in p.publicar(lambda s: None)] == ["publicado", "publicado"]
    assert L.read_bytes() == src.read_bytes() and L.stat().st_ino == ino and R.exists()
    assert len(list((t / "output" / "historico").glob("ANTES_DE_PUBLICAR__LocalAI__*"))) == 1     # respaldo de lo anterior
    assert p.publicar(lambda s: None) == []                                                         # sin cambios no reescribe
    src.write_bytes(b"version 2")
    p.marcar_listos(SIN_FALLAS, [])
    p.publicar(lambda s: None)
    assert L.read_bytes() == b"version 2" and L.stat().st_ino == ino


def test_publicar_no_sobrescribe_con_un_libro_malo_y_reintenta(pub, monkeypatch):
    p, t = pub
    L = t / "nube" / "L.xlsx"
    p.marcar_listos(SIN_FALLAS, [])
    p.publicar(lambda s: None)
    bueno = L.read_bytes()
    (t / "output" / "LocalAI_DB_2025.xlsx").write_bytes(b"con fallas")
    p.marcar_listos({**SIN_FALLAS, "LocalAI_DB_2025.xlsx": {"FALLA": 1}}, [])
    assert p.publicar(lambda s: None)[0]["tipo"] == "error_publicacion" and L.read_bytes() == bueno
    p.marcar_listos(SIN_FALLAS, ["remesas: sin respuesta"])
    assert p.publicar(lambda s: None)[0]["tipo"] == "error_publicacion" and L.read_bytes() == bueno
    p.marcar_listos(SIN_FALLAS, [])
    real = p._escribir_dentro

    def ocupado(*a):
        raise PermissionError(13, "Permission denied")
    monkeypatch.setattr(p, "_escribir_dentro", ocupado)
    assert "abierto" in p.publicar(lambda s: None)[0]["detalle"] and L.read_bytes() == bueno
    monkeypatch.setattr(p, "_escribir_dentro", real)
    assert p.publicar(lambda s: None)[0]["tipo"] == "publicado" and L.read_bytes() == b"con fallas"


@pytest.mark.parametrize("linea", ["LocalAI=https://empresa.sharepoint.com/x.xlsx", "LocalAI=L.xlsx", "LocalAI=/tmp/carpeta", "Otro=/tmp/x.xlsx"])
def test_publicar_rechaza_rutas_equivocadas(pub, linea):
    p, t = pub
    (t / "publicar.txt").write_text(linea)
    f = p.publicar(lambda s: None)
    assert len(f) == 1 and f[0]["tipo"] == "error_publicacion"


def test_resultados_guardados_junto_a_las_formulas(tmp_path):
    from openpyxl import Workbook, load_workbook

    from localai.publicar import guardar_resultados

    x = tmp_path / "a.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "Económicas"
    ws["A1"], ws["A2"], ws["A3"], ws["A4"] = 2, "=A1*2", '=IF(A1<3,"a & b","")', '=IF(A1>3,1,"")'
    ws["A2"].number_format = "0.00"
    wb.save(x)
    v = {("ECONÓMICAS", "A2"): 4.0, ("ECONÓMICAS", "A3"): "a & b", ("ECONÓMICAS", "A4"): None}
    assert guardar_resultados(x, v) == 3
    r, f = load_workbook(x, data_only=True).active, load_workbook(x).active
    assert r["A2"].value == 4 and r["A3"].value == "a & b" and not r["A4"].value
    assert f["A2"].value == "=A1*2" and f["A2"].number_format == "0.00" and f["A3"].value == ws["A3"].value
    del v[("ECONÓMICAS", "A2")]
    wb.save(x)
    with pytest.raises(ValueError, match="sin resultado"):
        guardar_resultados(x, v)


# ------------------------------------------------------------------------------------------------- Geografía
def test_referencia_geografica_completa():
    from localai import geografia as g
    m, e = g.municipios_ref(), g.estados()
    assert m.clave_geo.is_unique and list(e.cve_ent) == list(range(1, 33))
    assert m.tipo_zona.value_counts().reindex(g.TIPOS).tolist() == [345, 22, 54]
    assert (m.paises_frontera != "").sum() == 61 and set(e.tipo_frontera) == {"", "Norte", "Sur"}
    assert e.region.nunique() == 8
    p = m.set_index("clave_geo")
    assert p.nombre_zona[15033] == "Zona metropolitana de la Ciudad de México" and p.nombre_zona[23010] == ""
    assert p.paises_frontera[4010] == "Guatemala; Belice" and p.paises_frontera[2001] == ""       # Ensenada no toca la línea
    f = g.fuentes_ref()
    assert f.sha256.str.len().eq(64).all() and f.url.str.startswith("https://").all()


@pytest.fixture
def geo(monkeypatch, tmp_path):
    """Copia de los procesados y un catálogo donde Bacalar (23010) y León (11020) son 'nuevos'."""
    import shutil
    from localai import geografia as g
    shutil.copytree(nacional.PN, tmp_path / "nacional")
    monkeypatch.setattr(nacional, "PN", tmp_path / "nacional")
    monkeypatch.setattr(g, "NUEVOS", tmp_path / "municipios_nuevos.xlsx")
    ref = g.municipios_ref()
    monkeypatch.setattr(g, "municipios_ref", lambda: ref[~ref.clave_geo.isin([23010, 11020])])
    return g


def _llenar(ruta, fila, valores):
    from openpyxl import load_workbook
    wb = load_workbook(ruta)
    for col, v in zip("DEFG", valores):
        wb.worksheets[0][f"{col}{fila}"] = v
    wb.save(ruta)


@sin_datos
def test_municipio_nuevo_en_rojo_y_se_llena_en_su_archivo(geo, tmp_path):
    from openpyxl import load_workbook
    from localai import build_nacional as b
    d = geo.geografia().set_index("clave_geo")
    assert d.revisar.sum() == 2 and d.franja[23010] == geo.RELLENAR and d.superficie_km2[23010] > 0 and d.region[23010] == "Sureste"
    mun = nacional.municipios()
    sub = mun[mun.clave_geo.isin([15002, 23010, 11020])].reset_index(drop=True)
    b.build_localai(tmp_path / "L.xlsx", sub)
    ws = load_workbook(tmp_path / "L.xlsx")[b.HOJA_GEO]
    rojas = {ws.cell(r, 1).value for r in (2, 3, 4) if ws.cell(r, 1).fill.fgColor.rgb.endswith("FF7C80")}
    assert rojas == {23010, 11020} and ws.cell(2, 10).value in ("No", geo.RELLENAR)
    R = Reporte()
    vn._geografia(R, mun)
    a = [r for r in R.rows if "nuevos por rellenar" in r["check"]]
    assert len(a) == 1 and a[0]["nivel"] == "ALERTA"
    # se llena uno: la revisión lo detecta, el libro lo toma y el otro sigue pendiente
    assert geo.cambios_en_nuevos() == []
    fila = {ws_[0].value: ws_[0].row for ws_ in load_workbook(geo.NUEVOS).worksheets[0].iter_rows(min_row=4)}
    _llenar(geo.NUEVOS, fila[11020], ["Zona metropolitana", "Zona metropolitana de León", "no", None])
    _llenar(geo.NUEVOS, fila[23010], [None, None, "Sí", None])           # incompleto: falta el país
    assert len(geo.cambios_en_nuevos()) == 1 and geo.leer_nuevos()[23010]["problema"] == "falta el país"
    d = geo.geografia().set_index("clave_geo")
    assert (d.nombre_zona[11020], d.franja[11020], bool(d.revisar[11020])) == ("Zona metropolitana de León", "No", False)
    assert bool(d.revisar[23010]) and geo.cambios_en_nuevos() == []
    _llenar(geo.NUEVOS, fila[23010], [None, None, "Sí", "Belice"])
    d = geo.geografia().set_index("clave_geo")
    assert not d.revisar.any() and d.paises[23010] == "Belice"
    assert len(geo.leer_nuevos()) == 2                                    # no se duplican renglones


@sin_datos
def test_validaciones_oculta_pero_no_bloqueada(tmp_path):
    from openpyxl import load_workbook
    from localai import build_nacional
    out = tmp_path / "R.xlsx"
    build_nacional.build_regionai(out)
    wb = load_workbook(out)
    assert {n: wb[n].sheet_state for n in wb.sheetnames if wb[n].sheet_state != "visible"} == {"Validaciones": "hidden"}
