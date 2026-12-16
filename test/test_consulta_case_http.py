"""Consulta de facturas en el sistema de casos por HTTP (get_factura.consultar_factura) con respuestas simuladas del sistema de casos."""
import json

import pytest

from conftest import cargar_script

ID_PROCESO = "00000000-0000-0000-0000-000000000001"


class Respuesta:
    def __init__(self, cuerpo, status=200, tipo="application/json; charset=utf-8"):
        self.status_code = status
        self.headers = {"Content-Type": tipo}
        self.content = cuerpo if isinstance(cuerpo, bytes) else json.dumps(cuerpo).encode("utf-8")

    def json(self):
        return json.loads(self.content)


class CaseFalso:
    """Imita la Consulta de Casos: la búsqueda es parcial y sin distinguir mayúsculas (como el sistema de casos); luego los documentos
    de cada caso y sus archivos."""
    def __init__(self, casos, documentos, archivos, sesion_vencida=False):
        self.casos, self.documentos, self.archivos, self.sesion_vencida = casos, documentos, archivos, sesion_vencida
        self.busquedas = []

    def request(self, metodo, url, **kwargs):
        if self.sesion_vencida:
            return Respuesta(b"<html>login</html>", tipo="text/html")
        if url.endswith("/bpmbandeja/GetInbox"):
            filtro = json.loads(kwargs["data"]["d"])
            self.busquedas.append((filtro, kwargs["data"]["ido"]))
            return Respuesta([c for c in self.casos if all(filtro[k].upper() in c[k].upper() for k in ("C3", "C5") if filtro[k])])
        if url.endswith("/bpmbandeja/GetItemDetail"):
            return Respuesta({"Docs": self.documentos.get(kwargs["params"]["id"], [])})
        raise AssertionError(f"servicio inesperado: {url}")

    def get(self, url, params=None, **kwargs):
        if url.endswith("/bpmbandeja/GetDocument"):
            return Respuesta(self.archivos[params["id"]], tipo="application/pdf")
        raise AssertionError(f"archivo inesperado: {url}")


@pytest.fixture
def gf(tmp_path, credenciales, monkeypatch):
    monkeypatch.setenv("ORQUESTADOR_EN_EJECUCION", "1")
    modulo = cargar_script("get_factura", tmp_path, CREDENTIALS_FILE_PATH=repr(str(credenciales)), LOGS_FOLDER_PATH=repr(str(tmp_path / "logs")),
                           OUTPUT_PATH=repr(str(tmp_path / "output")))
    monkeypatch.setattr(modulo, "extract_pdf_text", lambda contenido: contenido.decode("latin-1").replace("%PDF-1.4 ", ""))
    return modulo


def caso(id_, referencia="AB229", documento="4500000001"):
    return {"ID": id_, "C3": referencia, "C5": documento}


def doc(id_, nombre="FACTURA DE COMPRA", ext=".pdf"):
    return {"ID": id_, "Nombre": nombre, "Ext": ext}


def consultar(gf, case, referencia="AB229", documento=4500000001):
    return gf.consultar_factura(gf.SesionCase(case, ID_PROCESO), referencia, documento)


def test_busca_por_referencia_y_documento_y_extrae_la_factura(gf):
    case = CaseFalso([caso(612527)], {612527: [doc("d-1", "FACTURA NO ELECTRONICA", None), doc("d-2")]}, {"d-2": b"%PDF-1.4 texto factura"})
    assert consultar(gf, case) == (gf.ESTADO_OK, "texto factura")
    filtro, ido = case.busquedas[0]
    assert ido == ID_PROCESO and filtro["IdsProceso"] == [ID_PROCESO] and filtro["Opcion"] == 2
    assert {k: v for k, v in filtro.items() if k.startswith("C") and v} == {"C3": "AB229", "C5": "4500000001"}


def test_usa_el_primer_caso_que_tiene_la_factura(gf):
    case = CaseFalso([caso(1), caso(2)], {1: [doc("x", ext=None)], 2: [doc("d-2")]}, {"d-2": b"%PDF-1.4 del caso 2"})
    assert consultar(gf, case) == (gf.ESTADO_OK, "del caso 2")


def test_descarta_coincidencias_parciales_de_la_busqueda(gf):
    # el sistema de casos trae FE850 y FE85 al buscar "FE85"; y otra orden que contiene el número buscado
    case = CaseFalso([caso(1, "FE850", "4500000002"), caso(2, "FE85", "14500000002"), caso(3, "FE85", "4500000002")],
                         {1: [doc("a")], 2: [doc("b")], 3: [doc("c")]}, {"a": b"%PDF-1.4 FE850", "b": b"%PDF-1.4 otra orden", "c": b"%PDF-1.4 FE85"})
    assert consultar(gf, case, "FE85", 4500000002) == (gf.ESTADO_OK, "FE85")


def test_referencia_con_guion_en_sap_y_sin_guion_en_case(gf):
    case = CaseFalso([caso(625958, "P10001", "4500000003")], {625958: [doc("d")]}, {"d": b"%PDF-1.4 factura P10001"})
    assert consultar(gf, case, "P-10001", 4500000003) == (gf.ESTADO_OK, "factura P10001")
    assert [{k: v for k, v in f.items() if k.startswith("C") and v} for f, _ in case.busquedas] == [{"C3": "P-10001", "C5": "4500000003"}, {"C5": "4500000003"}]


def test_misma_factura_en_otra_orden_no_se_toma(gf):
    case = CaseFalso([caso(628000, "EDFE9001", "4500000004")], {628000: [doc("d")]}, {"d": b"%PDF-1.4 otra orden"})
    assert consultar(gf, case, "EDFE9001", 4500000005) == (gf.ESTADO_CASO_NO_ENCONTRADO, None)


@pytest.mark.parametrize("casos, documentos, estado", [
    ([], {}, "ESTADO_CASO_NO_ENCONTRADO"),
    ([caso(1)], {1: []}, "ESTADO_SIN_DOCUMENTOS"),
    ([caso(1)], {1: [doc("x", "NOTA CREDITO"), doc("y", ext=None)]}, "ESTADO_SIN_FACTURA"),
    ([caso(1)], {1: [doc("x", ext=".xml")]}, "ESTADO_PDF_NO_DETECTADO"),
])
def test_estados_sin_factura(gf, casos, documentos, estado):
    assert consultar(gf, CaseFalso(casos, documentos, {})) == (getattr(gf, estado), None)


def test_pdf_sin_texto(gf):
    case = CaseFalso([caso(1)], {1: [doc("d")]}, {"d": b"%PDF-1.4 "})
    assert consultar(gf, case) == (gf.ESTADO_PDF_SIN_TEXTO, None)


def test_sesion_vencida_da_error_claro(gf):
    with pytest.raises(RuntimeError, match="la sesión venció"):
        consultar(gf, CaseFalso([], {}, {}, sesion_vencida=True))


def test_respuesta_que_no_es_pdf(gf):
    case = CaseFalso([caso(1)], {1: [doc("d")]}, {"d": b"<html>login</html>"})
    with pytest.raises(RuntimeError, match="no es un PDF"):
        consultar(gf, case)
