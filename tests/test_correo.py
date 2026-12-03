"""
Prueba del envío de correos contra un servidor SMTP falso (TLS + login), sin tocar Gmail.
Requiere (opcional):  pip install aiosmtpd cryptography      Si no están instalados, se omite.
"""
import datetime as dt
import shutil
import ssl
import sys
import tempfile
import unittest
from datetime import date
from email import message_from_bytes
from email.header import decode_header, make_header
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ))
import engine  # noqa: E402

try:
    from aiosmtpd.controller import Controller
    from aiosmtpd.smtp import AuthResult
    from cryptography import x509
    from cryptography.hazmat.primitives import hashes, serialization
    from cryptography.hazmat.primitives.asymmetric import rsa
    from cryptography.x509.oid import NameOID
    HAY = True
except ImportError:
    HAY = False


def certificado(dir_: Path):
    k = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    n = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "localhost")])
    c = (x509.CertificateBuilder().subject_name(n).issuer_name(n).public_key(k.public_key())
         .serial_number(x509.random_serial_number()).not_valid_before(dt.datetime.now(dt.timezone.utc) - dt.timedelta(days=1))
         .not_valid_after(dt.datetime.now(dt.timezone.utc) + dt.timedelta(days=1))
         .add_extension(x509.SubjectAlternativeName([x509.DNSName("localhost")]), False).sign(k, hashes.SHA256()))
    (dir_ / "c.pem").write_bytes(c.public_bytes(serialization.Encoding.PEM))
    (dir_ / "k.pem").write_bytes(k.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.TraditionalOpenSSL,
                                                 serialization.NoEncryption()))
    ctx = ssl.SSLContext(ssl.PROTOCOL_TLS_SERVER)
    ctx.load_cert_chain(dir_ / "c.pem", dir_ / "k.pem")
    return ctx


class Recolector:
    def __init__(self):
        self.mensajes = []

    async def handle_DATA(self, server, session, envelope):
        self.mensajes.append(message_from_bytes(envelope.content))
        return "250 OK"


@unittest.skipUnless(HAY, "faltan aiosmtpd/cryptography")
class Correo(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        for f in ("ventas", "receta", "stock", "lotes"):
            shutil.copy(RAIZ / "datos_demo" / f"{f}.xlsx", self.tmp)
        self.rec = Recolector()
        auth = lambda s, se, e, m, d: AuthResult(success=True)  # noqa: E731
        self.srv = Controller(self.rec, hostname="127.0.0.1", port=8587, tls_context=certificado(self.tmp),
                              require_starttls=True, authenticator=auth, auth_required=True, auth_require_tls=True)
        self.srv.start()
        # el cliente real exige certificado válido; en la prueba aceptamos el autofirmado
        self._orig = ssl.create_default_context
        def sin_verificar(*a, **k):
            c = self._orig(*a, **k); c.check_hostname = False; c.verify_mode = ssl.CERT_NONE; return c
        engine.ssl.create_default_context = sin_verificar

    def tearDown(self):
        engine.ssl.create_default_context = self._orig
        self.srv.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def cfg(self, modo):
        c = engine.cargar_config(self.tmp)
        c.smtp_host, c.smtp_port, c.smtp_user, c.smtp_password, c.mail_to = "127.0.0.1", 8587, "bot@x.pe", "abcd efgh", "gerente@x.pe"
        c.modo_correo = modo
        return c

    def asunto(self, m):
        return str(make_header(decode_header(m["Subject"])))

    def adjuntos(self, m):
        return sorted(p.get_filename() for p in m.walk() if p.get_filename())

    def test_envio_separado_3_correos(self):
        c = engine.ejecutar(self.cfg("separado"), hoy=date(2026, 11, 20), enviar=True, log=lambda m: None)
        self.assertEqual(c.errores, {})
        self.assertEqual(len(self.rec.mensajes), 3)
        asuntos = [self.asunto(m) for m in self.rec.mensajes]
        self.assertTrue(asuntos[0].startswith("Reporte de Indicadores de Inventario (16 Alertas)"))
        self.assertTrue(asuntos[1].startswith("ALERTA de caducidad FEFO"))
        self.assertTrue(asuntos[2].startswith("Orden de compra pendiente de aprobacion"))
        self.assertEqual(self.adjuntos(self.rec.mensajes[0]), ["consumo_consolidado.xlsx"])
        self.assertEqual(self.adjuntos(self.rec.mensajes[2]), ["orden_compra.xlsx"])
        log2 = (self.tmp / "Logs" / "auditoria_solucion2.csv").read_text(encoding="utf-8-sig")
        self.assertIn(";ENVIADO;1;40;16;40.0%;-258.90;", log2)

    def test_correo_unico_consolidado(self):
        c = engine.ejecutar(self.cfg("unico"), hoy=date(2026, 11, 20), enviar=True, log=lambda m: None)
        self.assertEqual(c.errores, {})
        self.assertEqual(len(self.rec.mensajes), 1)
        m = self.rec.mensajes[0]
        self.assertIn("16 alertas, 17 lotes críticos, 17 ítems por aprobar", self.asunto(m))
        self.assertEqual(self.adjuntos(m), ["alertas_caducidad.xlsx", "consumo_consolidado.xlsx", "orden_compra.xlsx"])

    def test_modo_sombra_no_envia(self):
        engine.ejecutar(self.cfg("separado"), hoy=date(2026, 11, 20), enviar=False, log=lambda m: None)
        self.assertEqual(len(self.rec.mensajes), 0)

    def test_fallo_de_correo_no_detiene_los_otros_bots(self):
        c = self.cfg("separado")
        c.smtp_port = 8999  # puerto sin servidor
        orig = engine.time.sleep
        engine.time.sleep = lambda s: None
        try:
            r = engine.ejecutar(c, hoy=date(2026, 11, 20), enviar=True, log=lambda m: None)
        finally:
            engine.time.sleep = orig
        self.assertEqual(set(r.errores), {2, 3, 4})
        self.assertEqual(r.estado[1], "OK")
        self.assertTrue((self.tmp / "orden_compra.xlsx").exists())  # los archivos se generan igual
        self.assertIn("ERROR_CRITICO", (self.tmp / "Logs" / "auditoria_solucion2.csv").read_text(encoding="utf-8-sig"))


if __name__ == "__main__":
    unittest.main()
