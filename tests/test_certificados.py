"""Pruebas de lectura de certificados en distintos formatos (sin red).
Ejecutar: python tests/test_certificados.py"""
import datetime as dt
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import facturas_core as core  # noqa: E402
from cryptography import x509  # noqa: E402
from cryptography.hazmat.primitives import hashes, serialization as ser  # noqa: E402
from cryptography.hazmat.primitives.asymmetric import rsa  # noqa: E402
from cryptography.hazmat.primitives.serialization import pkcs12  # noqa: E402
from cryptography.x509.oid import NameOID  # noqa: E402

CLAVE = "Secreta123"


def _cert(dias=365):
    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    nombre = x509.Name([x509.NameAttribute(NameOID.COMMON_NAME, "EMPRESA DE PRUEBA S.A."),
                        x509.NameAttribute(NameOID.SERIAL_NUMBER, "RUC80000000-1")])
    ahora = dt.datetime.now(dt.timezone.utc)
    cert = (x509.CertificateBuilder().subject_name(nombre).issuer_name(nombre)
            .public_key(key.public_key()).serial_number(x509.random_serial_number())
            .not_valid_before(ahora - dt.timedelta(days=2)).not_valid_after(ahora + dt.timedelta(days=dias))
            .sign(key, hashes.SHA256()))
    return key, cert


def _falla(ruta, clave, texto):
    try:
        core.cargar_credenciales(str(ruta), clave)
    except core.ErrorCertificado as e:
        assert texto.lower() in str(e).lower(), f"{ruta.name}: {e}"
        return
    raise AssertionError(f"{ruta.name} debió fallar")


def test_formatos():
    d = Path(tempfile.mkdtemp())
    key, cert = _cert()
    pem_cert = cert.public_bytes(ser.Encoding.PEM)
    enc = ser.BestAvailableEncryption(CLAVE.encode())

    # 1. PKCS#12 con contraseña pero con extensión .crt (caso más probable)
    p12 = pkcs12.serialize_key_and_certificates(b"x", key, cert, None, enc)
    (d / "renombrado.crt").write_bytes(p12)
    k, c, _ = core.cargar_credenciales(str(d / "renombrado.crt"), CLAVE)
    assert c == cert
    _falla(d / "renombrado.crt", "mala", "contraseña")

    # 2. PEM con certificado + clave privada cifrada en el mismo .crt
    pem_key_enc = key.private_bytes(ser.Encoding.PEM, ser.PrivateFormat.PKCS8, enc)
    (d / "pem_todo.crt").write_bytes(pem_cert + pem_key_enc)
    assert core.cargar_credenciales(str(d / "pem_todo.crt"), CLAVE)[1] == cert
    _falla(d / "pem_todo.crt", "", "contraseña")
    _falla(d / "pem_todo.crt", "mala", "contraseña")

    # 3. Clave tradicional cifrada (BEGIN RSA PRIVATE KEY + Proc-Type)
    pem_rsa_enc = key.private_bytes(ser.Encoding.PEM, ser.PrivateFormat.TraditionalOpenSSL, enc)
    (d / "pem_rsa.crt").write_bytes(pem_rsa_enc + pem_cert)
    assert core.cargar_credenciales(str(d / "pem_rsa.crt"), CLAVE)[1] == cert

    # 4. Clave sin cifrar aunque se escriba una contraseña
    pem_key = key.private_bytes(ser.Encoding.PEM, ser.PrivateFormat.PKCS8, ser.NoEncryption())
    (d / "pem_plano.pem").write_bytes(pem_cert + pem_key)
    assert core.cargar_credenciales(str(d / "pem_plano.pem"), CLAVE)[1] == cert

    # 5. Solo la parte pública -> mensaje claro
    (d / "solo_publico.crt").write_bytes(pem_cert)
    _falla(d / "solo_publico.crt", CLAVE, "solo tiene la parte pública")
    (d / "solo_publico_der.crt").write_bytes(cert.public_bytes(ser.Encoding.DER))
    _falla(d / "solo_publico_der.crt", CLAVE, "solo tiene la parte pública")

    # 6. .crt + .key con el mismo nombre en la misma carpeta
    (d / "par.crt").write_bytes(pem_cert)
    (d / "par.key").write_bytes(pem_key_enc)
    assert core.cargar_credenciales(str(d / "par.crt"), CLAVE)[1] == cert

    # 6b. Hallazgos de la revisión: .crt en DER + .key; elegir el .key; .key en DER
    sub = d / "der"
    sub.mkdir()
    (sub / "empresa.crt").write_bytes(cert.public_bytes(ser.Encoding.DER))
    (sub / "empresa.key").write_bytes(pem_key_enc)
    assert core.cargar_credenciales(str(sub / "empresa.crt"), CLAVE)[1] == cert
    assert core.cargar_credenciales(str(sub / "empresa.key"), CLAVE)[1] == cert
    sub2 = d / "derkey"
    sub2.mkdir()
    (sub2 / "e.cer").write_bytes(pem_cert)
    (sub2 / "e.key").write_bytes(key.private_bytes(ser.Encoding.DER, ser.PrivateFormat.PKCS8, enc))
    assert core.cargar_credenciales(str(sub2 / "e.cer"), CLAVE)[1] == cert
    assert core.cargar_credenciales(str(sub2 / "e.key"), CLAVE)[1] == cert
    _falla(sub / "empresa.crt", "mala", "contraseña")

    # 7. Clave que no corresponde al certificado
    otra_key, _ = _cert()
    (d / "mezcla.pem").write_bytes(pem_cert + otra_key.private_bytes(
        ser.Encoding.PEM, ser.PrivateFormat.PKCS8, ser.NoEncryption()))
    _falla(d / "mezcla.pem", "", "no corresponde")

    # 8. Archivo cualquiera
    (d / "basura.crt").write_bytes(b"esto no es un certificado")
    _falla(d / "basura.crt", CLAVE, "no se pudo abrir")

    # 9. Descripción y vencimiento
    info = core.describir_certificado(cert)
    assert info["titular"] == "EMPRESA DE PRUEBA S.A." and info["serie_titular"] == "RUC80000000-1"
    assert not info["vencido"]
    key_v, cert_v = _cert(dias=-1)
    assert core.describir_certificado(cert_v)["vencido"]
    (d / "vencido.pfx").write_bytes(pkcs12.serialize_key_and_certificates(b"x", key_v, cert_v, None, enc))
    try:
        core.ClienteSifen(str(d / "vencido.pfx"), CLAVE, "https://localhost/")
        raise AssertionError("debió rechazar el vencido")
    except core.ErrorCertificado as e:
        assert "vencido" in str(e)

    # 10. ClienteSifen arma la sesión y borra la clave temporal al cerrar
    cli = core.ClienteSifen(str(d / "renombrado.crt"), CLAVE, "https://localhost/")
    tmp = Path(cli._dir.name)
    assert (tmp / "k.pem").is_file()
    cli.cerrar()
    assert not tmp.exists()


if __name__ == "__main__":
    test_formatos()
    print("OK")
