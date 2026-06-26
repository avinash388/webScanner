"""
Enterprise SSL — resolve the CA bundle to use for requests.verify.
"""

import sys
import os


def resolve_ca_bundle():
    """
    In enterprise environments a corporate proxy re-signs TLS traffic.
    Look for a CA bundle in this order:
      1. REQUESTS_CA_BUNDLE / SSL_CERT_FILE / CURL_CA_BUNDLE env var
      2. A 'corporate_ca.pem' placed next to this script
      3. Windows certificate store (exported on first run)
      4. certifi's default bundle (fallback)
    Returns the path to use for requests verify=, or True (default certifi).
    """
    for ev in ("REQUESTS_CA_BUNDLE", "SSL_CERT_FILE", "CURL_CA_BUNDLE"):
        p = os.environ.get(ev)
        if p and os.path.isfile(p):
            return p

    script_dir = os.path.dirname(os.path.abspath(__file__))
    local_pem  = os.path.join(script_dir, "corporate_ca.pem")
    if os.path.isfile(local_pem):
        return local_pem

    if sys.platform == "win32":
        try:
            import ssl
            pem_lines = []
            try:
                import certifi
                with open(certifi.where(), "rb") as f:
                    pem_lines.append(f.read())
            except ImportError:
                pass
            for store_name in ("ROOT", "CA"):
                try:
                    store = ssl.enum_certificates(store_name)
                    for cert_data, enc, trust in store:
                        if enc == "x509_asn":
                            b64   = __import__("base64").b64encode(cert_data).decode()
                            lines = "\n".join(b64[i:i+64] for i in range(0, len(b64), 64))
                            pem_lines.append(
                                f"-----BEGIN CERTIFICATE-----\n{lines}\n-----END CERTIFICATE-----\n"
                                .encode())
                except Exception:
                    pass
            if pem_lines:
                with open(local_pem, "wb") as f:
                    for chunk in pem_lines:
                        f.write(chunk if isinstance(chunk, bytes) else chunk.encode())
                return local_pem
        except Exception:
            pass

    return True


CA_BUNDLE = resolve_ca_bundle()
