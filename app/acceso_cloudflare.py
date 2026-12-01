import os
import re
from functools import lru_cache


@lru_cache(maxsize=4)
def claves_equipo(dominio):
    from jwt import PyJWKClient

    return PyJWKClient(f"{dominio}/cdn-cgi/access/certs", timeout=5)


def validar_acceso(token, dominio, audiencia):
    import jwt

    if not token or len(token) > 8192:
        return False
    try:
        llave = claves_equipo(dominio).get_signing_key_from_jwt(token)
        claims = jwt.decode(
            token, llave.key, algorithms=["RS256"], issuer=dominio, audience=audiencia,
            options={"require": ["exp", "iss", "aud", "sub"]},
        )
    except jwt.PyJWTError:
        return False
    return bool(claims.get("email") and claims.get("sub"))


def configuracion_acceso():
    dominio = os.getenv("CF_ACCESS_TEAM_URL", "").rstrip("/")
    audiencia = os.getenv("CF_ACCESS_AUD", "")
    if not dominio and not audiencia:
        return None
    if not re.fullmatch(r"https://[a-z0-9-]+\.cloudflareaccess\.com", dominio) or not audiencia:
        return ()
    return dominio, audiencia
