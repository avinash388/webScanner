"""
SharePoint connectivity — availability check and on-demand installer.
"""

import sys

SP_AVAILABLE = False
try:
    from office365.sharepoint.client_context import ClientContext
    from office365.runtime.auth.user_credential import UserCredential
    from office365.runtime.auth.client_credential import ClientCredential
    SP_AVAILABLE = True
except ImportError:
    pass


def ensure_sp():
    """Install Office365-REST-Python-Client if absent. Returns True on success."""
    global SP_AVAILABLE
    if SP_AVAILABLE:
        return True
    import subprocess
    try:
        subprocess.run(
            [sys.executable, "-m", "pip", "install",
             "Office365-REST-Python-Client"],
            check=True, capture_output=True, timeout=180)
        from office365.sharepoint.client_context import ClientContext      # noqa
        from office365.runtime.auth.user_credential import UserCredential  # noqa
        from office365.runtime.auth.client_credential import ClientCredential  # noqa
        SP_AVAILABLE = True
        return True
    except Exception:
        return False
