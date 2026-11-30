"""
Entry point for the AYON After Effects panel: ``show()`` opens the render queue window.

The studio tools button in the ayon-aftereffects fork calls this on the main thread of AYON's
After Effects host process (``TS_AYON_AE_TOOLS``, set by package.py, plan section 4).
"""
import logging

logger = logging.getLogger(__name__)


def build_session():
    """A session on the open After Effects, through AYON's panel connection."""
    from ayon_aftereffects.api import get_stub

    from ...host.aftereffects.host import AEHost
    from ...host.aftereffects.transports import AyonStubTransport
    from ...services.session import Session
    from ...settings import load_settings
    from .context import AyonContext

    from .publish import AyonPublisher

    settings = load_settings()
    publisher = AyonPublisher((settings.get("publish") or {}).get("naming"))
    return Session(AEHost(AyonStubTransport(get_stub())), settings, AyonContext(), publisher=publisher)


def ayon_stylesheet():
    """AYON's own dark style, used when ts_qt_utils isn't in the rez resolve."""
    from ayon_core import style

    return style.load_stylesheet()


def show():
    from ...ui.window import open_window

    return open_window(build_session(), fallback_stylesheet=ayon_stylesheet)
