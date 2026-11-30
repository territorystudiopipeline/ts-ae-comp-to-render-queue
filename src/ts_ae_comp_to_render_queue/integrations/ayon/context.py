"""The current AYON context, as data the rest of the package can use."""


def get_ayon_template_data():
    """
    AYON template data for the current context, with ``root`` added (as plain strings for
    this platform). Only works inside an AYON host session.
    """
    from ayon_core.pipeline import Anatomy, get_current_project_name
    from ayon_core.pipeline.context_tools import get_current_context_template_data

    data = get_current_context_template_data()
    anatomy = Anatomy(get_current_project_name())
    data["root"] = {name: str(root) for name, root in anatomy.roots.items()}
    return data


RENDER_POOL_ATTRIBUTE = "aeRenderPool"


class AyonContext(object):
    """
    The pipeline context for services/session.py, from the current AYON context.

    ``render_pool`` is the project's ``aeRenderPool`` attribute (it replaces ShotGrid's
    ``sg_ae_render_pool``). An AYON admin adds it as a project attribute; when it's missing or
    empty, the Deadline settings default is used.
    """

    def __init__(self):
        from ayon_core.pipeline import get_current_project_name

        self.project_label = get_current_project_name() or ""
        self._render_pool = None
        self._pool_read = False

    def template_data(self):
        return get_ayon_template_data()

    @property
    def render_pool(self):
        if not self._pool_read:
            import ayon_api

            self._pool_read = True
            project = ayon_api.get_project(self.project_label) or {}
            self._render_pool = (project.get("attrib") or {}).get(RENDER_POOL_ATTRIBUTE) or None
        return self._render_pool
