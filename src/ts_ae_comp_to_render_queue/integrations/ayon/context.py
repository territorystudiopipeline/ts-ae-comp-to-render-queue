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
