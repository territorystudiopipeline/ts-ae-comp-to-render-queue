"""
Checks for the Render Queue tool's instances (creator ``ts_render_queue``).

- ValidatePublishContext: each item publishes to its own folder and task (a shot, from a sequence
  work file), so AYON's "instance in context" check is off for these instances (the creator turns it
  off); this checks the folder and task exist instead.
- ValidateUniqueProducts: two active instances must not publish the same product to the same folder
  (plan D10). Names such as ``SLAP_{folder[name]}_slap`` have no variant or comp name in them.

The rez package adds this folder to PYBLISHPLUGINPATH.
"""
import collections

import pyblish.api

CREATOR = "ts_render_queue"


def is_tool_instance(instance):
    data = instance.data
    return data.get("creator_identifier") == CREATOR and data.get("active", True) and data.get("publish", True)


def context_problems(instance):
    """Why an instance's folder or task can't be used, or []."""
    data = instance.data
    problems = []
    if not data.get("folderEntity"):
        problems.append("the folder '%s' doesn't exist" % data.get("folderPath"))
    elif data.get("task") and not data.get("taskEntity"):
        problems.append("the folder '%s' has no task '%s'" % (data.get("folderPath"), data.get("task")))
    return problems


def duplicate_groups(instances):
    """[(folder path, product name, [instance labels])] for products published more than once."""
    groups = collections.defaultdict(list)
    for instance in instances:
        data = instance.data
        key = ((data.get("folderPath") or "").lower(), (data.get("productName") or "").lower())
        groups[key].append(instance)
    out = []
    for members in groups.values():
        if len(members) > 1:
            data = members[0].data
            out.append((data.get("folderPath"), data.get("productName"),
                        [m.data.get("label") or m.data.get("comp_name") or m.data.get("productName") for m in members]))
    return out


class ValidatePublishContext(pyblish.api.InstancePlugin):
    """The item's folder and task exist."""

    order = pyblish.api.ValidatorOrder
    label = "Validate Publish Context (Render Queue)"
    hosts = ["aftereffects"]
    families = ["render"]

    def process(self, instance):
        if not is_tool_instance(instance):
            return
        problems = context_problems(instance)
        if problems:
            from ayon_core.pipeline import PublishValidationError

            raise PublishValidationError(
                "%s can't be published: %s. Pick another context for it in the Render Queue tool."
                % (instance.data.get("productName"), "; ".join(problems)),
                title="Publish context")


class ValidateUniqueProducts(pyblish.api.ContextPlugin):
    """No two items publish the same product to the same folder."""

    order = pyblish.api.ValidatorOrder
    label = "Validate Unique Products (Render Queue)"
    hosts = ["aftereffects"]

    def process(self, context):
        clashes = duplicate_groups([i for i in context if is_tool_instance(i)])
        if clashes:
            from ayon_core.pipeline import PublishValidationError

            lines = ["%s in %s: %s" % (product, folder, ", ".join(str(n) for n in names))
                     for folder, product, names in clashes]
            raise PublishValidationError(
                "These items would publish the same product. Change a variant or product type, or "
                "untick Publish on one of them:\n" + "\n".join(lines),
                title="Same product twice")
