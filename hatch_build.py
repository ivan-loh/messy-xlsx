"""Keep local ignore rules out of published source distributions."""

from hatchling.builders.hooks.plugin.interface import BuildHookInterface


class CustomBuildHook(BuildHookInterface):
    def initialize(self, version, build_data):
        # Hatchling adds ignore files to force_include even with an explicit
        # source allowlist. Keep using their rules during file selection.
        included = build_data["force_include"]
        for source, destination in list(included.items()):
            if destination in {".gitignore", ".hgignore"}:
                del included[source]
