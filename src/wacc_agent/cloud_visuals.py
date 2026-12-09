import sys

if update_visuals:
    if sys.platform == "win32":
        done = windows_visuals.update_visuals(
            Path(excel),
            out,
            self.cfg["visuals"],
            self.cfg["sheet_roles"],
            v["_resolved_sheets"]
        )
    else:
        done = cloud_visuals.update_visuals(
            Path(excel),
            out,
            self.cfg["visuals"],
            self.cfg["sheet_roles"],
            v["_resolved_sheets"]
        )
