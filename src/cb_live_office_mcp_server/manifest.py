"""Add-in-only XML manifest for the Word task pane (spec §4.1, §9).

The manifest only points Word at the page the daemon serves on
`https://localhost:<port>`; it stores nothing in documents. Sideloading on
macOS = writing it into Word's `wef` folder (S1). Full setup, including
Windows, is C2.
"""

from __future__ import annotations

from pathlib import Path
from xml.sax.saxutils import escape, quoteattr

from . import __version__

# Fixed id, so re-sideloading replaces the add-in instead of duplicating it.
# Differs from the S1 spike's, so both can be installed side by side.
ADDIN_ID = "3f0c8a52-7c1e-4a8b-9d47-cb1105a5e0d1"
DISPLAY_NAME = "CB Live Office"
MANIFEST_NAME = "cb-live-office.xml"

WEF_DIR = Path.home() / "Library/Containers/com.microsoft.Word/Data/Documents/wef"


def _manifest_version() -> str:
    parts = [p for p in __version__.split(".") if p.isdigit()][:3]
    return ".".join(parts + ["0"] * (4 - len(parts)))


def render_manifest(base_url: str) -> str:
    base_url = base_url.rstrip("/")

    def q(path: str) -> str:
        return quoteattr(f"{base_url}/{path}")

    return f"""<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xsi:type="TaskPaneApp">
  <Id>{ADDIN_ID}</Id>
  <Version>{_manifest_version()}</Version>
  <ProviderName>Chriesibaum</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="{DISPLAY_NAME}"/>
  <Description DefaultValue="Lets local AI agents read and edit this document live, as tracked changes."/>
  <IconUrl DefaultValue={q("assets/icon-32.png")}/>
  <HighResolutionIconUrl DefaultValue={q("assets/icon-64.png")}/>
  <SupportUrl DefaultValue={q("taskpane.html")}/>
  <AppDomains>
    <AppDomain>{escape(base_url)}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Document"/>
  </Hosts>
  <DefaultSettings>
    <SourceLocation DefaultValue={q("taskpane.html")}/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
</OfficeApp>
"""


def sideload_macos(base_url: str, wef_dir: Path = WEF_DIR) -> Path:
    """Write the manifest into Word's wef folder; Word picks it up after a restart."""
    wef_dir.mkdir(parents=True, exist_ok=True)
    target = wef_dir / MANIFEST_NAME
    target.write_text(render_manifest(base_url), encoding="utf-8")
    return target
