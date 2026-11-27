"""Add-in-only XML manifest for sideloading into Word for Mac (wef folder)."""

from __future__ import annotations

from pathlib import Path
from xml.sax.saxutils import quoteattr

# Fixed id so re-sideloading replaces rather than duplicates the add-in.
ADDIN_ID = "6d1c5d3e-5b0e-4c8e-9a51-cb110e0ff1ce"

WEF_DIR = Path.home() / "Library/Containers/com.microsoft.Word/Data/Documents/wef"


def render_manifest(base_url: str) -> str:
    base_url = base_url.rstrip("/")
    q = lambda path: quoteattr(f"{base_url}/{path}")  # noqa: E731
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xsi:type="TaskPaneApp">
  <Id>{ADDIN_ID}</Id>
  <Version>0.0.1.0</Version>
  <ProviderName>Chriesibaum</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="CB Live Office S1 spike"/>
  <Description DefaultValue="S1 spike: localhost WSS bridge for live Word editing."/>
  <IconUrl DefaultValue={q("assets/icon-32.png")}/>
  <HighResolutionIconUrl DefaultValue={q("assets/icon-64.png")}/>
  <SupportUrl DefaultValue={q("taskpane.html")}/>
  <AppDomains>
    <AppDomain>{base_url}</AppDomain>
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


def sideload(base_url: str, wef_dir: Path = WEF_DIR) -> Path:
    wef_dir.mkdir(parents=True, exist_ok=True)
    target = wef_dir / "cb-live-office-s1-spike.xml"
    target.write_text(render_manifest(base_url), encoding="utf-8")
    return target
