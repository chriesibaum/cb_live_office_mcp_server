"""Add-in-only XML manifest for the Word task pane (spec §4.1, §9).

The manifest only points Word at the page the daemon serves on
`https://localhost:<port>`; it stores nothing in documents. `setup.py`
sideloads it (macOS: Word's `wef` folder, S1).
"""

from __future__ import annotations

from xml.sax.saxutils import escape, quoteattr

from . import __version__

# Fixed id, so re-sideloading replaces the add-in instead of duplicating it.
# Differs from the S1 spike's, so both can be installed side by side.
ADDIN_ID = "3f0c8a52-7c1e-4a8b-9d47-cb1105a5e0d1"
DISPLAY_NAME = "CB Live Office"
MANIFEST_NAME = "cb-live-office.xml"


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
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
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
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="CBLiveOffice.Group">
                <Label resid="CBLiveOffice.Label"/>
                <Icon>
                  <bt:Image size="16" resid="CBLiveOffice.Icon16"/>
                  <bt:Image size="32" resid="CBLiveOffice.Icon32"/>
                  <bt:Image size="80" resid="CBLiveOffice.Icon80"/>
                </Icon>
                <Control xsi:type="Button" id="CBLiveOffice.OpenPane">
                  <Label resid="CBLiveOffice.Label"/>
                  <Supertip>
                    <Title resid="CBLiveOffice.Label"/>
                    <Description resid="CBLiveOffice.Tip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="CBLiveOffice.Icon16"/>
                    <bt:Image size="32" resid="CBLiveOffice.Icon32"/>
                    <bt:Image size="80" resid="CBLiveOffice.Icon80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>CBLiveOffice.Taskpane</TaskpaneId>
                    <SourceLocation resid="CBLiveOffice.Taskpane.Url"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>
    <Resources>
      <bt:Images>
        <bt:Image id="CBLiveOffice.Icon16" DefaultValue={q("assets/icon-16.png")}/>
        <bt:Image id="CBLiveOffice.Icon32" DefaultValue={q("assets/icon-32.png")}/>
        <bt:Image id="CBLiveOffice.Icon80" DefaultValue={q("assets/icon-80.png")}/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="CBLiveOffice.Taskpane.Url" DefaultValue={q("taskpane.html")}/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="CBLiveOffice.Label" DefaultValue="{DISPLAY_NAME}"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="CBLiveOffice.Tip" DefaultValue="Open the pane that connects this document to local AI agents."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
"""

