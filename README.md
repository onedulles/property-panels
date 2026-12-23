
# property-panels<?xml version="1.0" encoding="UTF-8"?>
<!-- Property Work Orders - Excel add-in setup file. Pages are hosted at https://onedulles.github.io/property-panels/ -->
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">
  <Id>90266e4d-e456-44f5-8f8f-52e4559e646a</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>Property Administration</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="Property Work Orders"/>
  <Description DefaultValue="Home, My Queue and Work Order Hub panels for the property workbooks."/>
  <IconUrl DefaultValue="https://onedulles.github.io/property-panels/assets/icon-32.png"/>
  <HighResolutionIconUrl DefaultValue="https://onedulles.github.io/property-panels/assets/icon-64.png"/>
  <SupportUrl DefaultValue="https://onedulles.github.io/property-panels/taskpane.html"/>
  <AppDomains>
    <AppDomain>https://onedulles.github.io</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Workbook"/>
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.9">
      <Set Name="ExcelApi" MinVersion="1.9"/>
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="https://onedulles.github.io/property-panels/taskpane.html"/>
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Workbook">
        <DesktopFormFactor>
          <FunctionFile resid="Taskpane.Url"/>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="PWO.Group">
                <Label resid="Group.Label"/>
                <Icon>
                  <bt:Image size="16" resid="Icon.16"/>
                  <bt:Image size="32" resid="Icon.32"/>
                  <bt:Image size="80" resid="Icon.80"/>
                </Icon>
                <Control xsi:type="Button" id="PWO.Open">
                  <Label resid="Button.Label"/>
                  <Supertip>
                    <Title resid="Button.Label"/>
                    <Description resid="Button.Tip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16"/>
                    <bt:Image size="32" resid="Icon.32"/>
                    <bt:Image size="80" resid="Icon.80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>PWO.Pane</TaskpaneId>
                    <SourceLocation resid="Taskpane.Url"/>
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
        <bt:Image id="Icon.16" DefaultValue="https://onedulles.github.io/property-panels/assets/icon-16.png"/>
        <bt:Image id="Icon.32" DefaultValue="https://onedulles.github.io/property-panels/assets/icon-32.png"/>
        <bt:Image id="Icon.80" DefaultValue="https://onedulles.github.io/property-panels/assets/icon-80.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Taskpane.Url" DefaultValue="https://onedulles.github.io/property-panels/taskpane.html"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="Group.Label" DefaultValue="Work Orders"/>
        <bt:String id="Button.Label" DefaultValue="Open Work Orders"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Button.Tip" DefaultValue="Opens the Home, My Queue and Work Order Hub panel beside this workbook."/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>

/* Property Work Orders panel - notebook-paper look: white, light blue lines, color only for status and buttons */
:root {
  --red: #E4002B; --navy: #1D1740; --teal: #0093AD; --green: #007C58; --gold: #F1B434;
  --brick: #8E1000; --sky: #40AEC2; --line: #9dc3e6; --pale: #FDEEEE; --tint: #F3FAFC; --text: #1A1A1A; --soft: #5A6A75;
}
* { box-sizing: border-box; }
html, body { margin: 0; padding: 0; background: #FFFFFF; color: var(--text); font: 13px/1.4 "Segoe UI", Arial, sans-serif; }
#app { display: flex; min-height: 100vh; }

/* Sidebar navigation */
#rail { flex: 0 0 62px; background: #FFFFFF; border-right: 2px solid var(--red); display: flex; flex-direction: column; gap: 2px; padding: 6px 4px; position: sticky; top: 0; height: 100vh; }
.nav { border: none; background: transparent; border-radius: 8px; padding: 6px 2px; cursor: pointer; display: flex; flex-direction: column; align-items: center; color: var(--text); font: inherit; }
.nav .ico { font-size: 18px; line-height: 22px; }
.nav .lbl { font-size: 10.5px; }
.nav:hover { background: var(--tint); }
.nav.on { background: var(--navy); color: #FFFFFF; }
.nav.refresh { margin-top: auto; }

#main { flex: 1 1 auto; min-width: 0; padding: 8px 10px 40px; }
#top { display: flex; align-items: center; gap: 8px; border-bottom: 1px solid var(--line); padding-bottom: 6px; margin-bottom: 8px; }
#logo { height: 26px; }
#prop { font-weight: 700; font-size: 14px; border-left: 5px solid var(--red); padding-left: 6px; }
#who-wrap { font-size: 12px; color: var(--soft); margin-top: 2px; }
select, input, textarea { font: inherit; color: var(--text); border: 1px solid var(--line); border-radius: 6px; padding: 4px 6px; background: #FFFFFF; width: 100%; }
select { border-color: var(--green); }
#me { width: auto; padding: 1px 4px; }
textarea { resize: vertical; }

h1 { font-size: 16px; margin: 4px 0 8px; }
h2 { font-size: 14px; margin: 10px 0 6px; }
small, .soft { color: var(--soft); }

/* New work order banner */
.banner { border: 2px solid var(--red); border-radius: 10px; padding: 6px 10px; background: #FFF4E0; margin-bottom: 8px; }
.banner strong { color: var(--red); }
.banner .item { display: block; width: 100%; text-align: left; border: none; background: transparent; padding: 3px 0; cursor: pointer; font: inherit; color: var(--text); }
.tag-new { display: inline-block; font-size: 10.5px; font-weight: 700; padding: 0 6px; border-radius: 9px; background: var(--red); color: #FFFFFF; margin-right: 5px; }

/* KPI tiles */
.tiles { display: grid; grid-template-columns: repeat(auto-fill, minmax(92px, 1fr)); gap: 6px; margin-bottom: 8px; }
.tile { border: none; border-left: 4px solid var(--navy); background: transparent; text-align: left; padding: 2px 8px; cursor: pointer; font: inherit; color: var(--text); }
.tile b { display: block; font-size: 20px; line-height: 24px; }
.tile small { font-size: 11px; }

/* Cards and ruled lists */
.card { border: 1px solid var(--line); border-radius: 8px; padding: 8px; margin-bottom: 8px; }
.card h2 { margin-top: 0; }
.row { display: grid; grid-template-columns: 10px 1fr auto; gap: 6px; align-items: center; border-bottom: 1px solid var(--line); padding: 3px 2px; cursor: pointer; }
.row:nth-child(even) { background: var(--tint); }
.row .t { white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.dot { width: 9px; height: 9px; border-radius: 5px; display: inline-block; }
.more { font-size: 11px; color: var(--soft); margin-top: 3px; }
.empty { color: var(--soft); font-size: 12px; padding: 4px 0; }

/* Status chip */
.chip { display: inline-flex; align-items: center; gap: 4px; font-size: 11px; font-weight: 600; padding: 1px 8px; border-radius: 10px; color: #FFFFFF; }

/* Queue columns */
.people { display: flex; gap: 6px; flex-wrap: wrap; margin-bottom: 8px; }
.pill { border: 1px solid var(--line); background: #FFFFFF; border-radius: 14px; padding: 3px 12px; cursor: pointer; font: inherit; }
.pill.on { background: var(--navy); color: #FFFFFF; border-color: var(--navy); }
.phase { margin-bottom: 10px; }
.phase-head { display: flex; align-items: center; gap: 6px; border-top: 4px solid; border-radius: 6px; padding: 4px 8px; font-weight: 700; margin-bottom: 6px; }
.phase-head .n { margin-left: auto; border-radius: 10px; padding: 0 8px; color: #FFFFFF; font-size: 12px; }
.wo { border: 1px solid var(--line); border-left: 5px solid; border-radius: 6px; padding: 5px 8px; margin-bottom: 5px; cursor: pointer; background: #FFFFFF; }
.wo.new { border: 2px solid var(--red); border-left: 5px solid var(--red); }
.wo .id { font-size: 11.5px; font-weight: 700; }
.wo .due { float: right; font-size: 11px; border: 1px solid var(--line); border-radius: 9px; padding: 0 6px; }
.wo .due.late { background: var(--red); color: #FFFFFF; border-color: var(--red); }
.wo .d { font-size: 12.5px; margin-top: 2px; }
.wo .role { font-size: 11.5px; font-weight: 600; margin-top: 2px; }

/* Buttons */
.btns { display: flex; gap: 6px; flex-wrap: wrap; margin: 6px 0; }
.btn { border: none; border-radius: 8px; padding: 6px 12px; font: inherit; font-weight: 600; cursor: pointer; color: #FFFFFF; background: var(--navy); }
.btn.red { background: var(--red); } .btn.green { background: var(--green); } .btn.gold { background: var(--gold); color: var(--navy); }
.btn.teal { background: var(--teal); } .btn.brick { background: var(--brick); }
.btn.line { background: #FFFFFF; color: var(--text); border: 1px solid var(--line); }
.btn:disabled { opacity: 0.5; cursor: not-allowed; }

/* Forms */
.form { border-top: 4px solid var(--navy); padding-top: 6px; }
.f { margin-bottom: 6px; }
.f label { display: block; font-size: 11.5px; font-weight: 600; margin-bottom: 1px; }
.auto { border: 1px dashed var(--green); border-radius: 6px; padding: 4px 6px; color: var(--green); font-weight: 700; }
.two { display: grid; grid-template-columns: 1fr 1fr; gap: 6px; }

/* Detail */
dl.kv { display: grid; grid-template-columns: max-content 1fr; gap: 2px 10px; margin: 6px 0; font-size: 12.5px; }
dl.kv dt { color: var(--soft); }
dl.kv dd { margin: 0; }
.phases { display: grid; grid-template-columns: 1fr 1fr; gap: 5px; margin: 6px 0; }
.ph { border: 1px solid var(--line); border-top: 4px solid var(--line); border-radius: 6px; padding: 4px 6px; font-size: 11.5px; }
.ph.now { border-top-color: var(--gold); background: #FDF6E7; }
.ph.done { border-top-color: var(--green); }
.ph ul { margin: 2px 0 0; padding-left: 14px; }
.box { border: 1px solid var(--line); border-radius: 6px; padding: 6px; white-space: pre-wrap; font-size: 12.5px; }
.search { margin-bottom: 6px; }

#toast { position: fixed; left: 72px; right: 10px; bottom: 8px; background: var(--green); color: #FFFFFF; border-radius: 8px; padding: 6px 10px; font-weight: 600; display: none; }
#toast.err { background: var(--red); }

<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Property Work Orders</title>
  <script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
  <link rel="stylesheet" href="style.css">
</head>
<body>
  <div id="app">
    <nav id="rail" aria-label="Pages">
      <button class="nav on" data-page="home" title="Home"><span class="ico">🏠</span><span class="lbl">Home</span></button>
      <button class="nav" data-page="queue" title="My Queue"><span class="ico">📋</span><span class="lbl">My Queue</span></button>
      <button class="nav" data-page="hub" title="Work Order Hub"><span class="ico">🧰</span><span class="lbl">Hub</span></button>
      <button class="nav" data-page="new" title="New work order"><span class="ico">＋</span><span class="lbl">New</span></button>
      <button class="nav" data-page="email" title="Log an email request"><span class="ico">📧</span><span class="lbl">Email</span></button>
      <button class="nav refresh" id="refresh" title="Refresh from the workbook"><span class="ico">⟳</span><span class="lbl">Refresh</span></button>
    </nav>
    <main id="main">
      <header id="top">
        <img id="logo" src="assets/logo.png" alt="Cushman &amp; Wakefield" onerror="this.style.display='none'">
        <div>
          <div id="prop">Loading…</div>
          <div id="who-wrap">I am:
            <select id="me" aria-label="Who is using this panel"></select>
          </div>
        </div>
      </header>
      <div id="banner"></div>
      <div id="page"></div>
      <div id="toast" role="status" aria-live="polite"></div>
    </main>
  </div>
  <script src="app.js"></script>
</body>
</html>
