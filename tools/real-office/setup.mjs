import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { APPS, PORT, TEST_ID, WORK, address } from './config.mjs';
import { excelFile, powerPointFile, withPane, wordFile } from './documents.mjs';

const base = await address();
const pane = `${base}/tools/real-office/pane.html`;
const icon = (size) => `${base}/icon-${size}.png`;
const strings = {
  group: 'TrioBridge Test',
  open: 'TrioBridge Test',
  about: 'Runs tests of TrioBridge in this file.',
};
const hosts = ['Document', 'Workbook', 'Presentation'].map((host) => {
  const image = `<Icon>${[16, 32, 80].map((size) => `<bt:Image size="${size}" resid="Test.Icon${size}"/>`).join('')}</Icon>`;
  return `<Host xsi:type="${host}"><DesktopFormFactor><ExtensionPoint xsi:type="PrimaryCommandSurface"><OfficeTab id="TabHome"><Group id="Test.${host}.Group"><Label resid="Test.Group"/>${image}<Control xsi:type="Button" id="Test.${host}.Open"><Label resid="Test.Open"/><Supertip><Title resid="Test.Open"/><Description resid="Test.About"/></Supertip>${image}<Action xsi:type="ShowTaskpane"><TaskpaneId>Office.AutoShowTaskpaneWithDocument</TaskpaneId><SourceLocation resid="Test.Pane"/></Action></Control></Group></OfficeTab></ExtensionPoint></DesktopFormFactor></Host>`;
});
const manifest = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
  <Id>${TEST_ID}</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>TrioBridge AI</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="TrioBridge Test" />
  <Description DefaultValue="${strings.about}" />
  <IconUrl DefaultValue="${icon(32)}" />
  <HighResolutionIconUrl DefaultValue="${icon(80)}" />
  <AppDomains><AppDomain>https://localhost:${PORT}</AppDomain></AppDomains>
  <Hosts><Host Name="Document" /><Host Name="Workbook" /><Host Name="Presentation" /></Hosts>
  <DefaultSettings><SourceLocation DefaultValue="${pane}" /></DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>${hosts.join('')}</Hosts>
    <Resources>
      <bt:Images>${[16, 32, 80].map((size) => `<bt:Image id="Test.Icon${size}" DefaultValue="${icon(size)}"/>`).join('')}</bt:Images>
      <bt:Urls><bt:Url id="Test.Pane" DefaultValue="${pane}"/></bt:Urls>
      <bt:ShortStrings><bt:String id="Test.Group" DefaultValue="${strings.group}"/><bt:String id="Test.Open" DefaultValue="${strings.open}"/></bt:ShortStrings>
      <bt:LongStrings><bt:String id="Test.About" DefaultValue="${strings.about}"/></bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
await mkdir(WORK, { recursive: true, mode: 0o700 });
await writeFile(join(WORK, 'triobridge-test.xml'), manifest, { mode: 0o600 });
await writeFile(join(WORK, 'TrioBridge scratch.docx'), withPane(wordFile(), 'word'));
await writeFile(join(WORK, 'TrioBridge scratch.xlsx'), withPane(excelFile(), 'xl'));
await writeFile(join(WORK, 'TrioBridge scratch.pptx'), withPane(await powerPointFile(), 'ppt'));

const folders = Object.values(APPS)
  .map((app) => `"$HOME/Library/Containers/com.microsoft.${app}/Data/Documents/wef"`)
  .join(' ');
const closed = `for app in "Microsoft Word" "Microsoft Excel" "Microsoft PowerPoint"; do
  if /usr/bin/pgrep -x "$app" >/dev/null; then echo "Please quit $app first."; exit 1; fi
done`;
await writeFile(
  join(WORK, 'Add TrioBridge Test.command'),
  `#!/bin/bash
set -euo pipefail
cd "$(dirname "$0")"
${closed}
for folder in ${folders}; do
  /bin/mkdir -p "$folder"
  /usr/bin/install -m 600 triobridge-test.xml "$folder/triobridge-test.xml"
done
echo "TrioBridge Test was added to Word, Excel and PowerPoint."
`,
  { mode: 0o755 },
);
await writeFile(
  join(WORK, 'Remove TrioBridge Test.command'),
  `#!/bin/bash
set -euo pipefail
${closed}
for folder in ${folders}; do /bin/rm -f "$folder/triobridge-test.xml"; done
echo "TrioBridge Test was removed."
`,
  { mode: 0o755 },
);
console.log(`Written to ${WORK}`);
