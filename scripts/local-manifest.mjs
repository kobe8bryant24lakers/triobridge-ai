import { readFile, writeFile, rename, lstat, mkdir, unlink } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { randomUUID } from 'node:crypto';
import { enforcePrivatePath } from './private-local-permissions.mjs';

export const LOCAL_MANIFEST_ID = 'd7cf6e8b-6d03-4a54-9c31-5b7d5427618e';

// Mac's Add-ins menu doesn't reliably reopen a dismissed developer pane.
// Keep the base manifest usable by hosts without add-in commands. All three
// buttons share the same private URL and the document's auto-open pane ID.
function macRibbon(source) {
  const sizes = [16, 32, 80];
  const icon = `<Icon>${sizes.map((size) => `<bt:Image size="${size}" resid="Trio.Icon${size}"/>`).join('')}</Icon>`;
  const hosts = ['Document', 'Workbook', 'Presentation'].map(
    (host) => `<Host xsi:type="${host}">
      <DesktopFormFactor>
        <ExtensionPoint xsi:type="PrimaryCommandSurface">
          <OfficeTab id="TabHome">
            <Group id="Trio.${host}.Group">
              <Label resid="Trio.Group"/>
              ${icon}
              <Control xsi:type="Button" id="Trio.${host}.Open">
                <Label resid="Trio.Open"/>
                <Supertip><Title resid="Trio.Open"/><Description resid="Trio.Description"/></Supertip>
                ${icon}
                <Action xsi:type="ShowTaskpane">
                  <TaskpaneId>Office.AutoShowTaskpaneWithDocument</TaskpaneId>
                  <SourceLocation resid="Trio.Pane"/>
                </Action>
              </Control>
            </Group>
          </OfficeTab>
        </ExtensionPoint>
      </DesktopFormFactor>
    </Host>`,
  );
  return `<VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
      xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xsi:type="VersionOverridesV1_0">
    <Hosts>${hosts.join('\n')}</Hosts>
    <Resources>
      <bt:Images>${sizes.map((size) => `<bt:Image id="Trio.Icon${size}" DefaultValue="https://localhost:3000/icon-${size}.png"/>`).join('')}</bt:Images>
      <bt:Urls><bt:Url id="Trio.Pane" DefaultValue="${source}"/></bt:Urls>
      <bt:ShortStrings>
        <bt:String id="Trio.Group" DefaultValue="TrioBridge AI"/>
        <bt:String id="Trio.Open" DefaultValue="打开三桥 AI">
          <bt:Override Locale="en-US" Value="Open TrioBridge AI"/>
        </bt:String>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="Trio.Description" DefaultValue="打开三桥 AI 本机共享窗格">
          <bt:Override Locale="en-US" Value="Open the TrioBridge AI local task pane"/>
        </bt:String>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>`;
}

export function renderLocalManifest(template, capability, platform = process.platform) {
  if (!/^[a-f0-9]{64}$/.test(capability)) throw new Error('Invalid local installation capability.');
  if (!template.includes(`<Id>${LOCAL_MANIFEST_ID}</Id>`))
    throw new Error('The manifest is not the TrioBridge local app.');
  const entries = [...template.matchAll(/<SourceLocation\s+DefaultValue="([^"]+)"\s*\/>/g)];
  if (entries.length !== 1) throw new Error('Expected one local app source location.');
  const url = new URL(entries[0][1].replaceAll('&amp;', '&'));
  if (
    url.origin !== 'https://localhost:3000' ||
    url.pathname !== '/' ||
    url.hash ||
    url.search !== '?office=1'
  )
    throw new Error('The local app must use its fixed HTTPS loopback origin.');
  url.hash = `local-token=${capability}`;
  const source = url.href.replaceAll('&', '&amp;');
  const manifest = template
    .replace(entries[0][0], `<SourceLocation DefaultValue="${source}" />`)
    .replace(
      'DisplayName DefaultValue="TrioBridge AI · 三桥 AI"',
      'DisplayName DefaultValue="TrioBridge AI · 三桥 AI（本机共享）"',
    );
  if (platform !== 'darwin') return manifest;
  if (manifest.includes('<VersionOverrides') || !manifest.includes('</OfficeApp>'))
    throw new Error('Expected a base Office manifest without ribbon overrides.');
  return manifest.replace('</OfficeApp>', `  ${macRibbon(source)}\n</OfficeApp>`);
}

export async function preflightLocalManifest(destination) {
  try {
    const parent = await lstat(dirname(destination));
    if (
      !parent.isDirectory() ||
      parent.isSymbolicLink() ||
      (process.getuid && parent.uid !== process.getuid())
    )
      throw new Error('The local manifest directory is not owned by the current user.');
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
  try {
    const info = await lstat(destination);
    if (
      !info.isFile() ||
      info.isSymbolicLink() ||
      (process.getuid && info.uid !== process.getuid())
    )
      throw new Error('Refusing to replace an unsafe local manifest.');
    if (!(await readFile(destination, 'utf8')).includes(`<Id>${LOCAL_MANIFEST_ID}</Id>`))
      throw new Error('A different app owns the destination manifest.');
  } catch (error) {
    if (error.code !== 'ENOENT') throw error;
  }
}

/** These files contain an installation capability, not a model key; keep them private. */
export async function writePrivateLocalManifest(destination, manifest) {
  await preflightLocalManifest(destination);
  const created = await mkdir(dirname(destination), { recursive: true });
  await enforcePrivatePath(dirname(destination), 'directory', { created: created !== undefined });
  const temporary = join(dirname(destination), `.triobridge-${randomUUID()}.tmp`);
  try {
    await writeFile(temporary, manifest, { mode: 0o600, flag: 'wx' });
    await enforcePrivatePath(temporary, 'file', { created: true });
    await rename(temporary, destination);
    await enforcePrivatePath(destination, 'file');
  } finally {
    await unlink(temporary).catch(() => {});
  }
}
