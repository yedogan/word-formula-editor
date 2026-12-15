// manifest.xml'i yayın adresine göre üretir.
// Kullanım: node scripts/build-manifest.mjs [BASE_URL]
import fs from 'node:fs';

const BASE = (process.argv[2] || 'https://yedogan.github.io/word-formula-editor').replace(/\/$/, '');
const origin = new URL(BASE).origin;
const VERSION = JSON.parse(fs.readFileSync(new URL('../package.json', import.meta.url))).version;

const xml = `<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">
  <Id>e14f5538-4ed0-4766-a0fd-b6c420641623</Id>
  <Version>${VERSION}.0</Version>
  <ProviderName>Yunus Emre Doğan</ProviderName>
  <DefaultLocale>tr-TR</DefaultLocale>
  <DisplayName DefaultValue="Formül Editörü" />
  <Description DefaultValue="Görsel editörle matematik formülü yazar ve Word'e yerel denklem olarak ekler." />
  <IconUrl DefaultValue="${BASE}/assets/icon-32.png" />
  <HighResolutionIconUrl DefaultValue="${BASE}/assets/icon-64.png" />
  <SupportUrl DefaultValue="${BASE}/" />
  <AppDomains>
    <AppDomain>${origin}</AppDomain>
  </AppDomains>
  <Hosts>
    <Host Name="Document" />
  </Hosts>
  <Requirements>
    <Sets DefaultMinVersion="1.3">
      <Set Name="WordApi" MinVersion="1.3" />
    </Sets>
  </Requirements>
  <DefaultSettings>
    <SourceLocation DefaultValue="${BASE}/taskpane.html?v=${VERSION}" />
  </DefaultSettings>
  <Permissions>ReadWriteDocument</Permissions>
  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <GetStarted>
            <Title resid="GetStarted.Title" />
            <Description resid="GetStarted.Description" />
            <LearnMoreUrl resid="Home.Url" />
          </GetStarted>
          <FunctionFile resid="Commands.Url" />
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabInsert">
              <Group id="FormulaGroup">
                <Label resid="Group.Label" />
                <Icon>
                  <bt:Image size="16" resid="Icon.16" />
                  <bt:Image size="32" resid="Icon.32" />
                  <bt:Image size="80" resid="Icon.80" />
                </Icon>
                <Control xsi:type="Button" id="FormulaButton">
                  <Label resid="Button.Label" />
                  <Supertip>
                    <Title resid="Button.Label" />
                    <Description resid="Button.Tooltip" />
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16" />
                    <bt:Image size="32" resid="Icon.32" />
                    <bt:Image size="80" resid="Icon.80" />
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>FormulaPane</TaskpaneId>
                    <SourceLocation resid="Taskpane.Url" />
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
        <bt:Image id="Icon.16" DefaultValue="${BASE}/assets/icon-16.png" />
        <bt:Image id="Icon.32" DefaultValue="${BASE}/assets/icon-32.png" />
        <bt:Image id="Icon.80" DefaultValue="${BASE}/assets/icon-80.png" />
      </bt:Images>
      <bt:Urls>
        <bt:Url id="Taskpane.Url" DefaultValue="${BASE}/taskpane.html?v=${VERSION}" />
        <bt:Url id="Commands.Url" DefaultValue="${BASE}/commands.html" />
        <bt:Url id="Home.Url" DefaultValue="${BASE}/" />
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GetStarted.Title" DefaultValue="Formül Editörü hazır" />
        <bt:String id="Group.Label" DefaultValue="Formül" />
        <bt:String id="Button.Label" DefaultValue="Formül Editörü" />
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="GetStarted.Description" DefaultValue="Ekle sekmesindeki Formül Editörü düğmesiyle paneli açın." />
        <bt:String id="Button.Tooltip" DefaultValue="Formül yazın ve Word'e denklem olarak ekleyin; eklenmiş bir formülü tıklayarak düzenleyin." />
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
`;
fs.writeFileSync(new URL('../manifest.xml', import.meta.url), xml);
console.log('manifest.xml →', BASE);
