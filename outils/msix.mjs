// Paquets MSIX pour le Microsoft Store, à partir des applications Windows déjà construites.
//   node outils/msix.mjs texte=chemin/texte.exe tableur=chemin/tableur.exe diapo=chemin/diapo.exe
// L'identité vient de outils/microsoft-store.json. Le Store signe lui-même les paquets : aucune clé n'est nécessaire.
// SPDX-License-Identifier: MPL-2.0
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const id = JSON.parse(fs.readFileSync(path.join(root, 'outils/microsoft-store.json'), 'utf8'));
const kits = 'C:/Program Files (x86)/Windows Kits/10/bin';
const kit = fs.readdirSync(kits).filter((d) => fs.existsSync(`${kits}/${d}/x64/makeappx.exe`) && fs.existsSync(`${kits}/${d}/x64/makepri.exe`)).sort().at(-1);
const tool = (name, args) => execFileSync(`${kits}/${kit}/x64/${name}.exe`, args, { stdio: ['ignore', 'pipe', 'pipe'], encoding: 'utf8' });
const x = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;');

for (const arg of process.argv.slice(2)) {
  const [app, exe] = arg.split(/=(.*)/s);
  const conf = JSON.parse(fs.readFileSync(path.join(root, `apps/${app}/src-tauri/tauri.conf.json`), 'utf8'));
  // Le Store refuse un premier chiffre à 0 et réserve le quatrième : 0.2.4 devient 1.2.4.0.
  const [a, b, c] = conf.version.split('.').map(Number);
  const version = `${a + 1}.${b}.${c}.0`;
  const name = id.noms?.[app] ?? conf.productName;
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), `msix-${app}-`));
  const assets = path.join(dir, 'Assets');
  fs.mkdirSync(assets);
  const icons = path.join(root, `apps/${app}/src-tauri/icons`);
  const png = path.join(icons, 'icon.png');
  // Le menu Démarrer et la barre des tâches demandent plusieurs tailles ; sans elles, l'icône est floue.
  const resize = (size, out, pad = 1) => {
    const inner = Math.round(size * pad);
    execFileSync('ffmpeg', ['-loglevel', 'error', '-y', '-i', png, '-vf', `scale=${inner}:${inner}:flags=lanczos,format=rgba,pad=${size}:${size}:(ow-iw)/2:(oh-ih)/2:color=black@0`, '-frames:v', '1', path.join(assets, out)]);
  };
  for (const s of [100, 200, 400]) {
    resize(Math.round(44 * s / 100), `Square44x44Logo.scale-${s}.png`);
    resize(Math.round(150 * s / 100), `Square150x150Logo.scale-${s}.png`, 0.66);
    resize(Math.round(50 * s / 100), `StoreLogo.scale-${s}.png`);
  }
  for (const s of [16, 24, 32, 48, 256]) for (const alt of ['', '_altform-unplated', '_altform-lightunplated']) resize(s, `Square44x44Logo.targetsize-${s}${alt}.png`);

  const types = conf.bundle.fileAssociations;
  fs.writeFileSync(path.join(dir, 'AppxManifest.xml'), `<?xml version="1.0" encoding="utf-8"?>
<Package xmlns="http://schemas.microsoft.com/appx/manifest/foundation/windows10" xmlns:uap="http://schemas.microsoft.com/appx/manifest/uap/windows10" xmlns:rescap="http://schemas.microsoft.com/appx/manifest/foundation/windows10/restrictedcapabilities" IgnorableNamespaces="uap rescap">
  <Identity Name="${x(id.identites[app])}" Publisher="${x(id.publisher)}" Version="${version}" ProcessorArchitecture="x64"/>
  <Properties>
    <DisplayName>${x(name)}</DisplayName>
    <PublisherDisplayName>${x(id.publisherDisplayName)}</PublisherDisplayName>
    <Logo>Assets\\StoreLogo.png</Logo>
  </Properties>
  <Dependencies><TargetDeviceFamily Name="Windows.Desktop" MinVersion="10.0.17763.0" MaxVersionTested="10.0.26100.0"/></Dependencies>
  <Resources><Resource Language="fr-FR"/><Resource Language="en-US"/></Resources>
  <Applications>
    <Application Id="App" Executable="${app}.exe" EntryPoint="Windows.FullTrustApplication">
      <uap:VisualElements DisplayName="${x(name)}" Description="${x(conf.bundle.shortDescription)}" BackgroundColor="transparent" Square150x150Logo="Assets\\Square150x150Logo.png" Square44x44Logo="Assets\\Square44x44Logo.png"/>
      <Extensions>
${types.map((t) => `        <uap:Extension Category="windows.fileTypeAssociation"><uap:FileTypeAssociation Name="${t.ext[0]}"><uap:DisplayName>${x(t.description)}</uap:DisplayName><uap:SupportedFileTypes>${t.ext.map((e) => `<uap:FileType>.${e}</uap:FileType>`).join('')}</uap:SupportedFileTypes></uap:FileTypeAssociation></uap:Extension>`).join('\n')}
      </Extensions>
    </Application>
  </Applications>
  <!-- Application de bureau classique. Aucune capacité réseau n'est demandée. -->
  <Capabilities><rescap:Capability Name="runFullTrust"/>${app === 'diapo' ? '<DeviceCapability Name="microphone"/>' : ''}</Capabilities>
</Package>
`);
  const cfg = path.join(os.tmpdir(), `priconfig-${app}.xml`);
  tool('makepri', ['createconfig', '/cf', cfg, '/dq', 'fr-FR', '/pv', '10.0.0', '/o']);
  // Un seul paquet : toutes les tailles d'icônes restent dans le même index.
  fs.writeFileSync(cfg, fs.readFileSync(cfg, 'utf8').replace(/<packaging>[\s\S]*?<\/packaging>/, ''));
  tool('makepri', ['new', '/pr', dir, '/cf', cfg, '/of', path.join(dir, 'resources.pri'), '/mn', path.join(dir, 'AppxManifest.xml'), '/o']);
  fs.copyFileSync(exe, path.join(dir, `${app}.exe`));
  fs.copyFileSync(path.join(root, 'LICENSE'), path.join(dir, 'LICENSE.txt'));
  const outDir = path.join(root, 'installateurs');
  fs.mkdirSync(outDir, { recursive: true });
  const out = path.join(outDir, `${conf.productName}_${version}_x64.msix`);
  tool('makeappx', ['pack', '/o', '/d', dir, '/p', out]);
  fs.rmSync(dir, { recursive: true, force: true });
  fs.rmSync(cfg, { force: true });
  const draft = JSON.stringify([id.publisher, id.publisherDisplayName, id.identites[app]]).includes('A-REMPLACER');
  console.log(`${path.basename(out)}  ${(fs.statSync(out).size / 1048576).toFixed(1)} Mo${draft ? '  (identité provisoire : à refaire avec celle de Partner Center)' : ''}`);
}
