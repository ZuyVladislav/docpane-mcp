// Build script for native/office-host.cpp -> bin/office-host.exe using MSVC + Windows SDK.
// Discovers Visual Studio automatically via vswhere.exe (works locally and on GitHub Actions).
import fs from 'node:fs';
import path from 'node:path';
import cp from 'node:child_process';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');
const srcFile = path.join(__dirname, 'office-host.cpp');
const binDir = path.join(repoRoot, 'bin');
const outExe = path.join(binDir, 'office-host.exe');
const outObj = path.join(binDir, 'office-host.obj');

if (process.platform !== 'win32') {
  console.log('Skipping native Windows office-host.exe build on non-Windows platform.');
  process.exit(0);
}

function findVsInstall() {
  const vswhereCandidates = [
    path.join(process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)', 'Microsoft Visual Studio', 'Installer', 'vswhere.exe'),
    path.join(process.env.ProgramFiles || 'C:\\Program Files', 'Microsoft Visual Studio', 'Installer', 'vswhere.exe'),
  ];
  for (const vswhere of vswhereCandidates) {
    if (!fs.existsSync(vswhere)) continue;
    const out = cp.execFileSync(
      vswhere,
      ['-latest', '-products', '*', '-requires', 'Microsoft.VisualStudio.Component.VC.Tools.x86.x64', '-property', 'installationPath'],
      { encoding: 'utf8' }
    ).trim();
    if (out && fs.existsSync(out)) return out;
  }
  const fallbackRoots = [
    'C:\\Program Files\\Microsoft Visual Studio\\2022\\Enterprise',
    'C:\\Program Files\\Microsoft Visual Studio\\2022\\Professional',
    'C:\\Program Files\\Microsoft Visual Studio\\2022\\Community',
    'C:\\Program Files\\Microsoft Visual Studio\\2022\\BuildTools',
  ];
  for (const dir of fallbackRoots) {
    if (fs.existsSync(path.join(dir, 'VC', 'Tools', 'MSVC'))) return dir;
  }
  throw new Error('Visual Studio with MSVC x64 C++ tools not found.');
}

function latestSdkVersion(sdkBase) {
  const incRoot = path.join(sdkBase, 'Include');
  const libRoot = path.join(sdkBase, 'Lib');
  if (!fs.existsSync(incRoot)) throw new Error(`Windows SDK Include not found: ${incRoot}`);
  const versions = fs.readdirSync(incRoot, { withFileTypes: true })
    .filter(e => e.isDirectory() && /^10\./.test(e.name))
    .map(e => e.name)
    .sort((a, b) => b.localeCompare(a, undefined, { numeric: true }));
  for (const ver of versions) {
    const hasWin = fs.existsSync(path.join(incRoot, ver, 'um', 'windows.h'));
    const hasLib = fs.existsSync(path.join(libRoot, ver, 'um', 'x64', 'user32.lib'));
    if (hasWin && hasLib) return ver;
  }
  throw new Error(`No usable Windows 10/11 SDK with um/windows.h found in ${sdkBase}`);
}

function findCompilerEnv() {
  // If already running inside Developer Command Prompt / ilammy/msvc-dev-cmd, use existing cl.exe.
  if (process.env.VCINSTALLDIR && process.env.INCLUDE && process.env.LIB) {
    try {
      const clPath = cp.execSync('where cl.exe', { encoding: 'utf8' }).trim().split(/\r?\n/)[0];
      if (clPath && fs.existsSync(clPath)) {
        return { cl: clPath, env: { ...process.env, VSLANG: '1033' } };
      }
    } catch {}
  }

  const vsDir = findVsInstall();
  const vcRoot = path.join(vsDir, 'VC', 'Tools', 'MSVC');
  const vcVersions = fs.readdirSync(vcRoot, { withFileTypes: true })
    .filter(e => e.isDirectory())
    .map(e => e.name)
    .sort((a, b) => b.localeCompare(a, undefined, { numeric: true }));
  const vcDir = vcVersions
    .map(v => path.join(vcRoot, v))
    .find(d => fs.existsSync(path.join(d, 'bin', 'Hostx64', 'x64', 'cl.exe')) && fs.existsSync(path.join(d, 'include', 'vector')));
  if (!vcDir) throw new Error(`No usable MSVC x64 toolchain found in ${vcRoot}`);
  const cl = path.join(vcDir, 'bin', 'Hostx64', 'x64', 'cl.exe');

  const sdkBase = path.join(process.env['ProgramFiles(x86)'] || 'C:\\Program Files (x86)', 'Windows Kits', '10');
  const verName = latestSdkVersion(sdkBase);
  const sdkIncludeVer = path.join(sdkBase, 'Include', verName);
  const sdkLibVer = path.join(sdkBase, 'Lib', verName);

  const include = [
    path.join(vcDir, 'include'),
    path.join(vcDir, 'atlmfc', 'include'),
    path.join(sdkIncludeVer, 'ucrt'),
    path.join(sdkIncludeVer, 'shared'),
    path.join(sdkIncludeVer, 'um'),
  ].filter(p => fs.existsSync(p));

  const lib = [
    path.join(vcDir, 'lib', 'x64'),
    path.join(vcDir, 'atlmfc', 'lib', 'x64'),
    path.join(sdkLibVer, 'ucrt', 'x64'),
    path.join(sdkLibVer, 'um', 'x64'),
  ].filter(p => fs.existsSync(p));

  return {
    cl,
    env: {
      ...process.env,
      VSLANG: '1033',
      INCLUDE: include.join(';'),
      LIB: lib.join(';'),
    },
  };
}

fs.mkdirSync(binDir, { recursive: true });
const { cl, env } = findCompilerEnv();
const args = [
  '/nologo',
  '/utf-8',
  '/std:c++17',
  '/EHsc',
  '/O2',
  '/MT',
  '/W4',
  '/wd4100',
  srcFile,
  `/Fo${outObj}`,
  `/Fe${outExe}`,
  '/link',
  '/SUBSYSTEM:WINDOWS',
  'ole32.lib',
  'oleaut32.lib',
  'oleacc.lib',
  'uuid.lib',
  'user32.lib',
  'gdi32.lib',
  'advapi32.lib',
  'comdlg32.lib',
  'windowscodecs.lib',
];

console.log(`Compiling ${path.relative(repoRoot, srcFile)} -> ${path.relative(repoRoot, outExe)}`);
const res = cp.spawnSync(cl, args, { cwd: binDir, env, encoding: 'utf8', windowsHide: true });
if (res.stdout) process.stdout.write(res.stdout);
if (res.stderr) process.stderr.write(res.stderr);
if (res.status !== 0) {
  process.exit(res.status || 1);
}
try { fs.unlinkSync(outObj); } catch {}
const size = fs.statSync(outExe).size;
console.log(`Built ${outExe} (${(size / 1024).toFixed(1)} KB)`);
