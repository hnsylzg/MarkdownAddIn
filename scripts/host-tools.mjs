/**
 * MarkdownAddIn 构建与注册命令：
 *   node scripts/host-tools.mjs build-addin    构建前端 + OneNote COM 加载项
 *   node scripts/host-tools.mjs package-addin  生成 MSI 安装包
 *   node scripts/host-tools.mjs register       注册到当前用户 OneNote
 *   node scripts/host-tools.mjs unregister     卸载当前用户注册
 */
import { spawn } from 'node:child_process'
import { createHash } from 'node:crypto'
import fs from 'node:fs/promises'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const isWindows = process.platform === 'win32'
const npmCommand = isWindows ? 'npm.cmd' : 'npm'

async function resolveDotnetCommand() {
  if (process.env.MARKDOWN_ADDIN_DOTNET) return process.env.MARKDOWN_ADDIN_DOTNET
  if (isWindows) {
    const candidate = path.join(process.env.ProgramFiles || 'C:\\Program Files', 'dotnet', 'dotnet.exe')
    try {
      await fs.access(candidate)
      return candidate
    } catch { /* 回退到 PATH 中的 dotnet */ }
  }
  return 'dotnet'
}

const dotnetCommand = await resolveDotnetCommand()
const dotnetEnv = {
  ...process.env,
  DOTNET_CLI_TELEMETRY_OPTOUT: '1',
  DOTNET_NOLOGO: '1',
  DOTNET_SKIP_FIRST_TIME_EXPERIENCE: '1',
}

function run(command, args, { env = process.env, shell = false } = {}) {
  console.log(`> ${command} ${args.join(' ')}`)
  return new Promise((resolve, reject) => {
    const child = spawn(command, args, { cwd: root, env, shell, stdio: 'inherit' })
    child.on('error', reject)
    child.on('exit', (code, signal) => {
      if (code === 0) resolve()
      else reject(new Error(`${command} 退出（${signal ?? code}）`))
    })
  })
}

function npm(args) {
  return run(npmCommand, args, { shell: isWindows })
}

async function findFile(startDir, fileName) {
  const entries = await fs.readdir(startDir, { withFileTypes: true })
  for (const entry of entries) {
    const full = path.join(startDir, entry.name)
    if (entry.isDirectory()) {
      const found = await findFile(full, fileName)
      if (found) return found
    } else if (entry.name === fileName) return full
  }
  return null
}

async function assertX64Assembly(assembly) {
  const handle = await fs.open(assembly, 'r')
  try {
    const dosHeader = Buffer.alloc(64)
    await handle.read(dosHeader, 0, dosHeader.length, 0)
    const peOffset = dosHeader.readUInt32LE(0x3c)
    const machineBytes = Buffer.alloc(2)
    await handle.read(machineBytes, 0, 2, peOffset + 4)
    const machine = machineBytes.readUInt16LE(0)
    if (machine !== 0x8664) {
      throw new Error(`加载项不是 x64（PE machine 0x${machine.toString(16).padStart(4, '0')}），请检查 PlatformTarget`)
    }
  } finally {
    await handle.close()
  }
}

function addinAssemblyPath() {
  return path.join(root, 'desktop', 'MarkdownAddIn', 'bin', 'Release', 'net462', 'MarkdownAddIn.dll')
}

async function buildAddin() {
  await npm(['run', 'build'])
  await run(dotnetCommand, ['build', 'desktop/MarkdownAddIn/MarkdownAddIn.csproj', '-c', 'Release'], { env: dotnetEnv })

  const assembly = addinAssemblyPath()
  try {
    await fs.access(assembly)
  } catch {
    throw new Error(`没有找到 MarkdownAddIn.dll（${assembly}）`)
  }
  await assertX64Assembly(assembly)

  // OneNote PIA 必须随加载项一起部署（DllHost 通过 AssemblyResolve 从同目录加载）
  try {
    await fs.access(path.join(path.dirname(assembly), 'Microsoft.Office.Interop.OneNote.dll'))
  } catch {
    throw new Error('输出目录缺少 Microsoft.Office.Interop.OneNote.dll（OneNote PIA），请检查项目引用与 CopyLocal 设置')
  }

  // The add-in loads dist/index.html (standalone UI) and dist/converter.html
  // (hidden in-place converter) from beside its .NET Framework assembly.
  const publishDist = path.join(path.dirname(assembly), 'dist')
  await fs.rm(publishDist, { recursive: true, force: true })
  await fs.cp(path.join(root, 'dist'), publishDist, { recursive: true })
  await fs.access(path.join(publishDist, 'index.html'))
  await fs.access(path.join(publishDist, 'converter.html'))

  console.log(`加载项编译完成（x64，.NET Framework 4.6.2）：${assembly}`)
  console.log(`前端资源已复制到：${publishDist}`)
}

async function walkFiles(dir, base = dir) {
  const result = []
  for (const entry of await fs.readdir(dir, { withFileTypes: true })) {
    const full = path.join(dir, entry.name)
    if (entry.isDirectory()) result.push(...await walkFiles(full, base))
    else result.push(path.relative(base, full).split(path.sep).join('\\'))
  }
  return result
}

async function writeChecksums(dir, outputFile) {
  const files = (await walkFiles(dir)).filter((file) => file !== 'SHA256SUMS.txt').sort()
  const lines = []
  for (const relative of files) {
    const bytes = await fs.readFile(path.join(dir, ...relative.split('\\')))
    lines.push(`${createHash('sha256').update(bytes).digest('hex')}  ${relative}`)
  }
  await fs.writeFile(outputFile, `${lines.join('\n')}\n`, 'utf8')
}

function xmlEscape(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
}

function shortMsiId(prefix, key) {
  return `${prefix}_${createHash('sha1').update(key).digest('hex').slice(0, 16)}`
}

function deterministicMsiGuid(key) {
  const bytes = createHash('sha1').update(`MarkdownAddIn:${key}`).digest().subarray(0, 16)
  bytes[6] = (bytes[6] & 0x0f) | 0x50
  bytes[8] = (bytes[8] & 0x3f) | 0x80
  const hex = bytes.toString('hex').toUpperCase()
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20, 32)}}`
}

function buildPayloadTree(files) {
  const root = { rel: '', name: '', children: new Map(), files: [] }
  for (const relative of files) {
    const parts = relative.split('\\')
    const name = parts.pop()
    let node = root
    let rel = ''
    for (const part of parts) {
      rel = rel ? `${rel}/${part}` : part
      let child = node.children.get(part)
      if (!child) {
        child = { rel, name: part, children: new Map(), files: [] }
        node.children.set(part, child)
      }
      node = child
    }
    node.files.push({ relative, name })
  }
  return root
}

function renderPayloadDirectories(node, indent, payloadRoot, componentIds) {
  const lines = []
  for (const child of node.children.values()) {
    lines.push(`${indent}<Directory Id="${shortMsiId('D', child.rel)}" Name="${xmlEscape(child.name)}">`)
    lines.push(...renderPayloadDirectories(child, `${indent}  `, payloadRoot, componentIds))
    lines.push(`${indent}</Directory>`)
  }
  for (const file of node.files) {
    const componentId = shortMsiId('C', file.relative)
    const fileId = shortMsiId('F', file.relative)
    const source = path.join(payloadRoot, ...file.relative.split('\\'))
    componentIds.push(componentId)
    lines.push(`${indent}<Component Id="${componentId}" Guid="${deterministicMsiGuid(file.relative)}">`)
    lines.push(`${indent}  <File Id="${fileId}" Source="${xmlEscape(source)}" KeyPath="yes" />`)
    lines.push(`${indent}</Component>`)
  }
  return lines
}

async function createMsi(stage, outputPath, version) {
  if (!isWindows) throw new Error('MSI 安装包仅支持在 Windows 上构建')

  const files = (await walkFiles(stage)).sort()
  if (files.length === 0) throw new Error('MSI 载荷为空')

  const tree = buildPayloadTree(files)
  const componentIds = []
  const directoryLines = renderPayloadDirectories(tree, '      ', stage, componentIds).join('\n')
  const componentRefs = componentIds.map((id) => `      <ComponentRef Id="${id}" />`).join('\n')

  const clsid = '{6B5D8C2E-9A44-4B7F-8C31-3D2E3F4A5B60}'
  const progId = 'MarkdownAddIn.AddIn'
  const assemblyName = 'MarkdownAddIn, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null'
  const addinKey = `Software\\Microsoft\\Office\\OneNote\\AddIns\\${progId}`
  const addinKey16 = `Software\\Microsoft\\Office\\16.0\\OneNote\\AddIns\\${progId}`
  const inprocKey = `Software\\Classes\\CLSID\\${clsid}\\InprocServer32`
  const appIdKey = `Software\\Classes\\AppID\\${clsid}`

  // Direct HKCU registry authoring replaces regsvr32/PowerShell custom actions.
  // Classic .NET Framework COM host (mscoree.dll) + empty DllSurrogate, matching
  // how proven OneNote add-ins load in OneNote's DllHost surrogate.
  const registration = `      <Component Id="MarkdownAddInRegistration" Guid="${deterministicMsiGuid('registry')}">
        <RegistryValue Root="HKCU" Key="Software\\Classes\\CLSID\\${clsid}" Type="string" Value="${progId}" KeyPath="yes" />
        <RegistryValue Root="HKCU" Key="Software\\Classes\\CLSID\\${clsid}" Name="AppID" Type="string" Value="${clsid}" />
        <RegistryValue Root="HKCU" Key="${inprocKey}" Type="string" Value="mscoree.dll" />
        <RegistryValue Root="HKCU" Key="${inprocKey}" Name="Assembly" Type="string" Value="${assemblyName}" />
        <RegistryValue Root="HKCU" Key="${inprocKey}" Name="Class" Type="string" Value="MarkdownAddIn.Connect" />
        <RegistryValue Root="HKCU" Key="${inprocKey}" Name="RuntimeVersion" Type="string" Value="v4.0.30319" />
        <RegistryValue Root="HKCU" Key="${inprocKey}" Name="ThreadingModel" Type="string" Value="Apartment" />
        <RegistryValue Root="HKCU" Key="${inprocKey}" Name="CodeBase" Type="string" Value="[INSTALLDIR]MarkdownAddIn.dll" />
        <RegistryValue Root="HKCU" Key="Software\\Classes\\CLSID\\${clsid}\\ProgID" Type="string" Value="${progId}" />
        <RegistryValue Root="HKCU" Key="${appIdKey}" Type="string" Value="" />
        <RegistryValue Root="HKCU" Key="${appIdKey}" Name="DllSurrogate" Type="string" Value="" />
        <RegistryValue Root="HKCU" Key="Software\\Classes\\${progId}" Type="string" Value="Markdown" />
        <RegistryValue Root="HKCU" Key="Software\\Classes\\${progId}\\CLSID" Type="string" Value="${clsid}" />
        <RegistryValue Root="HKCU" Key="${addinKey}" Name="FriendlyName" Type="string" Value="Markdown" />
        <RegistryValue Root="HKCU" Key="${addinKey}" Name="Description" Type="string" Value="Markdown editing and incremental write-back for OneNote" />
        <RegistryValue Root="HKCU" Key="${addinKey}" Name="LoadBehavior" Type="integer" Value="3" />
        <RegistryValue Root="HKCU" Key="${addinKey}" Name="CommandLineSafe" Type="integer" Value="1" />
        <RegistryValue Root="HKCU" Key="${addinKey16}" Name="FriendlyName" Type="string" Value="Markdown" />
        <RegistryValue Root="HKCU" Key="${addinKey16}" Name="Description" Type="string" Value="Markdown editing and incremental write-back for OneNote" />
        <RegistryValue Root="HKCU" Key="${addinKey16}" Name="LoadBehavior" Type="integer" Value="3" />
        <RegistryValue Root="HKCU" Key="${addinKey16}" Name="CommandLineSafe" Type="integer" Value="1" />
      </Component>`

  // Click-to-Run Office keeps its HKLM TypeLib entries virtualized, so the
  // DllHost COM surrogate cannot see them. A deferred custom action runs
  // scripts/register-office-typelibs.ps1 after files are installed; the script
  // only fills missing HKCU values, never overwrites existing entries, and
  // journals what it created. On uninstall the second action removes only those
  // journaled values (if unchanged), so other software's registrations survive.
  // Type libraries are intentionally NOT MSI registry components.
  const typeLibActions = `    <CustomAction Id="RegisterOfficeTypeLibs" Directory="INSTALLDIR" ExeCommand="&quot;[SystemFolder]wscript.exe&quot; //B //Nologo &quot;[INSTALLDIR]scripts\\run-powershell-hidden.vbs&quot; &quot;[INSTALLDIR]scripts\\register-office-typelibs.ps1&quot; -Quiet" Execute="deferred" Impersonate="yes" Return="ignore" />
    <CustomAction Id="UnregisterOfficeTypeLibs" Directory="INSTALLDIR" ExeCommand="&quot;[SystemFolder]wscript.exe&quot; //B //Nologo &quot;[INSTALLDIR]scripts\\run-powershell-hidden.vbs&quot; &quot;[INSTALLDIR]scripts\\register-office-typelibs.ps1&quot; -Unregister -Quiet" Execute="deferred" Impersonate="yes" Return="ignore" />
`

  const wxs = `<?xml version="1.0" encoding="utf-8"?>
<Wix xmlns="http://wixtoolset.org/schemas/v4/wxs">
  <Package Name="MarkdownAddIn" Manufacturer="MarkdownAddIn" Version="${xmlEscape(version)}" Language="1033" UpgradeCode="{E7A4C1D2-5B6F-4C8A-9D3E-2F4B6C8D0E1A}" Scope="perUser">
    <SummaryInformation Description="MarkdownAddIn COM Add-in" />
    <MajorUpgrade AllowSameVersionUpgrades="yes" DowngradeErrorMessage="A newer version of MarkdownAddIn is already installed." />
    <MediaTemplate EmbedCab="yes" />
    <Property Id="MARKDOWN_ADDIN_OFFICEPLATFORM">
      <RegistrySearch Id="OfficePlatformMachine" Type="raw" Root="HKLM" Key="SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration" Name="Platform" />
    </Property>
    <Property Id="MARKDOWN_ADDIN_OFFICEPLATFORMCU">
      <RegistrySearch Id="OfficePlatformUser" Type="raw" Root="HKCU" Key="SOFTWARE\\Microsoft\\Office\\ClickToRun\\Configuration" Name="Platform" />
    </Property>
    <Launch Condition="VersionNT64" Message="MarkdownAddIn requires 64-bit Windows and 64-bit OneNote." />
    <Launch Condition="(NOT MARKDOWN_ADDIN_OFFICEPLATFORM OR MARKDOWN_ADDIN_OFFICEPLATFORM = &quot;x64&quot;) AND (NOT MARKDOWN_ADDIN_OFFICEPLATFORMCU OR MARKDOWN_ADDIN_OFFICEPLATFORMCU = &quot;x64&quot;)" Message="MarkdownAddIn requires 64-bit OneNote. Detected a 32-bit Office installation." />
${typeLibActions}    <InstallExecuteSequence>
      <Custom Action="RegisterOfficeTypeLibs" After="InstallFiles" Condition="NOT Installed OR REINSTALL" />
      <Custom Action="UnregisterOfficeTypeLibs" Before="RemoveFiles" Condition="REMOVE~=&quot;ALL&quot;" />
    </InstallExecuteSequence>
    <StandardDirectory Id="LocalAppDataFolder">
      <Directory Id="MarkdownAddInDir" Name="MarkdownAddIn">
        <Directory Id="INSTALLDIR" Name="AddIn" />
      </Directory>
    </StandardDirectory>
    <Feature Id="Main" Title="MarkdownAddIn" Level="1">
      <ComponentGroupRef Id="PayloadComponents" />
      <ComponentRef Id="MarkdownAddInRegistration" />
    </Feature>
  </Package>
  <Fragment>
    <DirectoryRef Id="INSTALLDIR">
${directoryLines}
    </DirectoryRef>
  </Fragment>
  <Fragment>
    <DirectoryRef Id="INSTALLDIR">
${registration}
    </DirectoryRef>
  </Fragment>
  <Fragment>
    <ComponentGroup Id="PayloadComponents">
${componentRefs}
    </ComponentGroup>
  </Fragment>
</Wix>
`

  const msiDir = path.join(path.dirname(outputPath), 'msi')
  await fs.mkdir(msiDir, { recursive: true })
  const wxsPath = path.join(msiDir, 'MarkdownAddIn.wxs')
  await fs.writeFile(wxsPath, wxs, 'utf8')
  await fs.rm(outputPath, { force: true })

  try {
    await run(dotnetCommand, ['tool', 'restore'], { env: dotnetEnv })
  } catch (error) {
    throw new Error(`无法还原 WiX 工具（${error.message}）。请先执行 dotnet tool restore`)
  }
  await run(
    dotnetCommand,
    ['tool', 'run', 'wix', '--', 'build', '-arch', 'x64', '-o', outputPath, wxsPath],
    { env: dotnetEnv },
  )

  const stat = await fs.stat(outputPath)
  if (!stat.size) throw new Error('生成的 MSI 文件为空')
  return outputPath
}

function parsePackageVersion(text) {
  try {
    const version = JSON.parse(text).version
    if (typeof version === 'string' && /^\d+(\.\d+){0,3}$/.test(version)) return version
  } catch { /* 使用默认版本 */ }
  return '1.0.0'
}

async function packageAddin() {
  await buildAddin()

  const assembly = addinAssemblyPath()
  try {
    await fs.access(assembly)
  } catch {
    throw new Error(`没有找到 MarkdownAddIn.dll（${assembly}）`)
  }

  const setupRoot = path.join(root, 'release', 'MarkdownAddIn')
  const stage = path.join(setupRoot, 'payload')
  await fs.rm(setupRoot, { recursive: true, force: true })
  await fs.mkdir(stage, { recursive: true })
  await fs.cp(path.dirname(assembly), stage, { recursive: true })
  const scriptsStage = path.join(stage, 'scripts')
  await fs.mkdir(scriptsStage, { recursive: true })
  for (const name of ['register-addin.ps1', 'register-office-typelibs.ps1', 'run-powershell-hidden.vbs', 'unregister-addin.ps1', 'uninstall-addin.ps1']) {
    await fs.copyFile(path.join(root, 'scripts', name), path.join(scriptsStage, name))
  }

  // Integrity manifest helps distinguish a real tamper from an AV false positive.
  const checksums = path.join(setupRoot, 'SHA256SUMS.txt')
  await writeChecksums(stage, checksums)
  await fs.copyFile(checksums, path.join(stage, 'SHA256SUMS.txt'))

  const version = parsePackageVersion(await fs.readFile(path.join(root, 'package.json'), 'utf8'))
  const msi = path.join(setupRoot, 'MarkdownAddIn.msi')
  await createMsi(stage, msi, version)

  console.log(`安装包目录：${setupRoot}`)
  console.log(`MSI：${msi}`)
  console.log('已生成标准 MSI：双击安装即可，无需管理员权限，也可在“应用和功能”中卸载。')
}

function powershellScript(script) {
  const command = isWindows ? 'powershell.exe' : 'pwsh'
  return run(command, ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', path.join(root, 'scripts', script)])
}

const command = process.argv[2]
if (command === 'build-addin') await buildAddin()
else if (command === 'package-addin') await packageAddin()
else if (command === 'register') await powershellScript('register-addin.ps1')
else if (command === 'unregister') await powershellScript('unregister-addin.ps1')
else throw new Error(`未知命令：${command ?? '<空>'}`)
