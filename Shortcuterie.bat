<# :
    @echo off & setlocal DisableDelayedExpansion & Title Shortcuterie

    :: Windows version check (requires Windows 7 or later)
    for /f "tokens=2 delims=[]" %%v in ('ver') do for /f "tokens=2,3 delims=. " %%m in ("%%v") do (set "WINMAJOR=%%m" & set "WINMINOR=%%n")
    if not defined WINMAJOR set "WINMAJOR=0"
    if not defined WINMINOR set "WINMINOR=0"
    if %WINMAJOR% GTR 6 goto :winVersionOk
    if %WINMAJOR% EQU 6 if %WINMINOR% GEQ 1 goto :winVersionOk
    echo. & echo  [ERROR] This tool requires Windows 7 or later. & echo.
    pause
    exit /b 1
    :winVersionOk

    :: The script's path reaches PowerShell through the environment : as a quoted literal,
    :: an apostrophe in a folder name ("Outils d'admin") would end the string.
    set "SHORTCUTERIE_BAT=%~f0"
    :: Windows PowerShell of the system's own architecture (Sysnative : seen from a 32-bit program),
    :: else PowerShell 7 where it is the only one
    set "ps=pwsh"
    for %%d in (System32 Sysnative) do if exist "%SystemRoot%\%%d\WindowsPowerShell\v1.0\powershell.exe" set "ps=%SystemRoot%\%%d\WindowsPowerShell\v1.0\powershell.exe"
    "%ps%" -NoLogo -NoProfile -STA -WindowStyle Hidden -Command ^
        ^
        %= Create loading popup =% ^
        "$M=[Runtime.InteropServices.Marshal];" ^
        %= Dynamic assembly - AppDomain on .NET Framework, AssemblyBuilder on .NET =% ^
        "$n=New-Object Reflection.AssemblyName('W');$b=$null;" ^
        "try{$b=[AppDomain]::CurrentDomain.DefineDynamicAssembly($n,'Run')}" ^
        "catch{$b=[Reflection.Emit.AssemblyBuilder]::DefineDynamicAssembly($n,'Run')};" ^
        "$d=$b.DefineDynamicModule('W');" ^
        "$t=$d.DefineType('A','Public,Class');" ^
        "$z=$t.DefinePInvokeMethod('CreateWindowExW','user32.dll'," ^
        "'Public,Static,PinvokeImpl','Standard',([IntPtr])," ^
        "@([Int32],[String],[String],[Int32],[Int32],[Int32],[Int32],[Int32]," ^
        "[IntPtr],[IntPtr],[IntPtr],[IntPtr]),'Winapi','Unicode');" ^
        "$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128);" ^
        "$z=$t.DefinePInvokeMethod('ShowWindow','user32.dll'," ^
        "'Public,Static,PinvokeImpl','Standard',([Bool])," ^
        "@([IntPtr],[Int32]),'Winapi','Unicode');" ^
        "$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128);" ^
        "$z=$t.DefinePInvokeMethod('GetSystemMetrics','user32.dll'," ^
        "'Public,Static,PinvokeImpl','Standard',([Int32])," ^
        "@([Int32]),'Winapi','Unicode');" ^
        "$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128);" ^
        "$z=$t.DefinePInvokeMethod('SendMessageW','user32.dll'," ^
        "'Public,Static,PinvokeImpl','Standard',([IntPtr])," ^
        "@([IntPtr],[UInt32],[IntPtr],[IntPtr]),'Winapi','Unicode');" ^
        "$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128);" ^
        "$z=$t.DefinePInvokeMethod('GetStockObject','gdi32.dll'," ^
        "'Public,Static,PinvokeImpl','Standard',([IntPtr])," ^
        "@([Int32]),'Winapi','Unicode');" ^
        "$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128);" ^
        "$z=$t.DefinePInvokeMethod('InitCommonControlsEx','comctl32.dll'," ^
        "'Public,Static,PinvokeImpl','Standard',([Bool])," ^
        "@([IntPtr]),'Winapi','Unicode');" ^
        "$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128);" ^
        "$A=$t.CreateType();" ^
        "$sw=$A::GetSystemMetrics(0);$sh=$A::GetSystemMetrics(1);" ^
        "$hw=$A::CreateWindowExW(9,'#32770','Shortcuterie',0x10C00000," ^
        "[int](($sw-440)/2),[int](($sh-130)/2),440,130," ^
        "[IntPtr]::Zero,[IntPtr]::Zero,[IntPtr]::Zero,[IntPtr]::Zero);" ^
        "$null=$A::ShowWindow($hw,5);" ^
        "$pc=$M::AllocHGlobal(8);$M::WriteInt32($pc,0,8);$M::WriteInt32($pc,4,0x20);" ^
        "$null=$A::InitCommonControlsEx($pc);$M::FreeHGlobal($pc);" ^
        "$ft=$A::GetStockObject(17);" ^
        "$hl=$A::CreateWindowExW(0,'Static','Initializing...',0x50000000," ^
        "20,15,390,20,$hw,[IntPtr]::Zero,[IntPtr]::Zero,[IntPtr]::Zero);" ^
        "$null=$A::SendMessageW($hl,0x30,$ft,[IntPtr]::Zero);" ^
        "$hb=$A::CreateWindowExW(0,'msctls_progress32','',0x50000000," ^
        "20,42,390,24,$hw,[IntPtr]::Zero,[IntPtr]::Zero,[IntPtr]::Zero);" ^
        ^
        %= PowerShell self-read, skipping batch part =% ^
        "$batFile=$env:SHORTCUTERIE_BAT;& ([ScriptBlock]::Create([IO.File]::ReadAllText($batFile)))" & exit /b
    :: On the same line : this file may be another version by then, and cmd.exe would read on in it
#>

#region -- VERSION & PATHS -

$script:AppName       = "Shortcuterie"
$script:Version       = [version]"1.6"

# ---- Remaining functions for Invoke-LoadingPump + updates ----
$t=$d.DefineType('E','Public,Class')
foreach($x in @(
    ,@('SetWindowTextW','user32.dll',([Bool]),@([IntPtr],[String]))
    ,@('DestroyWindow','user32.dll',([Bool]),@([IntPtr]))
    ,@('PeekMessageW','user32.dll',([Bool]),@([IntPtr],[IntPtr],[UInt32],[UInt32],[UInt32]))
    ,@('TranslateMessage','user32.dll',([Bool]),@([IntPtr]))
    ,@('DispatchMessageW','user32.dll',([IntPtr]),@([IntPtr]))
)){$z=$t.DefinePInvokeMethod($x[0],$x[1],'Public,Static,PinvokeImpl','Standard',$x[2],$x[3],'Winapi','Unicode');$z.SetImplementationFlags($z.GetMethodImplementationFlags()-bor128)}
$E=$t.CreateType()

$mg=$M::AllocHGlobal(48)
function Invoke-LoadingPump{try{while($E::PeekMessageW($mg,[IntPtr]::Zero,0,0,1)){$null=$E::TranslateMessage($mg);$null=$E::DispatchMessageW($mg)}}catch{}}
function Update-LoadingPopup([int]$pct,[string]$s){$null=$A::SendMessageW($hb,0x402,[IntPtr]$pct,[IntPtr]::Zero);if($s){$null=$E::SetWindowTextW($hl,$s)};try{Invoke-LoadingPump}catch{}}
function Close-LoadingPopup{$null=$E::DestroyWindow($hw);try{Invoke-LoadingPump}catch{};$M::FreeHGlobal($mg)}
Update-LoadingPopup 5  "Loading..."

$script:AppId         = "$($script:AppName).Freenitial.1" -replace " ",""
$script:LnkName       = "$($script:AppName).lnk"
$script:TaskbarPinDir = [IO.Path]::Combine($env:APPDATA, "Microsoft\Internet Explorer\Quick Launch\User Pinned\TaskBar")
$script:StartMenuDir  = [Environment]::GetFolderPath("Programs")

#region -- ASSEMBLIES, C# TYPES & DPI -

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# The C# references. On PowerShell 6 and later (.NET), naming references replaces the default
# ones, and the forms and drawing types live in other assemblies : the framework's reference
# assemblies ($PSHOME\ref, else the platform's own), then the forms and drawing assemblies with
# those they depend on.
$script:CSharpReferences = @('System.Drawing.dll', 'System.Windows.Forms.dll')
if ($PSVersionTable.PSVersion.Major -ge 6 -and -not ('TaskbarPinHelper' -as [type])) {
    $references = @{}
    $referenceFolder = [IO.Path]::Combine($PSHOME, 'ref')
    if ([IO.Directory]::Exists($referenceFolder)) {
        foreach ($file in [IO.Directory]::GetFiles($referenceFolder, '*.dll')) { $references[[IO.Path]::GetFileNameWithoutExtension($file)] = $file }
        $pending = New-Object System.Collections.Queue
        $pending.Enqueue([System.Windows.Forms.Form].Assembly)
        $pending.Enqueue([System.Drawing.Bitmap].Assembly)
        while ($pending.Count -gt 0) {
            $assembly = $pending.Dequeue()
            $name = $assembly.GetName().Name
            if ($references.ContainsKey($name) -or $name -eq 'System.Private.CoreLib') { continue }
            $references[$name] = $assembly.Location
            foreach ($dependency in $assembly.GetReferencedAssemblies()) {
                if (-not $references.ContainsKey($dependency.Name)) { try { $pending.Enqueue([Reflection.Assembly]::Load($dependency)) } catch {} }
            }
        }
    }
    else {
        foreach ($file in ([string][AppContext]::GetData('TRUSTED_PLATFORM_ASSEMBLIES')).Split([IO.Path]::PathSeparator)) {
            if ($file) { $references[[IO.Path]::GetFileNameWithoutExtension($file)] = $file }
        }
    }
    $script:CSharpReferences = @($references.Values)
}

# Every C# type in one compilation : each Add-Type runs the compiler once (about 150 ms).
# DPI awareness must be set before creating any window.
if (-not ('TaskbarPinHelper' -as [type])) {
    Add-Type -ReferencedAssemblies $script:CSharpReferences -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32.SafeHandles;

// ==== DPI AWARENESS ====

public class DPIAware
{
    // Modern DPI awareness contexts (Windows 10 1703+)
    public static readonly IntPtr UNAWARE              = (IntPtr) (-1);
    public static readonly IntPtr SYSTEM_AWARE         = (IntPtr) (-2);
    public static readonly IntPtr PER_MONITOR_AWARE    = (IntPtr) (-3);
    public static readonly IntPtr PER_MONITOR_AWARE_V2 = (IntPtr) (-4);
    public static readonly IntPtr UNAWARE_GDISCALED    = (IntPtr) (-5);
    [DllImport("user32.dll", EntryPoint = "SetProcessDpiAwarenessContext", SetLastError = true)]
    private static extern bool NativeSetProcessDpiAwarenessContext(IntPtr Value);
    // Legacy API fallback (Windows Vista+)
    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool SetProcessDPIAware();
    // Try modern API first, then legacy : before Windows 10 1703 the modern API does not
    // exist and its call throws, so the legacy call must not depend on it returning.
    public static void SetDpiAwareness(IntPtr context)
    {
        try { if (NativeSetProcessDpiAwarenessContext(context)) return; }
        catch (EntryPointNotFoundException) { }
        SetProcessDPIAware();
    }
}

// ==== TASKBAR / ICO / SHORTCUT ====

// -- Taskbar AppUserModelID --
public static class TaskBarHelper
{
    [DllImport("shell32.dll", SetLastError = true)]
    private static extern void SetCurrentProcessExplicitAppUserModelID([MarshalAs(UnmanagedType.LPWStr)] string AppID);
    public static void SetAppId(string id) { SetCurrentProcessExplicitAppUserModelID(id); }
}

// -- Multi-size ICO builder from Bitmap, Base64, or executable --
public static class IcoBuilder
{
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern uint PrivateExtractIcons(
        string szFileName, int nIconIndex, int cxIcon, int cyIcon,
        IntPtr[] phicon, uint[] piconid, uint nIcons, uint flags);
    [DllImport("user32.dll")]
    private static extern bool DestroyIcon(IntPtr hIcon);
    [DllImport("kernel32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    private static extern IntPtr LoadLibraryEx(string lpFileName, IntPtr hFile, uint dwFlags);
    [DllImport("kernel32.dll")]
    private static extern bool FreeLibrary(IntPtr hModule);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern bool EnumResourceNames(IntPtr hModule, IntPtr lpType, EnumResNameProc lpEnumFunc, IntPtr lParam);
    private delegate bool EnumResNameProc(IntPtr hModule, IntPtr lpType, IntPtr lpName, IntPtr lParam);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindResource(IntPtr hModule, IntPtr lpName, IntPtr lpType);
    [DllImport("kernel32.dll")]
    private static extern IntPtr LoadResource(IntPtr hModule, IntPtr hResInfo);
    [DllImport("kernel32.dll")]
    private static extern IntPtr LockResource(IntPtr hResData);
    [DllImport("kernel32.dll")]
    private static extern uint SizeofResource(IntPtr hModule, IntPtr hResInfo);
    private const uint LOAD_LIBRARY_AS_DATAFILE = 0x00000002;
    private static readonly int[] StandardSizes = new int[] { 16, 24, 32, 48, 64, 128, 256 };
    // Diagnostic message from the last operation (readable from PowerShell)
    private static string _lastDiagnostic;
    public static string LastDiagnostic { get { return _lastDiagnostic; } }
    // Helper to join int array as comma-separated string (no lambda)
    private static string JoinIntArray(int[] arr)
    {
        string[] parts = new string[arr.Length];
        for (int i = 0; i < arr.Length; i++) parts[i] = arr[i].ToString();
        return string.Join(",", parts);
    }
    // Build a multi-size ICO byte array from a Bitmap (upscale to all standard sizes) ; a
    // non-square image keeps its proportions, centred on a transparent square
    public static byte[] BuildFromBitmap(Bitmap source)
    {
        _lastDiagnostic = "BuildFromBitmap : source " + source.Width + "x" + source.Height;
        List<byte[]> pngEntries = new List<byte[]>();
        List<int> entrySizes = new List<int>();
        int longest = Math.Max(1, Math.Max(source.Width, source.Height));
        foreach (int sz in StandardSizes)
        {
            using (Bitmap bmp = new Bitmap(sz, sz, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                using (ImageAttributes attributes = new ImageAttributes())
                {
                    g.Clear(Color.Transparent);
                    g.InterpolationMode  = InterpolationMode.HighQualityBicubic;
                    g.SmoothingMode      = SmoothingMode.HighQuality;
                    g.PixelOffsetMode    = PixelOffsetMode.HighQuality;
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    // The image continues mirrored past its edges, which would otherwise mix with transparency
                    attributes.SetWrapMode(WrapMode.TileFlipXY);
                    float w = (float)sz * source.Width / longest, h = (float)sz * source.Height / longest;
                    float x = (sz - w) / 2f, y = (sz - h) / 2f;
                    g.DrawImage(source, new PointF[] { new PointF(x, y), new PointF(x + w, y), new PointF(x, y + h) },
                        new RectangleF(0, 0, source.Width, source.Height), GraphicsUnit.Pixel, attributes);
                }
                pngEntries.Add(ToPng(bmp)); entrySizes.Add(sz);
            }
        }
        return AssembleIco(pngEntries, entrySizes);
    }
    private static byte[] ToPng(Bitmap bmp)
    {
        using (MemoryStream ms = new MemoryStream()) { bmp.Save(ms, ImageFormat.Png); return ms.ToArray(); }
    }
    // Build a multi-size ICO from a base64-encoded image
    public static byte[] BuildFromBase64(string base64)
    {
        using (MemoryStream ms = new MemoryStream(Convert.FromBase64String(base64)))
        using (Bitmap bmp = new Bitmap(ms)) return BuildFromBitmap(bmp);
    }
    // Build a multi-size ICO from an icon of an EXE/DLL (its index, or its resource ID when
    // negative), at the standard sizes up to the largest one it was drawn at ; null when there is none
    public static byte[] BuildFromExecutable(string exePath, int iconIndex)
    {
        int maxNative = Math.Max(StandardSizes[0], GetMaxNativeSize(exePath, iconIndex));
        List<byte[]> pngEntries = new List<byte[]>();
        List<int> entrySizes = new List<int>();
        foreach (int sz in StandardSizes)
        {
            if (sz > maxNative) break;
            using (Bitmap bmp = ExtractBitmapAtSize(exePath, iconIndex, sz))
                if (bmp != null) { pngEntries.Add(ToPng(bmp)); entrySizes.Add(sz); }
        }
        if (pngEntries.Count == 0) return null;
        _lastDiagnostic += " | BuildFromExecutable : " + pngEntries.Count + " sizes extracted (max " + maxNative + "px)";
        return AssembleIco(pngEntries, entrySizes);
    }
    // Validate that an icon can actually be extracted at the given index (supports negative resource IDs)
    public static bool CanExtractIcon(string exePath, int iconIndex)
    {
        IntPtr[] hIcons = new IntPtr[1];
        uint[] ids = new uint[1];
        uint count = PrivateExtractIcons(exePath, iconIndex, 16, 16, hIcons, ids, 1, 0);
        if (count > 0 && hIcons[0] != IntPtr.Zero)
        {
            DestroyIcon(hIcons[0]);
            return true;
        }
        return false;
    }
    // Extract a single icon at a specific size as a raw Bitmap (no ICO round-trip)
    public static Bitmap ExtractBitmapAtSize(string exePath, int iconIndex, int size)
    {
        IntPtr[] hIcons = new IntPtr[1];
        uint[] ids = new uint[1];
        uint count = PrivateExtractIcons(exePath, iconIndex, size, size, hIcons, ids, 1, 0);
        if (count > 0 && hIcons[0] != IntPtr.Zero)
        {
            Icon ico = Icon.FromHandle(hIcons[0]);
            Bitmap bmp;
            using (Bitmap tmp = ico.ToBitmap()) { bmp = new Bitmap(tmp); }
            ico.Dispose();
            DestroyIcon(hIcons[0]);
            return bmp;
        }
        return null;
    }
    // Read native icon sizes from the PE resource table (RT_GROUP_ICON) ; a negative index
    // is a resource ID ("shell32.dll,-16"), as for PrivateExtractIcons
    public static int[] GetNativeSizes(string exePath, int iconIndex)
    {
        List<int> sizes = new List<int>();
        IntPtr hModule = LoadLibraryEx(exePath, IntPtr.Zero, LOAD_LIBRARY_AS_DATAFILE);
        if (hModule == IntPtr.Zero)
        {
            int err = Marshal.GetLastWin32Error();
            _lastDiagnostic = "GetNativeSizes[PE] : LoadLibraryEx failed (error " + err + ")";
            return sizes.ToArray();
        }
        try
        {
            int currentGroupIndex = 0;
            string callbackError = null;
            // Capture hModule in a local for the delegate closure
            IntPtr hMod = hModule;
            EnumResNameProc callback = delegate(IntPtr hModule2, IntPtr lpType2, IntPtr lpName, IntPtr lParam) {
                if (iconIndex < 0) { if (lpName != (IntPtr)(-iconIndex)) return true; }
                else if (currentGroupIndex != iconIndex) { currentGroupIndex++; return true; }
                IntPtr hRes = FindResource(hMod, lpName, (IntPtr)14);
                if (hRes == IntPtr.Zero) { callbackError = "FindResource failed"; return false; }
                IntPtr hResData = LoadResource(hMod, hRes);
                if (hResData == IntPtr.Zero) { callbackError = "LoadResource failed"; return false; }
                IntPtr pData = LockResource(hResData);
                uint resSize = SizeofResource(hMod, hRes);
                if (pData == IntPtr.Zero || resSize < 6)
                {
                    callbackError = "LockResource failed or resource too small (" + resSize + " bytes)";
                    return false;
                }
                short count = Marshal.ReadInt16(pData, 4);
                for (int i = 0; i < count; i++)
                {
                    int entryOffset = 6 + (i * 14);
                    if (entryOffset + 14 > resSize) break;
                    byte w = Marshal.ReadByte(pData, entryOffset);
                    int size = (w == 0) ? 256 : (int)w;
                    if (!sizes.Contains(size)) sizes.Add(size);
                }
                return false;
            };
            EnumResourceNames(hModule, (IntPtr)14, callback, IntPtr.Zero);
            GC.KeepAlive(callback);
            if (callbackError != null)
            {
                _lastDiagnostic = "GetNativeSizes[PE] : " + callbackError + " for group " + iconIndex;
                return sizes.ToArray();
            }
            if (sizes.Count == 0 && iconIndex < 0)
            {
                _lastDiagnostic = "GetNativeSizes[PE] : resource ID " + (-iconIndex) + " not found";
                return sizes.ToArray();
            }
            if (sizes.Count == 0 && currentGroupIndex < iconIndex)
            {
                _lastDiagnostic = "GetNativeSizes[PE] : iconIndex " + iconIndex
                    + " out of range (" + (currentGroupIndex + 1) + " groups found)";
                return sizes.ToArray();
            }
        }
        finally { FreeLibrary(hModule); }
        sizes.Sort();
        _lastDiagnostic = "GetNativeSizes[PE] : " + sizes.Count + " sizes found ["
            + JoinIntArray(sizes.ToArray()) + "]";
        return sizes.ToArray();
    }
    // Detect the largest native icon size from the PE resource table
    public static int GetMaxNativeSize(string exePath, int iconIndex)
    {
        int[] sizes = GetNativeSizes(exePath, iconIndex);
        if (sizes.Length > 0)
        {
            int maxSize = sizes[sizes.Length - 1];
            _lastDiagnostic = "GetMaxNativeSize : " + maxSize + "px via PE resource table | " + _lastDiagnostic;
            return maxSize;
        }
        _lastDiagnostic = "GetMaxNativeSize : no sizes found, defaulting to 48px | " + _lastDiagnostic;
        return 48;
    }
    // True for an ICO file whose directory entries all lie inside it : such a file is embedded
    // as it is, with every size it was drawn at
    public static bool IsValidIco(byte[] data)
    {
        if (data == null || data.Length < 22 || data[0] != 0 || data[1] != 0 || data[2] != 1 || data[3] != 0) return false;
        int count = BitConverter.ToUInt16(data, 4);
        if (count == 0 || 6 + 16 * count > data.Length) return false;
        for (int i = 0; i < count; i++)
        {
            int entry = 6 + 16 * i;
            long size = BitConverter.ToUInt32(data, entry + 8), offset = BitConverter.ToUInt32(data, entry + 12);
            if (size == 0 || offset < 6 + 16 * count || offset + size > data.Length) return false;
        }
        return true;
    }
    // Return the number of icon resources inside an executable
    public static int GetIconCount(string exePath)
    {
        return (int)PrivateExtractIcons(exePath, 0, 32, 32, null, null, 0, 0);
    }
    // Assemble PNG entries into a valid ICO file
    private static byte[] AssembleIco(List<byte[]> pngEntries, List<int> entrySizes)
    {
        MemoryStream ms = new MemoryStream();
        try
        {
            BinaryWriter bw = new BinaryWriter(ms);
            bw.Write((short)0); bw.Write((short)1); bw.Write((short)pngEntries.Count);
            int offset = 6 + (16 * pngEntries.Count);
            for (int i = 0; i < pngEntries.Count; i++)
            {
                int sz = entrySizes[i];
                bw.Write((byte)(sz >= 256 ? 0 : sz)); bw.Write((byte)(sz >= 256 ? 0 : sz));
                bw.Write((byte)0); bw.Write((byte)0); bw.Write((short)1); bw.Write((short)32);
                bw.Write(pngEntries[i].Length); bw.Write(offset); offset += pngEntries[i].Length;
            }
            for (int i = 0; i < pngEntries.Count; i++) bw.Write(pngEntries[i]);
            return ms.ToArray();
        }
        finally { ms.Dispose(); }
    }
}

// -- What a shortcut (.lnk) holds : a file and its arguments, or an item of the shell --
public class ShortcutData
{
    public string TargetPath, Arguments, WorkingDirectory, ShellPath, Description, AppId, IconPath;
    public int IconIndex;
    public bool RunAsAdministrator;
}

// -- Shortcuts (.lnk, .url) and items of the shell --
public static class ShortcutHelper
{
    [ComImport, Guid("000214F9-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellLink {
        void GetPath([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszFile, int cch, IntPtr pfd, int fFlags);
        void GetIDList(out IntPtr ppidl); void SetIDList(IntPtr pidl);
        void GetDescription([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszName, int cch);
        void SetDescription([MarshalAs(UnmanagedType.LPWStr)] string pszName);
        void GetWorkingDirectory([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszDir, int cch);
        void SetWorkingDirectory([MarshalAs(UnmanagedType.LPWStr)] string pszDir);
        void GetArguments([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszArgs, int cch);
        void SetArguments([MarshalAs(UnmanagedType.LPWStr)] string pszArgs);
        void GetHotkey(out short pwHotkey); void SetHotkey(short wHotkey);
        void GetShowCmd(out int piShowCmd); void SetShowCmd(int iShowCmd);
        void GetIconLocation([Out, MarshalAs(UnmanagedType.LPWStr)] StringBuilder pszIconPath, int cch, out int piIcon);
        void SetIconLocation([MarshalAs(UnmanagedType.LPWStr)] string pszIconPath, int iIcon);
        void SetRelativePath([MarshalAs(UnmanagedType.LPWStr)] string pszPathRel, int dwReserved);
        void Resolve(IntPtr hwnd, int fFlags);
        void SetPath([MarshalAs(UnmanagedType.LPWStr)] string pszFile);
    }
    [ComImport, Guid("45E2B4AE-B1C3-11D0-B92F-00A0C90312E1"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellLinkDataList {
        void AddDataBlock(IntPtr pDataBlock); void CopyDataBlock(uint dwSig, out IntPtr ppDataBlock); void RemoveDataBlock(uint dwSig);
        void GetFlags(out uint pdwFlags); void SetFlags(uint dwFlags);
    }
    [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPropertyStore {
        void GetCount(out uint cProps); void GetAt(uint iProp, out PROPERTYKEY pkey);
        void GetValue(ref PROPERTYKEY key, out PROPVARIANT pv);
        void SetValue(ref PROPERTYKEY key, ref PROPVARIANT pv); void Commit();
    }
    [ComImport, Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IShellItem {
        [PreserveSig] int BindToHandler(IntPtr pbc, ref Guid bhid, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out IQueryAssociations ppv);
    }
    [ComImport, Guid("C46CA590-3C3F-11D2-BEE6-0000F805CA57"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IQueryAssociations {
        void Init(uint flags, [MarshalAs(UnmanagedType.LPWStr)] string pszAssoc, IntPtr hkProgid, IntPtr hwnd);
        [PreserveSig] int GetString(uint flags, int str, [MarshalAs(UnmanagedType.LPWStr)] string pszExtra, IntPtr pszOut, ref uint pcchOut);
    }
    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    private struct PROPERTYKEY { public Guid fmtid; public uint pid; }
    [StructLayout(LayoutKind.Sequential)]
    private struct PROPVARIANT { public ushort vt, w1, w2, w3; public IntPtr pwszVal, padding; }
    [ComImport, Guid("00021401-0000-0000-C000-000000000046")] private class ShellLink { }
    private const ushort VT_LPWSTR = 31;
    private const uint SLDF_RUNAS_USER = 0x2000;
    private const int ASSOCSTR_COMMAND = 1, ASSOCSTR_DELEGATEEXECUTE = 18;
    private const uint SIGDN_NORMALDISPLAY = 0, SIGDN_DESKTOPABSOLUTEPARSING = 0x80028000;
    private const string AppsFolder = "shell:AppsFolder\\";

    [DllImport("shell32.dll")]
    private static extern int SHGetKnownFolderPath(ref Guid rfid, uint dwFlags, IntPtr hToken, out IntPtr ppszPath);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr ILCreateFromPathW(string pszPath);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern int SHGetNameFromIDList(IntPtr pidl, uint sigdnName, out IntPtr ppszName);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern int SHParseDisplayName(string pszName, IntPtr pbc, out IntPtr ppidl, uint sfgaoIn, out uint psfgaoOut);
    [DllImport("shell32.dll", PreserveSig = false)]
    private static extern void SHCreateItemFromIDList(IntPtr pidl, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out IShellItem ppv);
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode)]
    private static extern int AssocQueryStringW(uint flags, int str, string pszAssoc, string pszExtra, IntPtr pszOut, ref uint pcchOut);

    // -- Items of the shell --
    private static IntPtr ParseName(string name)
    {
        IntPtr pidl; uint attributes;
        return SHParseDisplayName(name, IntPtr.Zero, out pidl, 0, out attributes) == 0 ? pidl : IntPtr.Zero;
    }
    // ID list of a shell path : "shell:...", "::{CLSID}", "{CLSID}" or "{known folder}\file"; the
    // caller frees it. Zero when Windows knows no such item.
    public static IntPtr ParseShellPath(string shellPath)
    {
        foreach (string prefix in new string[] { "", "::", "shell:", "shell:::" })
        {
            IntPtr pidl = ParseName(prefix + shellPath);
            if (pidl != IntPtr.Zero) return pidl;
        }
        if (shellPath.Length < 38 || shellPath[0] != '{' || shellPath[37] != '}') return IntPtr.Zero;
        Guid folderId; IntPtr folderPath;
        try { folderId = new Guid(shellPath.Substring(0, 38)); } catch (FormatException) { return IntPtr.Zero; }
        if (SHGetKnownFolderPath(ref folderId, 0, IntPtr.Zero, out folderPath) != 0) return IntPtr.Zero;
        string path = Marshal.PtrToStringUni(folderPath);
        Marshal.FreeCoTaskMem(folderPath);
        return ILCreateFromPathW(Path.Combine(path, shellPath.Substring(38).TrimStart('\\')));
    }
    private static string GetName(IntPtr pidl, uint form)
    {
        IntPtr text;
        if (pidl == IntPtr.Zero || SHGetNameFromIDList(pidl, form, out text) != 0 || text == IntPtr.Zero) return null;
        try { return Marshal.PtrToStringUni(text); } finally { Marshal.FreeCoTaskMem(text); }
    }
    // Name the shell shows for an item ("Calculator", "Local Disk (C:)"), or null
    public static string GetShownName(IntPtr pidl) { return GetName(pidl, SIGDN_NORMALDISPLAY); }
    // Path of an item, which ParseShellPath reads back, or null. Windows names an application by its
    // AppID alone : its folder is put before it.
    public static string GetShellPath(IntPtr pidl)
    {
        string name = GetName(pidl, SIGDN_DESKTOPABSOLUTEPARSING);
        if (string.IsNullOrEmpty(name) || name.StartsWith("::") || name.StartsWith("\\\\") || name.IndexOf(':') == 1) return name;
        IntPtr application = ParseName(AppsFolder + name);
        if (application == IntPtr.Zero) return name;
        Marshal.FreeCoTaskMem(application);
        return AppsFolder + name;
    }
    public static string GetShellDisplayName(string shellPath)
    {
        IntPtr pidl = ParseShellPath(shellPath);
        try { return GetShownName(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
    }

    // -- Writing a shortcut --
    public static void Create(string lnkPath, ShortcutData data)
    {
        IShellLink link = (IShellLink)new ShellLink();
        if (string.IsNullOrEmpty(data.ShellPath)) link.SetPath(data.TargetPath);
        else
        {
            IntPtr pidl = ParseShellPath(data.ShellPath);
            if (pidl == IntPtr.Zero) throw new ArgumentException("Windows knows no item named " + data.ShellPath);
            try { link.SetIDList(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
        }
        if (!string.IsNullOrEmpty(data.Arguments)) link.SetArguments(data.Arguments);
        if (!string.IsNullOrEmpty(data.WorkingDirectory)) link.SetWorkingDirectory(data.WorkingDirectory);
        if (!string.IsNullOrEmpty(data.IconPath)) link.SetIconLocation(data.IconPath, data.IconIndex);
        link.SetDescription(data.Description == null ? "" : data.Description);
        if (data.RunAsAdministrator) AddFlags(link, SLDF_RUNAS_USER);
        ApplyAppId(link, data.AppId);
        ((IPersistFile)link).Save(lnkPath, true);
    }
    private static uint GetFlags(IShellLink link)
    {
        uint flags;
        ((IShellLinkDataList)link).GetFlags(out flags);
        return flags;
    }
    private static void AddFlags(IShellLink link, uint flags) { ((IShellLinkDataList)link).SetFlags(GetFlags(link) | flags); }
    private static PROPERTYKEY AppUserModelIdKey()
    {
        PROPERTYKEY key = new PROPERTYKEY();
        key.fmtid = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");
        key.pid = 5;
        return key;
    }
    private static void ApplyAppId(IShellLink link, string appId)
    {
        if (string.IsNullOrEmpty(appId)) return;
        IPropertyStore store = (IPropertyStore)link;
        PROPERTYKEY key = AppUserModelIdKey();
        PROPVARIANT value = new PROPVARIANT();
        value.vt = VT_LPWSTR;
        value.pwszVal = Marshal.StringToCoTaskMemUni(appId);
        try { store.SetValue(ref key, ref value); store.Commit(); }
        finally { Marshal.FreeCoTaskMem(value.pwszVal); }
    }

    // -- Changing a shortcut --
    // STGM_READWRITE (2) : the property store of a link loaded read-only (0) refuses a change
    private static IShellLink Load(string lnkPath, int mode)
    {
        IShellLink link = (IShellLink)new ShellLink();
        ((IPersistFile)link).Load(lnkPath, mode);
        return link;
    }
    // A save over the shortcut would drop its alternate data streams, an embedded icon among them :
    // the link is saved to another file, whose content is written over the shortcut's
    private static void SaveInPlace(IShellLink link, string lnkPath)
    {
        string savedPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".lnk");
        try
        {
            ((IPersistFile)link).Save(savedPath, false);
            AdsHelper.WriteInPlace(lnkPath, File.ReadAllBytes(savedPath));
        }
        finally { try { File.Delete(savedPath); } catch { } }
    }
    public static void SetAppUserModelId(string lnkPath, string appId)
    {
        IShellLink link = Load(lnkPath, 2);
        ApplyAppId(link, appId);
        SaveInPlace(link, lnkPath);
    }
    // Prepares a shortcut for the place it goes to : the path of its target from there, which finds
    // the target again when both are moved together, and the icon it keeps itself, if any
    public static void SetPlace(string lnkPath, string finalPath, string iconPath)
    {
        IShellLink link = Load(lnkPath, 2);
        link.SetRelativePath(finalPath, 0);
        if (!string.IsNullOrEmpty(iconPath)) link.SetIconLocation(iconPath, 0);
        SaveInPlace(link, lnkPath);
    }
    // Gives a shortcut what its user set on another one that Shortcuterie does not show : shortcut
    // key and window state, with "Run as administrator" when asked
    public static void CopySettings(string fromLnkPath, string toLnkPath, bool administratorToo)
    {
        IShellLink from = Load(fromLnkPath, 0);
        short hotkey; int showCommand;
        from.GetHotkey(out hotkey);
        from.GetShowCmd(out showCommand);
        bool runAsAdministrator = administratorToo && (GetFlags(from) & SLDF_RUNAS_USER) != 0;
        if (hotkey == 0 && showCommand == 1 && !runAsAdministrator) return;
        IShellLink to = Load(toLnkPath, 2);
        to.SetHotkey(hotkey);
        to.SetShowCmd(showCommand);
        if (runAsAdministrator) AddFlags(to, SLDF_RUNAS_USER);
        SaveInPlace(to, toLnkPath);
    }

    // -- Reading a shortcut --
    public static string GetTargetPath(string lnkPath)
    {
        StringBuilder text = new StringBuilder(260);
        Load(lnkPath, 0).GetPath(text, text.Capacity, IntPtr.Zero, 0);
        return text.ToString();
    }
    public static string GetArguments(string lnkPath)
    {
        StringBuilder text = new StringBuilder(32768);
        Load(lnkPath, 0).GetArguments(text, text.Capacity);
        return text.ToString();
    }
    public static string GetWorkingDirectory(string lnkPath)
    {
        StringBuilder text = new StringBuilder(260);
        Load(lnkPath, 0).GetWorkingDirectory(text, text.Capacity);
        return text.ToString();
    }
    public static string GetDescription(string lnkPath)
    {
        StringBuilder text = new StringBuilder(1024);
        Load(lnkPath, 0).GetDescription(text, text.Capacity);
        return text.ToString();
    }
    public static string GetIconPath(string lnkPath)
    {
        StringBuilder text = new StringBuilder(260);
        int index;
        Load(lnkPath, 0).GetIconLocation(text, text.Capacity, out index);
        return text.ToString();
    }
    public static int GetIconIndex(string lnkPath)
    {
        int index;
        Load(lnkPath, 0).GetIconLocation(new StringBuilder(260), 260, out index);
        return index;
    }
    public static string GetAppUserModelId(string lnkPath)
    {
        IPropertyStore store = (IPropertyStore)Load(lnkPath, 0);
        PROPERTYKEY key = AppUserModelIdKey();
        PROPVARIANT value;
        store.GetValue(ref key, out value);
        if (value.vt != VT_LPWSTR || value.pwszVal == IntPtr.Zero) return null;
        try { return Marshal.PtrToStringUni(value.pwszVal); } finally { Marshal.FreeCoTaskMem(value.pwszVal); }
    }
    public static bool GetRunAsAdministrator(string lnkPath) { return (GetFlags(Load(lnkPath, 0)) & SLDF_RUNAS_USER) != 0; }
    // True when Windows can run a target as administrator : its type, or the item of the shell
    // itself, has a command for it. Without one, Windows starts the target as usual.
    public static bool CanRunAsAdministrator(string target, bool isShellPath)
    {
        uint length = 0;
        if (!isShellPath)
        {
            string extension;
            try
            {
                string path = Environment.ExpandEnvironmentVariables(target);
                if (path.IndexOf('\\') < 0 && Path.GetExtension(path).Length == 0)
                {
                    // A command ("cmd") : the program a shortcut finds under that name
                    IShellLink link = (IShellLink)new ShellLink();
                    StringBuilder found = new StringBuilder(260);
                    link.SetPath(path);
                    link.GetPath(found, found.Capacity, IntPtr.Zero, 0);
                    path = found.ToString();
                }
                extension = Path.GetExtension(path);
            }
            catch (ArgumentException) { return false; }
            catch (COMException) { return false; }
            return extension.Length > 1 && AssocQueryStringW(0, ASSOCSTR_COMMAND, extension, "runas", IntPtr.Zero, ref length) >= 0;
        }
        IntPtr pidl = ParseShellPath(target);
        if (pidl == IntPtr.Zero) return false;
        try
        {
            IShellItem item;
            IQueryAssociations associations;
            Guid itemId = typeof(IShellItem).GUID, associationsId = typeof(IQueryAssociations).GUID;
            Guid uiObject = new Guid("3981E225-F559-11D3-8E3A-00C04F6837D5");   // BHID_SFUIObject
            SHCreateItemFromIDList(pidl, ref itemId, out item);
            return item.BindToHandler(IntPtr.Zero, ref uiObject, ref associationsId, out associations) == 0 &&
                (associations.GetString(0, ASSOCSTR_COMMAND, "runas", IntPtr.Zero, ref length) >= 0 ||
                 associations.GetString(0, ASSOCSTR_DELEGATEEXECUTE, "runas", IntPtr.Zero, ref length) >= 0);
        }
        catch (COMException) { return false; }
        finally { Marshal.FreeCoTaskMem(pidl); }
    }
    // ID list of what a shortcut points to, freed by the caller; zero when it points to nothing
    public static IntPtr GetIdList(string lnkPath)
    {
        IntPtr pidl;
        Load(lnkPath, 0).GetIDList(out pidl);
        return pidl;
    }
    // Shell path of the item a shortcut points to, or null
    public static string GetItemPath(string lnkPath)
    {
        IntPtr pidl = GetIdList(lnkPath);
        try { return GetShellPath(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
    }

    // -- Internet shortcuts (.url) --
    // Written and read by Windows' own object : characters outside the ANSI code page are
    // kept in the [InternetShortcut.W] section it maintains next to the ANSI one.
    [ComImport, Guid("CABB0DA0-DA57-11CF-9974-0020AFD79762"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IUniformResourceLocatorW {
        void SetURL([MarshalAs(UnmanagedType.LPWStr)] string pcszURL, int dwInFlags);
        void GetURL([MarshalAs(UnmanagedType.LPWStr)] out string ppszURL);
    }
    [ComImport, Guid("FBF23B40-E3F0-101B-8488-00AA003E56F8")] private class InternetShortcut { }
    public static void CreateUrlShortcut(string urlPath, string url, string iconFile, int iconIndex)
    {
        object shortcut = new InternetShortcut();
        ((IUniformResourceLocatorW)shortcut).SetURL(url, 0);
        if (!string.IsNullOrEmpty(iconFile)) ((IShellLink)shortcut).SetIconLocation(iconFile, iconIndex);
        ((IPersistFile)shortcut).Save(urlPath, true);
    }
    // The URL only : the object reports the icon as a file URL in the ANSI code page, and the
    // browser's icon for a file that has none, so the script reads the icon from the text.
    public static string ReadUrlShortcut(string urlPath)
    {
        object shortcut = new InternetShortcut();
        ((IPersistFile)shortcut).Load(urlPath, 0);
        string url;
        ((IUniformResourceLocatorW)shortcut).GetURL(out url);
        return url == null ? "" : url;
    }
    // The icon Windows gives an address (its browser's) : a file and an index, or null
    public static string GetUrlIcon(string url, out int index)
    {
        object shortcut = new InternetShortcut();
        StringBuilder file = new StringBuilder(260);
        ((IUniformResourceLocatorW)shortcut).SetURL(url, 0);
        ((IShellLink)shortcut).GetIconLocation(file, file.Capacity, out index);
        return File.Exists(file.ToString()) ? file.ToString() : null;
    }
    // The system's ANSI code page, in which Windows writes a .url file : Encoding.Default is
    // UTF-8 on .NET (PowerShell 6 and later). Encoding.Default when the code page is unavailable.
    [DllImport("kernel32.dll")]
    private static extern uint GetACP();
    public static Encoding AnsiEncoding()
    {
        try { return Encoding.GetEncoding((int)GetACP()); }
        catch { return Encoding.Default; }
    }
}

// ==== LATEST RELEASE ====

// -- What an update needs : the latest release of a GitHub repository, and its file --
// Asked through Windows' own HTTP client, which has the connection settings of the user.
public static class UpdateHelper
{
    [DllImport("winhttp.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr WinHttpOpen(string pszAgentW, uint dwAccessType, string pszProxyW, string pszProxyBypassW, uint dwFlags);
    [DllImport("winhttp.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr WinHttpConnect(IntPtr hSession, string pswzServerName, ushort nServerPort, uint dwReserved);
    [DllImport("winhttp.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr WinHttpOpenRequest(IntPtr hConnect, string pwszVerb, string pwszObjectName, string pwszVersion, string pwszReferrer, IntPtr ppwszAcceptTypes, uint dwFlags);
    [DllImport("winhttp.dll")]
    private static extern bool WinHttpSetOption(IntPtr hInternet, uint dwOption, ref uint lpBuffer, uint dwBufferLength);
    [DllImport("winhttp.dll")]
    private static extern bool WinHttpSendRequest(IntPtr hRequest, IntPtr lpszHeaders, uint dwHeadersLength, IntPtr lpOptional, uint dwOptionalLength, uint dwTotalLength, IntPtr dwContext);
    [DllImport("winhttp.dll")]
    private static extern bool WinHttpReceiveResponse(IntPtr hRequest, IntPtr lpReserved);
    [DllImport("winhttp.dll", CharSet = CharSet.Unicode)]
    private static extern bool WinHttpQueryHeaders(IntPtr hRequest, uint dwInfoLevel, IntPtr pwszName, StringBuilder lpBuffer, ref uint lpdwBufferLength, IntPtr lpdwIndex);
    [DllImport("winhttp.dll")]
    private static extern bool WinHttpReadData(IntPtr hRequest, byte[] lpBuffer, uint dwNumberOfBytesToRead, out uint lpdwNumberOfBytesRead);
    [DllImport("winhttp.dll")]
    private static extern bool WinHttpCloseHandle(IntPtr hInternet);

    // Gives the tag to the window, on its own thread, once known : the one its "releases/latest" page
    // leads to. Nothing when it cannot be
    public static void AskTag(string page, string agent, Control window, Action<string> received)
    {
        ThreadPool.QueueUserWorkItem(delegate(object unused)
        {
            string address = Request(new Uri(page), agent, null);
            int tag = address.LastIndexOf("/releases/tag/", StringComparison.Ordinal);
            if (tag >= 0) Give(window, received, address.Substring(tag + 14));
        });
    }
    // Gives the file of this address to the window in the same way; null when it cannot be had
    public static void Download(string address, string agent, Control window, Action<object> received)
    {
        ThreadPool.QueueUserWorkItem(delegate(object unused)
        {
            MemoryStream content = new MemoryStream();
            Give(window, received, Request(new Uri(address), agent, content) == "200" ? content.ToArray() : null);
        });
    }
    private static void Give(Control window, Delegate received, object value)
    {
        try { window.BeginInvoke(received, new object[] { value }); } catch (InvalidOperationException) { }   // the window is closed
    }
    // Whether a file is there; false as well when its drive or its server does not say within this time
    public static bool IsFileThere(string path, int milliseconds)
    {
        bool found = false;
        ManualResetEvent known = new ManualResetEvent(false);
        ThreadPool.QueueUserWorkItem(delegate(object unused) { found = File.Exists(path); known.Set(); });
        return known.WaitOne(milliseconds, false) && found;
    }
    // Without content, where the page leads to, "" when nowhere; else the status, "200" with the whole file in content
    private static string Request(Uri page, string agent, Stream content)
    {
        IntPtr session = WinHttpOpen(agent, 4, null, null, 0), connection = IntPtr.Zero, request = IntPtr.Zero;   // WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY...
        if (session == IntPtr.Zero) session = WinHttpOpen(agent, 0, null, null, 0);                                // ...unknown before Windows 8.1
        try
        {
            uint never = 0, length = 2048, read;
            StringBuilder answer = new StringBuilder(1024);
            if (session != IntPtr.Zero) connection = WinHttpConnect(session, page.Host, (ushort)page.Port, 0);
            if (connection != IntPtr.Zero) request = WinHttpOpenRequest(connection, content == null ? "HEAD" : "GET", page.AbsolutePath, null, null, IntPtr.Zero, page.Scheme == "https" ? 0x00800000u : 0);   // WINHTTP_FLAG_SECURE
            if (request == IntPtr.Zero || (content == null && !WinHttpSetOption(request, 88, ref never, 4)) ||     // WINHTTP_OPTION_REDIRECT_POLICY
                !WinHttpSendRequest(request, IntPtr.Zero, 0, IntPtr.Zero, 0, 0, IntPtr.Zero) || !WinHttpReceiveResponse(request, IntPtr.Zero) ||
                !WinHttpQueryHeaders(request, content == null ? 33u : 19u, IntPtr.Zero, answer, ref length, IntPtr.Zero)) return "";   // WINHTTP_QUERY_LOCATION, _STATUS_CODE
            byte[] part = new byte[65536];
            while (content != null)
            {
                if (!WinHttpReadData(request, part, (uint)part.Length, out read)) return "";
                if (read == 0) break;
                content.Write(part, 0, (int)read);
            }
            return answer.ToString();
        }
        finally { foreach (IntPtr handle in new IntPtr[] { request, connection, session }) if (handle != IntPtr.Zero) WinHttpCloseHandle(handle); }
    }
}

// ==== FORM & NATIVE ====

// -- Borderless resizable form with WndProc event --
public delegate void WndProcEventHandler(object sender, Message m);
public class CustomForm : Form
{
    public event WndProcEventHandler OnWindowMessage;
    public event Action<float> DpiScaleChanged;
    private const int WM_DPICHANGED = 0x02E0;
    private const int WM_DROPFILES  = 0x0233;
    private const int WM_SETTINGCHANGE = 0x001A;
    public CustomForm()
    {
        SetStyle(
            ControlStyles.AllPaintingInWmPaint |
            ControlStyles.OptimizedDoubleBuffer,
            true);
        UpdateStyles();
    }
    protected override void WndProc(ref Message m)
    {
        if (m.Msg == WM_DPICHANGED)
        {
            int newDpi = m.WParam.ToInt32() & 0xFFFF;
            if (newDpi <= 0) newDpi = 96;
            float newScale = (float)newDpi / 96.0f;
            if (DpiScaleChanged != null) DpiScaleChanged(newScale);
            m.Result = IntPtr.Zero;
            return;
        }
        base.WndProc(ref m);
        if (OnWindowMessage != null && (m.Msg == WM_DROPFILES || m.Msg == WM_SETTINGCHANGE))
            OnWindowMessage(this, m);
    }
}

// A radio button that OWNER-DRAWS its glyph at a size derived from the (live-
// scaled) font, so it re-renders crisply on a runtime DPI change. A standard
// RadioButton sizes its glyph from the frozen DeviceDpi, so Control.Scale leaves
// it stuck at the startup size (big + pixelated after a live down-scale).
public class ScalingRadioButton : RadioButton
{
    public ScalingRadioButton()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.SupportsTransparentBackColor, true);
        AutoSize = false;
        UpdateStyles();
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Color bg = BackColor;
        if (bg.A < 255 && Parent != null) bg = Parent.BackColor;
        g.Clear(bg);
        Color fg = Enabled ? ForeColor : Color.FromArgb(120, 120, 120);
        float fh = Font.GetHeight(g);
        int d = (int)Math.Round(fh);
        if (d < 8) d = 8;
        int gy = (Height - d) / 2;
        float pw = Math.Max(1f, d / 11f);
        float cs = d - 2f;                    // circle diameter
        float cx = 1f + cs / 2f;              // circle centre (for a concentric dot)
        float cy = gy + 1f + cs / 2f;
        using (Pen pen = new Pen(fg, pw)) g.DrawEllipse(pen, 1f, gy + 1f, cs, cs);
        if (Checked)
        {
            float inner = cs * 0.45f;
            Color dot = Enabled ? Color.FromArgb(0, 120, 212) : Color.FromArgb(110, 110, 110);
            using (SolidBrush br = new SolidBrush(dot)) g.FillEllipse(br, cx - inner / 2f, cy - inner / 2f, inner, inner);
        }
        int tx = d + (int)(d * 0.18f);
        Rectangle tr = new Rectangle(tx, 0, Width - tx, Height);
        TextRenderer.DrawText(g, Text, Font, tr, fg, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    }
}

// Same idea as ScalingRadioButton, for CheckBox : the box + checkmark scale with
// the font so they re-render crisply on a live DPI change (a standard CheckBox
// glyph is frozen at the startup DeviceDpi under the PS host).
public class ScalingCheckBox : CheckBox
{
    public ScalingCheckBox()
    {
        SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.SupportsTransparentBackColor, true);
        AutoSize = false;
        UpdateStyles();
    }
    protected override void OnPaint(PaintEventArgs e)
    {
        Graphics g = e.Graphics;
        g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
        Color bg = BackColor;
        if (bg.A < 255 && Parent != null) bg = Parent.BackColor;
        g.Clear(bg);
        Color fg = Enabled ? ForeColor : Color.FromArgb(120, 120, 120);
        float fh = Font.GetHeight(g);
        int d = (int)Math.Round(fh);
        if (d < 8) d = 8;
        int gy = (Height - d) / 2;
        float bs = d - 2f;
        float pw = Math.Max(1.2f, d / 9f);
        using (Pen pen = new Pen(fg, pw)) g.DrawRectangle(pen, 1f, gy + 1f, bs, bs);
        if (Checked)
        {
            using (Pen cp = new Pen(fg, Math.Max(1.5f, d / 6f)))
            {
                cp.StartCap = System.Drawing.Drawing2D.LineCap.Round;
                cp.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                g.DrawLine(cp, 1f + bs * 0.22f, gy + 1f + bs * 0.52f, 1f + bs * 0.42f, gy + 1f + bs * 0.72f);
                g.DrawLine(cp, 1f + bs * 0.42f, gy + 1f + bs * 0.72f, 1f + bs * 0.80f, gy + 1f + bs * 0.26f);
            }
        }
        int tx = d + (int)(d * 0.18f);
        Rectangle tr = new Rectangle(tx, 0, Width - tx, Height);
        TextRenderer.DrawText(g, Text, Font, tr, fg, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    }
}

// A TextBox that shows a hint while it is empty and unfocused, in a colour the theme picks.
// The system cue banner (EM_SETCUEBANNER) is drawn in the edit theme's fixed 87,87,87 :
// darker than the dim labels on a light background, almost invisible on a dark one.
public class HintTextBox : TextBox
{
    [StructLayout(LayoutKind.Sequential)] private struct RECT { public int Left, Top, Right, Bottom; }
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, ref RECT lParam);
    private const int WM_PAINT = 0x000F, EM_GETRECT = 0x00B2;
    private string _hint = "";
    private Color _hintColor = Color.Gray;
    public string Hint { get { return _hint; } set { _hint = value == null ? "" : value; Invalidate(); } }
    public Color HintColor { get { return _hintColor; } set { _hintColor = value; Invalidate(); } }
    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg != WM_PAINT || TextLength > 0 || _hint.Length == 0 || Focused) return;
        // Drawn in the edit's own formatting rectangle, where typed text would start
        RECT r = new RECT();
        SendMessage(Handle, EM_GETRECT, IntPtr.Zero, ref r);
        Rectangle area = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
        if (area.Width <= 0 || area.Height <= 0) area = ClientRectangle;
        using (Graphics g = CreateGraphics())
            TextRenderer.DrawText(g, _hint, Font, area, _hintColor,
                TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis);
    }
    protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
    protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }
    protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); if (TextLength == 0) Invalidate(); }
}

// A TextBox with both scroll bars : Windows paints the corner where they meet in a light colour,
// whatever the theme. It takes the colour of the bars.
public class TwoBarTextBox : TextBox
{
    [DllImport("user32.dll")] private static extern IntPtr GetWindowDC(IntPtr hWnd);
    [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hWnd, IntPtr hdc);
    [DllImport("gdi32.dll")]  private static extern int GetPixel(IntPtr hdc, int x, int y);
    private const int WM_NCPAINT = 0x0085;
    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg != WM_NCPAINT || Parent == null) return;
        // The bars lie between the client area and the border, which is the same on every side
        Rectangle client = RectangleToScreen(ClientRectangle);
        Point origin = Parent.PointToScreen(Location);
        int border = client.X - origin.X;
        Rectangle corner = Rectangle.FromLTRB(client.Right - origin.X, client.Bottom - origin.Y, Width - border, Height - border);
        if (corner.Width <= 0 || corner.Height <= 0) return;
        IntPtr hdc = GetWindowDC(Handle);
        if (hdc == IntPtr.Zero) return;
        try
        {
            // The edge of the vertical bar's last button, just above (-1 : not drawn, out of sight)
            int bar = GetPixel(hdc, corner.X + 1, corner.Y - corner.Height / 2);
            if (bar == -1) return;
            using (Graphics g = Graphics.FromHdc(hdc))
            using (SolidBrush brush = new SolidBrush(ColorTranslator.FromWin32(bar))) g.FillRectangle(brush, corner);
        }
        finally { ReleaseDC(Handle, hdc); }
    }
}

// -- DWM ROUNDED CORNERS --
public static class DwmHelper {
    [DllImport("dwmapi.dll", CharSet=CharSet.Unicode, SetLastError=true)]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, uint attr, ref int val, uint sz);
    public static void SetRoundedCorners(Form f) { int v=2; DwmSetWindowAttribute(f.Handle,33,ref v,sizeof(int)); }
}

// -- Drag-and-drop fix for elevated (admin) processes --
public class DragDropFix {
    [DllImport("shell32.dll")] public static extern void DragAcceptFiles(IntPtr hwnd, bool accept);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern uint DragQueryFile(IntPtr hDrop, uint iFile, [Out] System.Text.StringBuilder lpszFile, uint cch);
    [DllImport("shell32.dll")] public static extern void DragFinish(IntPtr hDrop);
    [DllImport("user32.dll")]  public static extern bool ChangeWindowMessageFilterEx(IntPtr hwnd, uint msg, uint action, IntPtr p);
    public static void Enable(IntPtr hwnd) {
        ChangeWindowMessageFilterEx(hwnd, 0x0233, 1, IntPtr.Zero);
        ChangeWindowMessageFilterEx(hwnd, 0x004A, 1, IntPtr.Zero);
        ChangeWindowMessageFilterEx(hwnd, 0x0049, 1, IntPtr.Zero);
        DragAcceptFiles(hwnd, true);
    }
    public static string[] GetDroppedFiles(IntPtr hDrop) {
        uint count = DragQueryFile(hDrop, 0xFFFFFFFF, null, 0);
        string[] files = new string[count];
        for (uint i = 0; i < count; i++) {
            uint size = DragQueryFile(hDrop, i, null, 0) + 1;
            System.Text.StringBuilder sb = new System.Text.StringBuilder((int)size);
            DragQueryFile(hDrop, i, sb, size);
            files[i] = sb.ToString();
        }
        DragFinish(hDrop);
        return files;
    }
}

// -- Native helpers --
public class NativeMethods
{
    [DllImport("user32.dll", CharSet = CharSet.Auto)] public static extern int SendMessage(IntPtr hWnd, int msg, int wParam, int lParam);
    [DllImport("uxtheme.dll", CharSet = CharSet.Unicode)] public static extern int SetWindowTheme(IntPtr hwnd, string appName, string idList);
    [DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
    [DllImport("user32.dll")]   public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
    public const int SW_HIDE = 0, SW_SHOW = 5;
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int SendMessageW(IntPtr hWnd, int msg, int wParam, string lParam);
}

// -- Dark mode : scrollbars + window frame --
public static class DarkMode
{
    [DllImport("uxtheme.dll", EntryPoint = "#135", SetLastError = true)]
    private static extern int SetPreferredAppMode(int mode);
    [DllImport("uxtheme.dll", EntryPoint = "#133", SetLastError = true)]
    private static extern bool AllowDarkModeForWindow(IntPtr hwnd, bool allow);
    [DllImport("dwmapi.dll")]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int val, int size);
    // The undocumented uxtheme ordinals exist from Windows 10 1809 (build 17763) : before,
    // the same numbers can be other functions. #135 is AllowDarkModeForApp(BOOL) in 1809
    // and SetPreferredAppMode from 1903 (build 18362).
    private static readonly int Build = ReadBuild();
    private static int ReadBuild() {
        try {
            int build;
            object value = Microsoft.Win32.Registry.GetValue("HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\\Windows NT\\CurrentVersion", "CurrentBuildNumber", "0");
            return int.TryParse(value as string, out build) ? build : 0;
        } catch { return 0; }
    }
    public static void Init() { if (Build < 17763) return; try { SetPreferredAppMode(1); } catch { } }
    // Force the process app mode to match Shortcuterie's OWN dark/light toggle
    // (2 = ForceDark, 3 = ForceLight) so themed scrollbars don't just follow the
    // system theme (AllowDark) and end up light while the app is dark.
    public static void SetAppMode(bool dark) {
        if (Build < 17763) return;
        try { SetPreferredAppMode(Build >= 18362 ? (dark ? 2 : 3) : (dark ? 1 : 0)); } catch { }
    }
    public static void ApplyControl(IntPtr hwnd, bool dark) {
        bool darkTheme = dark && Build >= 17763;
        // AllowDarkModeForWindow is REQUIRED for a ListView (SysListView32) to
        // honour the dark scrollbar theme ; a plain Panel works without it.
        if (Build >= 17763) { try { AllowDarkModeForWindow(hwnd, darkTheme); } catch { } }
        NativeMethods.SetWindowTheme(hwnd, darkTheme ? "DarkMode_Explorer" : "Explorer", null);
    }
    public static void ApplyWindowFrame(IntPtr hwnd, bool dark) {
        int v = dark ? 1 : 0;
        if (DwmSetWindowAttribute(hwnd, 20, ref v, sizeof(int)) != 0)
            DwmSetWindowAttribute(hwnd, 19, ref v, sizeof(int));
    }
}

// ==== TITLE BAR ====

public class DoubleBufferedPanel : Panel {
    public DoubleBufferedPanel() { DoubleBuffered = true;
        SetStyle(ControlStyles.AllPaintingInWmPaint|ControlStyles.UserPaint|ControlStyles.OptimizedDoubleBuffer,true); }
}
// Where the letters of a text come out once drawn : their shapes are moved to whole pixels
public static class TextInk {
    public static Rectangle Measure(string text, Font font, RectangleF area, StringFormat format, System.Drawing.Text.TextRenderingHint hint, int width, int height) {
        int left = width, top = height, right = 0, bottom = 0;
        using (Bitmap bitmap = new Bitmap(width, height, PixelFormat.Format32bppRgb)) {
            using (Graphics g = Graphics.FromImage(bitmap)) {
                g.Clear(Color.White);
                g.TextRenderingHint = hint;
                g.DrawString(text, font, Brushes.Black, area, format);
            }
            BitmapData data = bitmap.LockBits(new Rectangle(0, 0, width, height), ImageLockMode.ReadOnly, PixelFormat.Format32bppRgb);
            try {
                for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) {
                    int pixel = Marshal.ReadInt32(data.Scan0, y * data.Stride + x * 4);
                    if ((pixel & 0xFF) + (pixel >> 8 & 0xFF) + (pixel >> 16 & 0xFF) > 3 * 176) continue;   // white, or the blur around a letter
                    left = Math.Min(left, x); right = Math.Max(right, x + 1); top = Math.Min(top, y); bottom = Math.Max(bottom, y + 1);
                }
            }
            finally { bitmap.UnlockBits(data); }
        }
        return right > left ? Rectangle.FromLTRB(left, top, right, bottom) : Rectangle.Empty;
    }
}
public class HitTestPassThrough : NativeWindow {
    const int WM_NCHITTEST=0x84, HTTRANSPARENT=-1;
    protected override void WndProc(ref Message m) {
        if(m.Msg==WM_NCHITTEST){ m.Result=(IntPtr)HTTRANSPARENT; return; }
        base.WndProc(ref m); }
}
public class Win11TitleBar : Panel {
    [DllImport("user32.dll")] static extern int SendMessage(IntPtr h,int m,int w,int l);
    [DllImport("user32.dll")] static extern bool ReleaseCapture();
    const int WM_NCLBUTTONDOWN=0xA1, HT_CAPTION=2;
    public Win11TitleBar() { DoubleBuffered=true;
        SetStyle(ControlStyles.AllPaintingInWmPaint|ControlStyles.UserPaint|ControlStyles.OptimizedDoubleBuffer,true); }
    public static void DragForm(Form f){ ReleaseCapture(); SendMessage(f.Handle,WM_NCLBUTTONDOWN,HT_CAPTION,0); }
    protected override void OnMouseDown(MouseEventArgs e){ base.OnMouseDown(e); if(e.Button==MouseButtons.Left) DragForm(FindForm()); }
}
public class TitleBarButton : Label {
    private Color _hoverBack;
    private Color _normalBack;
    private Color _normalFore;
    private bool  _isCloseButton;
    public Color HoverBack  { get { return _hoverBack; }  set { _hoverBack = value; } }
    public Color NormalBack { get { return _normalBack; } set { _normalBack = value; } }
    public Color NormalFore { get { return _normalFore; } set { _normalFore = value; } }
    public bool  IsCloseButton { get { return _isCloseButton; } set { _isCloseButton = value; } }
    public TitleBarButton() { TextAlign=ContentAlignment.MiddleCenter;
        _normalBack=Color.FromArgb(240,240,240); _hoverBack=Color.FromArgb(218,218,218);
        _normalFore=Color.FromArgb(50,50,50);
        BackColor=_normalBack; ForeColor=_normalFore;
        Font=new Font("Segoe MDL2 Assets",10f); Cursor=Cursors.Default; Size=new Size(46,34); }
    protected override void OnMouseEnter(EventArgs e){ base.OnMouseEnter(e);
        BackColor=_isCloseButton?Color.FromArgb(196,43,28):_hoverBack;
        if(_isCloseButton) ForeColor=Color.White; }
    protected override void OnMouseLeave(EventArgs e){ base.OnMouseLeave(e);
        BackColor=_normalBack; ForeColor=_normalFore; }
}

// ==== ADS HELPER & ICON RESOLVER ====

// -- Files and their alternate data streams (NTFS, ReFS), which .NET's file classes cannot open --
public static class AdsHelper
{
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(
        string lpFileName, uint dwDesiredAccess, uint dwShareMode,
        IntPtr lpSecurityAttributes, uint dwCreationDisposition,
        uint dwFlagsAndAttributes, IntPtr hTemplateFile);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern bool DeleteFileW(string lpFileName);
    private const uint GENERIC_READ    = 0x80000000;
    private const uint GENERIC_WRITE   = 0x40000000;
    private const uint CREATE_ALWAYS   = 2;
    private const uint OPEN_EXISTING   = 3;
    private const uint FILE_ATTRIBUTE_NORMAL = 0x80;
    // Name of the stream holding an icon, derived from its content : the shell caches icons by
    // location, so a new icon needs a new one
    public static string IconStreamName(byte[] icoBytes)
    {
        uint hash = 2166136261;
        foreach (byte b in icoBytes) { hash ^= b; hash *= 16777619; }
        return "icon-" + hash.ToString("X8") + ".ico";
    }
    public static void WriteStream(string filePath, string streamName, byte[] data)
    {
        string adsPath = filePath + ":" + streamName;
        using (SafeFileHandle h = CreateFileW(adsPath, GENERIC_WRITE, 0,
            IntPtr.Zero, CREATE_ALWAYS, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero))
        {
            if (h.IsInvalid)
                throw new IOException("CreateFileW failed for : " + adsPath +
                    " (error " + Marshal.GetLastWin32Error() + ")");
            using (FileStream fs = new FileStream(h, FileAccess.Write))
                fs.Write(data, 0, data.Length);
        }
    }
    // Content of a stream, null when there is none
    public static byte[] ReadStream(string filePath, string streamName)
    {
        using (SafeFileHandle h = CreateFileW(filePath + ":" + streamName, GENERIC_READ, 1,
            IntPtr.Zero, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero))
        {
            if (h.IsInvalid) return null;
            using (FileStream fs = new FileStream(h, FileAccess.Read))
            {
                byte[] data = new byte[fs.Length];
                int offset = 0, read;
                while (offset < data.Length && (read = fs.Read(data, offset, data.Length - offset)) > 0) offset += read;
                return data;
            }
        }
    }
    // Length of a stream, -1 when there is none
    public static long GetStreamLength(string filePath, string streamName)
    {
        using (SafeFileHandle h = CreateFileW(filePath + ":" + streamName, GENERIC_READ, 1,
            IntPtr.Zero, OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, IntPtr.Zero))
        {
            if (h.IsInvalid) return -1;
            using (FileStream fs = new FileStream(h, FileAccess.Read)) return fs.Length;
        }
    }
    public static bool DeleteStream(string filePath, string streamName)
    {
        return DeleteFileW(filePath + ":" + streamName);
    }
    // Replaces the content of an existing file and keeps its streams
    public static void WriteInPlace(string filePath, byte[] content)
    {
        using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Write, FileShare.Read))
        {
            fs.Write(content, 0, content.Length);
            fs.SetLength(content.Length);
        }
    }
}

// -- Icons of files and of items of the shell --
public static class IconResolver
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr SHGetFileInfo(string pszPath, uint dwFileAttributes,
        ref SHFILEINFO psfi, uint cbFileInfo, uint uFlags);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr SHGetFileInfo(IntPtr pidl, uint dwFileAttributes,
        ref SHFILEINFO psfi, uint cbFileInfo, uint uFlags);
    [DllImport("shell32.dll")]
    private static extern int SHGetImageList(int iImageList, ref Guid riid, out IntPtr ppvObj);
    [DllImport("comctl32.dll")]
    private static extern IntPtr ImageList_GetIcon(IntPtr himl, int i, uint flags);
    [DllImport("user32.dll")]
    private static extern bool DestroyIcon(IntPtr hIcon);
    [DllImport("shlwapi.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int AssocQueryString(uint flags, uint str,
        string pszAssoc, string pszExtra, StringBuilder pszOut, ref uint pcchOut);
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    private struct SHFILEINFO
    {
        public IntPtr hIcon;
        public int iIcon;
        public uint dwAttributes;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 260)]
        public string szDisplayName;
        [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 80)]
        public string szTypeName;
    }
    private const uint SHGFI_PIDL           = 0x000008;
    private const uint SHGFI_ICON           = 0x000100;
    private const uint SHGFI_ICONLOCATION   = 0x001000;
    private const uint SHGFI_LARGEICON      = 0x000000;
    private const uint SHGFI_SYSICONINDEX   = 0x004000;
    private const uint ASSOCF_NONE          = 0x00000000;
    private const uint ASSOCSTR_DEFAULTICON = 5;
    private const int SHIL_EXTRALARGE = 2;
    private const int SHIL_JUMBO      = 4;
    private static readonly Guid IID_IImageList = new Guid("46EB5926-582E-4017-9FDF-E8998DAA0950");
    private static string _lastDiagnostic;
    public static string LastDiagnostic { get { return _lastDiagnostic; } }
    // Parse "path,index" format into path + integer index
    private static bool ParseIconReference(string raw, out string path, out int index)
    {
        path = null; index = 0;
        if (string.IsNullOrEmpty(raw)) return false;
        string expanded = Environment.ExpandEnvironmentVariables(raw.Trim().Trim('"'));
        int lastComma = expanded.LastIndexOf(',');
        if (lastComma > 0 && int.TryParse(expanded.Substring(lastComma + 1).Trim(), out index))
            expanded = expanded.Substring(0, lastComma).Trim();
        if (!File.Exists(expanded)) return false;
        path = expanded;
        return true;
    }
    // Step 1 : SHGetFileInfo SHGFI_ICONLOCATION
    public static string GetIconLocation(string filePath, out int iconIndex)
    {
        SHFILEINFO shfi = new SHFILEINFO();
        IntPtr result = SHGetFileInfo(filePath, 0, ref shfi,
            (uint)Marshal.SizeOf(typeof(SHFILEINFO)), SHGFI_ICONLOCATION);
        string raw = shfi.szDisplayName;
        iconIndex = shfi.iIcon;
        _lastDiagnostic = "GetIconLocation : raw='" + (raw == null ? "null" : raw) + "' iIcon=" + shfi.iIcon + " result=" + result;
        if (result != IntPtr.Zero && !string.IsNullOrEmpty(raw))
        {
            string path = Environment.ExpandEnvironmentVariables(raw);
            if (File.Exists(path)) return path;
            _lastDiagnostic += " | expanded='" + path + "' (NOT FOUND)";
        }
        return null;
    }
    // Step 2 : AssocQueryString ASSOCSTR_DEFAULTICON
    public static string GetAssocDefaultIcon(string extension, out int iconIndex)
    {
        iconIndex = 0;
        uint size = 512;
        StringBuilder sb = new StringBuilder((int)size);
        int hr = AssocQueryString(ASSOCF_NONE, ASSOCSTR_DEFAULTICON,
            extension, null, sb, ref size);
        string raw = sb.ToString();
        _lastDiagnostic = "GetAssocDefaultIcon('" + extension + "') : hr=0x" + hr.ToString("X") + " raw='" + raw + "'";
        if (hr != 0 || sb.Length == 0) return null;
        string path;
        if (ParseIconReference(raw, out path, out iconIndex))
        {
            _lastDiagnostic += " | parsed='" + path + "' index=" + iconIndex;
            return path;
        }
        _lastDiagnostic += " | ParseIconReference failed";
        return null;
    }
    // A text value of the registry (the default one of a key when name is null), or null
    private static string ReadText(Microsoft.Win32.RegistryKey root, string subKey, string name)
    {
        using (Microsoft.Win32.RegistryKey key = root.OpenSubKey(subKey)) return key == null ? null : key.GetValue(name) as string;
    }
    private static void AddOnce(List<string> list, string text)
    {
        if (!string.IsNullOrEmpty(text) && !list.Contains(text)) list.Add(text);
    }
    // The DefaultIcon of a class of files, as the registry holds it ("path,index"), or null
    public static string GetClassIcon(string className)
    {
        return ReadText(Microsoft.Win32.Registry.ClassesRoot, className + "\\DefaultIcon", null);
    }
    // Step 3 : Registry HKCR\.ext -> all ProgIDs -> DefaultIcon. The first primaryCount icons are
    // those of the extension, of its default ProgID and of the user's choice; the others, those of
    // the programs offered for it.
    public static string[] GetRegistryDefaultIcons(string extension, out int primaryCount)
    {
        List<string> primary = new List<string>(), progIds = new List<string>(), icons = new List<string>();
        primaryCount = 0;
        try
        {
            Microsoft.Win32.RegistryKey classes = Microsoft.Win32.Registry.ClassesRoot;
            AddOnce(primary, extension);
            AddOnce(primary, ReadText(classes, extension, null));
            AddOnce(primary, ReadText(Microsoft.Win32.Registry.CurrentUser,
                @"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\" + extension + @"\UserChoice", "ProgId"));
            foreach (string progId in primary) AddOnce(icons, GetClassIcon(progId));
            primaryCount = icons.Count;
            progIds.AddRange(primary);
            using (Microsoft.Win32.RegistryKey offered = classes.OpenSubKey(extension + "\\OpenWithProgids"))
                if (offered != null) foreach (string progId in offered.GetValueNames()) AddOnce(progIds, progId);
            AddOnce(progIds, extension.TrimStart('.') + "file");
            for (int i = primary.Count; i < progIds.Count; i++) AddOnce(icons, GetClassIcon(progIds[i]));
        }
        catch (Exception ex) { progIds.Add("exception : " + ex.Message); }
        _lastDiagnostic = "GetRegistryDefaultIcons('" + extension + "') : [" + string.Join(", ", progIds.ToArray()) +
            "], " + primary.Count + " primary -> [" + string.Join(" | ", icons.ToArray()) + "]";
        return icons.ToArray();
    }
    // Step 4 : High-quality shell bitmap via system image list (jumbo 256x256 or 48x48)
    public static Bitmap ExtractShellIcon(string filePath)
    {
        SHFILEINFO shfi = new SHFILEINFO();
        uint size = (uint)Marshal.SizeOf(typeof(SHFILEINFO));
        Bitmap bmp = null;
        if (SHGetFileInfo(filePath, 0, ref shfi, size, SHGFI_SYSICONINDEX) != IntPtr.Zero) bmp = FromImageList(shfi.iIcon);
        // Else the basic 32x32
        if (bmp == null && SHGetFileInfo(filePath, 0, ref shfi, size, SHGFI_ICON | SHGFI_LARGEICON) != IntPtr.Zero) bmp = ToBitmap(shfi.hIcon);
        _lastDiagnostic = "ExtractShellIcon : " + (bmp == null ? "none" : bmp.Width + "x" + bmp.Height) + ", sysIndex=" + shfi.iIcon;
        return bmp;
    }
    // The icon of an item of the shell, or null
    public static Bitmap ExtractItemIcon(IntPtr pidl)
    {
        SHFILEINFO shfi = new SHFILEINFO();
        if (pidl == IntPtr.Zero || SHGetFileInfo(pidl, 0, ref shfi, (uint)Marshal.SizeOf(typeof(SHFILEINFO)),
            SHGFI_PIDL | SHGFI_SYSICONINDEX) == IntPtr.Zero) return null;
        return FromImageList(shfi.iIcon);
    }
    // An icon of the system image list : 256x256, else 48x48. An icon without a large version is
    // drawn at 48x48 in a corner of the 256x256 one, which is then left aside.
    private static Bitmap FromImageList(int index)
    {
        Bitmap large = FromImageList(SHIL_JUMBO, index);
        if (large != null && large.Width > 48 && !IsInCorner(large, 48)) return large;
        Bitmap small = FromImageList(SHIL_EXTRALARGE, index);
        if (small == null) return large;
        if (large != null) large.Dispose();
        return small;
    }
    private static Bitmap FromImageList(int listId, int index)
    {
        IntPtr imageList; Guid iid = IID_IImageList;
        if (SHGetImageList(listId, ref iid, out imageList) != 0 || imageList == IntPtr.Zero) return null;
        // SHGetImageList hands over a reference to the system image list
        try { return ToBitmap(ImageList_GetIcon(imageList, index, 0)); } finally { Marshal.Release(imageList); }
    }
    // The bitmap of an icon handle, which is destroyed
    private static Bitmap ToBitmap(IntPtr hIcon)
    {
        if (hIcon == IntPtr.Zero) return null;
        try { using (Icon icon = Icon.FromHandle(hIcon)) using (Bitmap bitmap = icon.ToBitmap()) return new Bitmap(bitmap); }
        finally { DestroyIcon(hIcon); }
    }
    // True when everything outside the top left square of that size is transparent
    private static bool IsInCorner(Bitmap bitmap, int size)
    {
        BitmapData data = bitmap.LockBits(new Rectangle(0, 0, bitmap.Width, bitmap.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        try
        {
            int[] row = new int[bitmap.Width];
            for (int y = 0; y < bitmap.Height; y++)
            {
                Marshal.Copy(new IntPtr(data.Scan0.ToInt64() + (long)y * data.Stride), row, 0, row.Length);
                for (int x = y < size ? size : 0; x < row.Length; x++) if ((row[x] & unchecked((int)0xFF000000)) != 0) return false;
            }
            return true;
        }
        finally { bitmap.UnlockBits(data); }
    }
}

// -- Items dropped from the shell (a Store app, a Control Panel item) or named by a shell path --
public static class ShellDropHelper
{
    [DllImport("shell32.dll")]
    private static extern IntPtr ILCombine(IntPtr pidl1, IntPtr pidl2);

    // A copy of the ID list at an offset, freed by the caller; zero when it is not whole
    private static IntPtr CopyIdList(byte[] data, int offset)
    {
        for (int end = offset; end >= 0 && end <= data.Length - 2; end += BitConverter.ToUInt16(data, end))
        {
            if (BitConverter.ToUInt16(data, end) != 0) continue;
            IntPtr pidl = Marshal.AllocCoTaskMem(end + 2 - offset);
            Marshal.Copy(data, offset, pidl, end + 2 - offset);
            return pidl;
        }
        return IntPtr.Zero;
    }
    // ID list of the first item of a drop ("Shell IDList Array" : a count, the offset of the ID list
    // of the folder, then those of its items, relative to it), freed by the caller
    private static IntPtr GetFirstItem(byte[] cidaBytes)
    {
        if (cidaBytes == null || cidaBytes.Length < 12 || BitConverter.ToInt32(cidaBytes, 0) < 1) return IntPtr.Zero;
        IntPtr folder = CopyIdList(cidaBytes, BitConverter.ToInt32(cidaBytes, 4));
        IntPtr item = CopyIdList(cidaBytes, BitConverter.ToInt32(cidaBytes, 8));
        try { return folder == IntPtr.Zero || item == IntPtr.Zero ? IntPtr.Zero : ILCombine(folder, item); }
        finally { Marshal.FreeCoTaskMem(folder); Marshal.FreeCoTaskMem(item); }
    }
    // Shell path of the item dropped ("shell:AppsFolder\Microsoft.WindowsCalculator_8wekyb3d8bbwe!App")
    public static string ResolvePath(byte[] cidaBytes)
    {
        IntPtr pidl = GetFirstItem(cidaBytes);
        try { return ShortcutHelper.GetShellPath(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
    }
    // Name the shell shows for it ("Calculator")
    public static string ResolveDisplayName(byte[] cidaBytes)
    {
        IntPtr pidl = GetFirstItem(cidaBytes);
        try { return ShortcutHelper.GetShownName(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
    }
    public static Bitmap ExtractIconFromCida(byte[] cidaBytes)
    {
        IntPtr pidl = GetFirstItem(cidaBytes);
        try { return IconResolver.ExtractItemIcon(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
    }
    public static Bitmap ExtractIconFromShellPath(string shellPath)
    {
        IntPtr pidl = ShortcutHelper.ParseShellPath(shellPath);
        try { return IconResolver.ExtractItemIcon(pidl); } finally { Marshal.FreeCoTaskMem(pidl); }
    }
}

// ==== TASKBAR PIN ====

public static class TaskbarPinHelper
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr ILCreateFromPathW(string pszPath);
    [DllImport("shell32.dll")]
    private static extern IntPtr ILFindChild(IntPtr parent, IntPtr child);
    [DllImport("shell32.dll")]
    private static extern uint ILGetSize(IntPtr pidl);
    [DllImport("shell32.dll")]
    private static extern int SHGetKnownFolderPath(ref Guid rfid, uint dwFlags, IntPtr hToken, out IntPtr ppszPath);
    [DllImport("shell32.dll")]
    private static extern IntPtr ILCombine(IntPtr pidl1, IntPtr pidl2);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern int SHCreateItemFromParsingName(string pszPath, IntPtr pbc, ref Guid riid, out IntPtr ppv);
    [DllImport("shell32.dll")]
    private static extern int SHCreateItemFromIDList(IntPtr pidl, ref Guid riid, out IntPtr ppv);
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    private static extern bool SHGetPathFromIDListW(IntPtr pidl, StringBuilder pszPath);
    [DllImport("shell32.dll")]
    private static extern int SHGetSpecialFolderLocation(IntPtr hwnd, int csidl, out IntPtr ppidl);
    [DllImport("shell32.dll")]
    private static extern void SHChangeNotify(int wEventId, uint uFlags, IntPtr dwItem1, IntPtr dwItem2);
    [DllImport("ole32.dll")]
    private static extern int CoCreateInstance(ref Guid rclsid, IntPtr pUnk, uint ctx, ref Guid riid, out IntPtr ppv);
    [DllImport("ole32.dll")]
    private static extern int CreateStreamOnHGlobal(IntPtr memory, bool deleteOnRelease, out IntPtr stream);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    private static extern IntPtr FindWindowEx(IntPtr hwndParent, IntPtr hwndChildAfter, string lpszClass, string lpszWindow);
    [DllImport("user32.dll")]
    private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")]
    private static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam, uint fuFlags, uint uTimeout, out IntPtr lpdwResult);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr CreateMutexExW(IntPtr lpMutexAttributes, string lpName, uint dwFlags, uint dwDesiredAccess);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool ReleaseMutex(IntPtr hMutex);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool CloseHandle(IntPtr hObject);
    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(string lpFileName, uint dwDesiredAccess, uint dwShareMode,
        IntPtr lpSecurityAttributes, uint dwCreationDisposition, uint dwFlagsAndAttributes, IntPtr hTemplateFile);
    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool DeviceIoControl(SafeFileHandle hDevice, uint dwIoControlCode, IntPtr lpInBuffer, uint nInBufferSize,
        byte[] lpOutBuffer, uint nOutBufferSize, out uint lpBytesReturned, IntPtr lpOverlapped);

    // Methods of COM objects, called through their place in the object's table
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate uint FnRelease(IntPtr p);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnQueryInterface(IntPtr p, ref Guid iid, out IntPtr result);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnSetIDList(IntPtr p, IntPtr pidl);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnGetAppIDForShortcut(IntPtr p, IntPtr psi, out IntPtr appId);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnGetPropertyText(IntPtr p, ref PropertyKey key, out IntPtr text);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnGetFlags(IntPtr p, out uint flags);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnSetFlags(IntPtr p, uint flags);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnPersistStreamSave(IntPtr p, IntPtr stream, int clearDirty);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnStreamSeek(IntPtr p, long offset, uint origin, out long position);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnStreamRead(IntPtr p, [Out] byte[] data, uint count, out uint read);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnEnumPins(IntPtr p, out IntPtr pins);
    [UnmanagedFunctionPointer(CallingConvention.StdCall)] private delegate int FnEnumNext(IntPtr p, uint count, out IntPtr child, out uint fetched);
    [StructLayout(LayoutKind.Sequential)] private struct PropertyKey { public Guid FormatId; public uint PropertyId; }
    private static readonly Guid CLSID_ShellLink        = new Guid("00021401-0000-0000-C000-000000000046");
    private static readonly Guid IID_IShellLinkW        = new Guid("000214F9-0000-0000-C000-000000000046");
    private static readonly Guid IID_IShellLinkDataList = new Guid("45E2B4AE-B1C3-11D0-B92F-00A0C90312E1");
    private static readonly Guid IID_IPersistStream     = new Guid("00000109-0000-0000-C000-000000000046");
    private static readonly Guid IID_IShellItem         = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");
    private static readonly Guid IID_IShellItem2        = new Guid("7E9FB0D3-919F-4307-AB2E-9B1860310C93");
    private static readonly Guid CLSID_AppResolver      = new Guid("660B90C8-73A9-4B58-8CAE-355B7F55341B");
    private static readonly Guid[] IID_AppResolvers     = { new Guid("DE25675A-72DE-44B4-9373-05170450C140"), new Guid("46A6EEFF-908E-4DC6-92A6-64BE9177B41C") };
    private static readonly Guid CLSID_TaskbandPin      = new Guid("90AA3A4E-1CBA-4233-B8BB-535773D48449");
    private static readonly Guid IID_IPinnedList3       = new Guid("0DD79AE2-D156-45D4-9EEB-3B549769E940");

    private static T Slot<T>(IntPtr comObject, int slot) where T : class
    {
        return (T)(object)Marshal.GetDelegateForFunctionPointer(Marshal.ReadIntPtr(Marshal.ReadIntPtr(comObject), slot * IntPtr.Size), typeof(T));
    }
    private static void Release(params IntPtr[] comObjects)
    {
        foreach (IntPtr comObject in comObjects) if (comObject != IntPtr.Zero) Slot<FnRelease>(comObject, 2)(comObject);
    }
    private static void RequireSuccess(int hr) { if (hr < 0) Marshal.ThrowExceptionForHR(hr); }
    private static string TakeText(IntPtr text)
    {
        try { return Marshal.PtrToStringUni(text) ?? ""; } finally { Marshal.FreeCoTaskMem(text); }
    }

    // -- Items of the pin list --
    private static bool IsBlock(byte[] item, int pos)
    {
        if (pos + 8 > item.Length) return false;
        int size = BitConverter.ToUInt16(item, pos);
        return size >= 8 && pos + size <= item.Length && BitConverter.ToUInt16(item, pos + 6) == 0xBEEF;
    }
    // Offset of the first block, else 0
    private static int FirstBlock(byte[] item)
    {
        if (item.Length < 12) return 0;
        int first = BitConverter.ToUInt16(item, item.Length - 2), pos = first;
        if (first < 4 || first >= item.Length) return 0;
        while (pos < item.Length && IsBlock(item, pos)) pos += BitConverter.ToUInt16(item, pos);
        return pos == item.Length ? first : 0;
    }
    // Offset of the first block with this signature, or -1
    private static int FindBlock(byte[] item, uint signature)
    {
        int first = FirstBlock(item);
        for (int pos = first; first != 0 && pos < item.Length; pos += BitConverter.ToUInt16(item, pos))
            if (BitConverter.ToUInt32(item, pos + 4) == signature) return pos;
        return -1;
    }
    private static void Put16(byte[] data, int pos, int value) { data[pos] = (byte)value; data[pos + 1] = (byte)(value >> 8); }
    // The item repaired; null when there is nothing to repair
    private static byte[] RepairItem(byte[] item)
    {
        int cb = item.Length;
        if (cb < 12) return null;
        int first = BitConverter.ToUInt16(item, cb - 2);
        if (first < 4 || first >= cb) return null;
        List<int> starts = new List<int>(), sizes = new List<int>();
        bool changed = false;
        int pos = first;
        while (pos < cb)
        {
            if (IsBlock(item, pos)) { starts.Add(pos); sizes.Add(BitConverter.ToUInt16(item, pos)); pos += BitConverter.ToUInt16(item, pos); }
            else if (starts.Count > 0 && pos + 2 <= cb && BitConverter.ToUInt16(item, pos) == first && (pos + 2 == cb || IsBlock(item, pos + 2))) { sizes[sizes.Count - 1] += 2; pos += 2; changed = true; }
            else return null;
        }
        if (!changed) return null;
        List<string> seen = new List<string>();
        List<int> written = new List<int>();
        MemoryStream ms = new MemoryStream();
        ms.Write(item, 0, first);
        for (int i = 0; i < starts.Count; i++)
        {
            string content = sizes[i] + ":" + Convert.ToBase64String(item, starts[i] + 2, sizes[i] - 4);
            if (seen.Contains(content)) continue;
            seen.Add(content);
            written.Add((int)ms.Length); written.Add(sizes[i]);
            ms.Write(item, starts[i], sizes[i]);
        }
        byte[] result = ms.ToArray();
        for (int i = 0; i < written.Count; i += 2) Put16(result, written[i], written[i + 1]);
        Put16(result, 0, result.Length);
        return result;
    }
    private static string ItemAppId(byte[] item)
    {
        int pos = FindBlock(item, 0xBEEF001D);
        if (pos < 0) return "";
        int end = pos + BitConverter.ToUInt16(item, pos), stop = pos + 10;
        while (stop + 1 < end && (item[stop] != 0 || item[stop + 1] != 0)) stop += 2;
        return stop > end ? "" : Encoding.Unicode.GetString(item, pos + 10, stop - pos - 10);
    }
    // The item holding this AppID in place of the one it had
    private static byte[] WithAppId(byte[] item, string appId)
    {
        int first = FirstBlock(item);
        MemoryStream ms = new MemoryStream();
        ms.Write(item, 0, first == 0 ? item.Length : first);
        for (int pos = first; first != 0 && pos < item.Length; pos += BitConverter.ToUInt16(item, pos))
            if (BitConverter.ToUInt32(item, pos + 4) != 0xBEEF001D) ms.Write(item, pos, BitConverter.ToUInt16(item, pos));
        if (first == 0) first = item.Length;
        byte[] text = Encoding.Unicode.GetBytes(appId + "\0"), block = new byte[12 + text.Length];
        Put16(block, 0, block.Length);
        Array.Copy(BitConverter.GetBytes(0xBEEF001Du), 0, block, 4, 4);
        Put16(block, 8, 2);
        Array.Copy(text, 0, block, 10, text.Length);
        Put16(block, block.Length - 2, first);
        ms.Write(block, 0, block.Length);
        if (ms.Length > 0xFFFF) throw new InvalidOperationException("The AppID is too long.");
        byte[] result = ms.ToArray();
        Put16(result, 0, result.Length);
        return result;
    }

    // -- Entries of the pin list --
    private static int LastItemOffset(byte[] entry)
    {
        int pos = 5, last = 0;
        while (pos + 2 <= entry.Length)
        {
            int size = BitConverter.ToUInt16(entry, pos);
            if (size == 0) break;
            if (size < 2 || pos + size > entry.Length) return 0;
            last = pos; pos += size;
        }
        return last;
    }
    // The last item of an entry, repaired when needed; null when there is none
    private static byte[] LastItem(byte[] entry, out bool repaired)
    {
        int last = LastItemOffset(entry);
        repaired = false;
        if (last == 0) return null;
        byte[] item = new byte[BitConverter.ToUInt16(entry, last)];
        Array.Copy(entry, last, item, 0, item.Length);
        byte[] repairedItem = RepairItem(item);
        repaired = repairedItem != null;
        return repaired ? repairedItem : item;
    }
    private static byte[] WithLastItem(byte[] entry, byte[] item)
    {
        int last = LastItemOffset(entry);
        byte[] result = new byte[last + item.Length + 2];
        Array.Copy(entry, 0, result, 0, last);
        Array.Copy(BitConverter.GetBytes((uint)(result.Length - 5)), 0, result, 1, 4);
        Array.Copy(item, 0, result, last, item.Length);
        return result;
    }
    public static string GetEntryAppId(byte[] entry)
    {
        bool repaired;
        byte[] item = LastItem(entry, out repaired);
        return item == null ? "" : ItemAppId(item);
    }
    // True for an entry that is no longer a pin
    public static bool IsRetiredEntry(byte[] entry)
    {
        bool repaired;
        byte[] item = LastItem(entry, out repaired);
        return item != null && FindBlock(item, 0xBEEF002C) >= 0;
    }
    // The entry repaired and holding appId; null when it needs no change
    public static byte[] FixEntry(byte[] entry, string appId)
    {
        bool changed;
        byte[] item = LastItem(entry, out changed);
        if (item == null) return null;
        if (!string.IsNullOrEmpty(appId) && !string.Equals(ItemAppId(item), appId, StringComparison.OrdinalIgnoreCase)) { item = WithAppId(item, appId); changed = true; }
        return changed ? WithLastItem(entry, item) : null;
    }
    // ID list of the item an entry points to, freed by the caller; zero when the entry is malformed
    private static IntPtr EntryIdList(byte[] entry)
    {
        IntPtr pidl = Marshal.AllocCoTaskMem(entry.Length - 5), root = IntPtr.Zero;
        Marshal.Copy(entry, 5, pidl, entry.Length - 5);
        if (entry[0] == 0) return pidl;
        try { return SHGetSpecialFolderLocation(IntPtr.Zero, entry[0], out root) == 0 ? ILCombine(root, pidl) : IntPtr.Zero; }
        finally { Marshal.FreeCoTaskMem(pidl); Marshal.FreeCoTaskMem(root); }
    }
    // File an entry points to, "" when it is none
    public static string GetEntryPath(byte[] entry)
    {
        IntPtr pidl = EntryIdList(entry);
        try
        {
            StringBuilder path = new StringBuilder(1024);
            return pidl != IntPtr.Zero && SHGetPathFromIDListW(pidl, path) ? path.ToString() : "";
        }
        finally { Marshal.FreeCoTaskMem(pidl); }
    }
    // Entry of a pinned shortcut
    public static byte[] CreateEntry(string lnkPath, string appId)
    {
        Guid folderId = new Guid("9E3995AB-1F9C-4F13-B827-48B24B6C7174");   // FOLDERID_UserPinned
        IntPtr folderPath, folder = IntPtr.Zero, shortcut = ILCreateFromPathW(lnkPath), child = IntPtr.Zero;
        if (shortcut == IntPtr.Zero) throw new InvalidOperationException("The shell gives no item for the pinned shortcut.");
        try
        {
            if (SHGetKnownFolderPath(ref folderId, 0, IntPtr.Zero, out folderPath) == 0) folder = ILCreateFromPathW(TakeText(folderPath));
            if (folder != IntPtr.Zero) child = ILFindChild(folder, shortcut);
            byte[] root = new byte[child == IntPtr.Zero ? 0 : 20];
            if (root.Length > 0)
            {
                Put16(root, 0, root.Length);
                Put16(root, 2, 0x801F);
                Array.Copy(new Guid("1F3427C8-5C10-4210-AA03-2EE45287D668").ToByteArray(), 0, root, 4, 16);
            }
            else child = shortcut;
            int childSize = (int)ILGetSize(child);
            byte[] entry = new byte[5 + root.Length + childSize];
            Array.Copy(BitConverter.GetBytes((uint)(root.Length + childSize)), 0, entry, 1, 4);
            Array.Copy(root, 0, entry, 5, root.Length);
            Marshal.Copy(child, entry, 5 + root.Length, childSize);
            return FixEntry(entry, appId) ?? entry;
        }
        finally { Marshal.FreeCoTaskMem(folder); Marshal.FreeCoTaskMem(shortcut); }
    }
    // Record of an entry
    public static byte[] CreateRecord(byte[] entry)
    {
        IntPtr pidl = EntryIdList(entry), link = IntPtr.Zero, dataList = IntPtr.Zero, persist = IntPtr.Zero, stream = IntPtr.Zero;
        if (pidl == IntPtr.Zero) throw new InvalidOperationException("The pin list holds a malformed entry.");
        try
        {
            Guid cls = CLSID_ShellLink, iid = IID_IShellLinkW;
            uint flags, read; long size, position;
            RequireSuccess(CoCreateInstance(ref cls, IntPtr.Zero, 1, ref iid, out link));
            iid = IID_IShellLinkDataList;
            RequireSuccess(Slot<FnQueryInterface>(link, 0)(link, ref iid, out dataList));
            RequireSuccess(Slot<FnGetFlags>(dataList, 6)(dataList, out flags));
            RequireSuccess(Slot<FnSetFlags>(dataList, 7)(dataList, flags | 0x00800000));   // SLDF_ALLOW_LINK_TO_LINK
            RequireSuccess(Slot<FnSetIDList>(link, 5)(link, pidl));
            iid = IID_IPersistStream;
            RequireSuccess(Slot<FnQueryInterface>(link, 0)(link, ref iid, out persist));
            RequireSuccess(CreateStreamOnHGlobal(IntPtr.Zero, true, out stream));
            RequireSuccess(Slot<FnPersistStreamSave>(persist, 6)(persist, stream, 1));
            RequireSuccess(Slot<FnStreamSeek>(stream, 5)(stream, 0, 1, out size));
            RequireSuccess(Slot<FnStreamSeek>(stream, 5)(stream, 0, 0, out position));
            byte[] data = new byte[size];
            RequireSuccess(Slot<FnStreamRead>(stream, 3)(stream, data, (uint)size, out read));
            if (read != size) throw new InvalidOperationException("The record of a pin could not be read whole.");
            byte[] record = new byte[4 + size];
            Array.Copy(BitConverter.GetBytes((uint)size), record, 4);
            Array.Copy(data, 0, record, 4, data.Length);
            return record;
        }
        finally
        {
            Release(stream, persist, dataList, link);
            Marshal.FreeCoTaskMem(pidl);
        }
    }
    // True when a record is whole
    internal static bool IsWindowsRecord(byte[] record)
    {
        return record.Length >= 4 + 0x4C && BitConverter.ToUInt32(record, 4) == 0x4C && (BitConverter.ToUInt32(record, 24) & 0x00800001) == 0x00800001;
    }

    // -- AppIDs --
    // The AppID of a shortcut, "" for none
    public static string GetShortcutAppId(string lnkPath)
    {
        Guid iid = IID_IShellItem;
        IntPtr item, resolver = IntPtr.Zero, appId;
        if (SHCreateItemFromParsingName(lnkPath, IntPtr.Zero, ref iid, out item) != 0) return "";
        try
        {
            foreach (Guid resolverIid in IID_AppResolvers)
            {
                Guid cls = CLSID_AppResolver;
                iid = resolverIid;
                if (CoCreateInstance(ref cls, IntPtr.Zero, 0x17, ref iid, out resolver) == 0) break;
                resolver = IntPtr.Zero;
            }
            if (resolver == IntPtr.Zero || Slot<FnGetAppIDForShortcut>(resolver, 3)(resolver, item, out appId) != 0 || appId == IntPtr.Zero) return "";
            return TakeText(appId);
        }
        finally { Release(resolver, item); }
    }
    // The AppID of the item a shortcut points to, "" when it points to nothing
    public static string GetItemAppId(string lnkPath)
    {
        IntPtr pidl = ShortcutHelper.GetIdList(lnkPath), item = IntPtr.Zero, text;
        if (pidl == IntPtr.Zero) return "";
        try
        {
            Guid iid = IID_IShellItem2;
            PropertyKey key = new PropertyKey();
            key.FormatId = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");
            key.PropertyId = 5;
            if (SHCreateItemFromIDList(pidl, ref iid, out item) == 0 && Slot<FnGetPropertyText>(item, 17)(item, ref key, out text) == 0 && text != IntPtr.Zero)
            {
                string appId = TakeText(text);
                if (appId.Length > 0) return appId;
            }
            string name = ShortcutHelper.GetShellPath(pidl);
            if (string.IsNullOrEmpty(name)) return "";
            if (name.StartsWith("shell:AppsFolder\\", StringComparison.OrdinalIgnoreCase)) return name.Substring(17);
            return name.IndexOf(':') >= 0 || name.StartsWith("\\\\") ? name : name + "\\" + ShortcutHelper.GetShownName(pidl);
        }
        finally { Release(item); Marshal.FreeCoTaskMem(pidl); }
    }
    // The AppID of the application an execution alias starts; "" for any other file
    public static string GetAliasAppId(string path)
    {
        using (SafeFileHandle handle = CreateFileW(path, 0, 7, IntPtr.Zero, 3, 0x02200000, IntPtr.Zero))   // FILE_FLAG_OPEN_REPARSE_POINT
        {
            byte[] data = new byte[16384];
            uint size;
            if (handle.IsInvalid || !DeviceIoControl(handle, 0x000900A8, IntPtr.Zero, 0, data, (uint)data.Length, out size, IntPtr.Zero)) return "";   // FSCTL_GET_REPARSE_POINT
            if (size <= 12 || BitConverter.ToUInt32(data, 0) != 0x8000001B) return "";   // IO_REPARSE_TAG_APPEXECLINK
            string[] fields = Encoding.Unicode.GetString(data, 12, (int)size - 12).Split('\0');
            return fields.Length > 1 ? fields[1] : "";
        }
    }

    // -- The taskbar --
    // Number of pins, -1 when Windows does not tell
    public static int CountPinnedItems()
    {
        Guid cls = CLSID_TaskbandPin, iid = IID_IPinnedList3;
        IntPtr pinnedList, pins = IntPtr.Zero, pidl;
        uint fetched;
        if (CoCreateInstance(ref cls, IntPtr.Zero, 0x17, ref iid, out pinnedList) != 0) return -1;
        try
        {
            if (Slot<FnEnumPins>(pinnedList, 3)(pinnedList, out pins) != 0 || pins == IntPtr.Zero) return -1;
            int count = 0;
            while (Slot<FnEnumNext>(pins, 3)(pins, 1, out pidl, out fetched) == 0 && pidl != IntPtr.Zero) { Marshal.FreeCoTaskMem(pidl); count++; }
            return count;
        }
        finally { Release(pins, pinnedList); }
    }
    // The taskbar of Windows, or zero : another program can have one of its own
    private static IntPtr FindPinnedItemsBand()
    {
        IntPtr taskbar = IntPtr.Zero, band = IntPtr.Zero;
        while (band == IntPtr.Zero && (taskbar = FindWindowEx(IntPtr.Zero, taskbar, "Shell_TrayWnd", null)) != IntPtr.Zero)
        {
            IntPtr rebar = FindWindowEx(taskbar, IntPtr.Zero, "ReBarWindow32", null);
            if (rebar != IntPtr.Zero) band = FindWindowEx(rebar, IntPtr.Zero, "MSTaskSwWClass", null);
        }
        return band;
    }
    // Tells the taskbar that its pin list changed
    public static void SendPinNotify()
    {
        IntPtr band = FindPinnedItemsBand();
        if (band != IntPtr.Zero) PostMessage(band, 0x446, IntPtr.Zero, IntPtr.Zero);
    }
    // Returns once the taskbar is up to date
    public static void WaitForTaskbarReading()
    {
        IntPtr band = FindPinnedItemsBand(), answer;
        if (band != IntPtr.Zero) SendMessageTimeout(band, 0x446, IntPtr.Zero, IntPtr.Zero, 0x000A, 5000, out answer);   // SMTO_ABORTIFHUNG | SMTO_NOTIMEOUTIFNOTHUNG
    }
    // Tells that a shortcut changed
    public static void NotifyShortcutChanged(string lnkPath)
    {
        IntPtr path = Marshal.StringToHGlobalUni(lnkPath);
        try
        {
            SHChangeNotify(0x00000001, 0x1005, path, path);          // SHCNE_RENAMEITEM, SHCNF_PATHW | SHCNF_FLUSH
            SHChangeNotify(0x00002000, 0x1005, path, IntPtr.Zero);   // SHCNE_UPDATEITEM
        }
        finally { Marshal.FreeHGlobal(path); }
    }
    // The mutex of the pin list
    private static IntPtr _mutexHandle = IntPtr.Zero;
    public static bool AcquirePinMutex(int timeoutMs)
    {
        if (_mutexHandle != IntPtr.Zero) return false;
        IntPtr handle = CreateMutexExW(IntPtr.Zero, "TaskbarPinListMutex", 0, 0x001F0001);
        if (handle == IntPtr.Zero) return false;
        uint result = WaitForSingleObject(handle, (uint)timeoutMs);
        if (result == 0 || result == 0x80) { _mutexHandle = handle; return true; }
        CloseHandle(handle);
        return false;
    }
    public static void ReleasePinMutex()
    {
        if (_mutexHandle == IntPtr.Zero) return;
        ReleaseMutex(_mutexHandle); CloseHandle(_mutexHandle);
        _mutexHandle = IntPtr.Zero;
    }

    public static bool BytesEqual(byte[] left, byte[] right)
    {
        int leftLength = left == null ? 0 : left.Length, rightLength = right == null ? 0 : right.Length;
        if (leftLength != rightLength) return false;
        for (int i = 0; i < leftLength; i++) if (left[i] != right[i]) return false;
        return true;
    }
    // True when two shortcuts are the same but for when their target was last used
    public static bool IsSameShortcut(byte[] left, byte[] right)
    {
        if (left.Length != right.Length || left.Length < 0x4E || BitConverter.ToUInt32(left, 0) != 0x4C) return BytesEqual(left, right);
        byte[] compared = (byte[])left.Clone();
        Array.Copy(right, 0x24, compared, 0x24, 8);
        int end = (BitConverter.ToUInt32(left, 0x14) & 1) == 0 ? 0 : Math.Min(left.Length, 0x4E + BitConverter.ToUInt16(left, 0x4C));
        for (int pos = 0x4E, size; pos + 2 <= end && (size = BitConverter.ToUInt16(left, pos)) >= 2 && pos + size <= end; pos += size)
        {
            byte[] item = new byte[size];
            Array.Copy(left, pos, item, 0, size);
            int block = FindBlock(item, 0xBEEF0004);
            if (block >= 0 && block + 16 <= size) Array.Copy(right, pos + block + 12, compared, pos + block + 12, 4);
        }
        return BytesEqual(compared, right);
    }
}

// -- The pin list : its entries and their records --
public sealed class TaskbarPinList
{
    private readonly List<byte[]> entries = new List<byte[]>(), records = new List<byte[]>();
    // True when the list read was not whole
    private bool wasDamaged;
    public bool WasDamaged { get { return wasDamaged; } }

    public static TaskbarPinList Parse(byte[] favorites, byte[] resolve)
    {
        TaskbarPinList list = new TaskbarPinList();
        int pos = 0, last = favorites == null ? -1 : favorites.Length - 1;
        while (pos < last || (pos == last && favorites[pos] != 0xFF))
        {
            int end = EntryEnd(favorites, pos, list.wasDamaged);
            if (end < 0) { list.wasDamaged = true; pos++; continue; }
            byte[] entry = new byte[end - pos];
            Array.Copy(favorites, pos, entry, 0, entry.Length);
            list.entries.Add(entry);
            pos = end;
        }
        if (last >= 0 && pos != last) list.wasDamaged = true;
        pos = 0;
        while (!list.wasDamaged && resolve != null && pos + 4 <= resolve.Length && list.records.Count < list.entries.Count)
        {
            uint size = BitConverter.ToUInt32(resolve, pos);
            if (size > (long)resolve.Length - pos - 4) { list.records.Clear(); break; }
            byte[] record = new byte[4 + size];
            Array.Copy(resolve, pos, record, 0, record.Length);
            list.records.Add(record);
            pos += record.Length;
        }
        while (list.records.Count < list.entries.Count) list.records.Add(new byte[4]);
        return list;
    }
    // End of the entry starting at pos, -1 when it is not a whole one
    private static int EntryEnd(byte[] favorites, int pos, bool rootOnly)
    {
        if (pos + 7 > favorites.Length) return -1;
        uint size = BitConverter.ToUInt32(favorites, pos + 1);
        if (size < 2 || size > (long)favorites.Length - pos - 5) return -1;
        int end = pos + 5 + (int)size, item = pos + 5;
        if (rootOnly && (size < 22 || favorites[pos] != 0 || BitConverter.ToUInt16(favorites, item) < 20 || favorites[item + 2] != 0x1F)) return -1;
        while (item + 2 <= end && BitConverter.ToUInt16(favorites, item) != 0)
        {
            int itemSize = BitConverter.ToUInt16(favorites, item);
            if (itemSize < 2 || itemSize > end - item) return -1;
            item += itemSize;
        }
        return item + 2 == end ? end : -1;
    }

    public int Count { get { return entries.Count; } }
    public bool IsActive(int index) { return index >= 0 && !TaskbarPinHelper.IsRetiredEntry(entries[index]); }
    // Number of pins Windows shows
    public int ActiveCount { get { int count = 0; for (int i = 0; i < entries.Count; i++) if (IsActive(i)) count++; return count; } }
    public byte[] GetEntry(int index) { return entries[index]; }
    public int Add(byte[] entry) { entries.Add(entry); records.Add(new byte[4]); return entries.Count - 1; }
    public void SetEntry(int index, byte[] entry, bool isRepaired) { entries[index] = entry; if (!isRepaired) records[index] = new byte[4]; }
    public void SetRecord(int index, byte[] record) { records[index] = record; }
    // True for an active entry whose record has to be made
    public bool NeedsRecord(int index, bool anyForm)
    {
        return IsActive(index) && (records[index].Length == 4 || (!anyForm && !TaskbarPinHelper.IsWindowsRecord(records[index])));
    }
    // Index of the entry of a file or of an AppID, an active one first; -1 when there is none
    public int IndexOfPath(string path) { return IndexOf(path, true); }
    public int IndexOfAppId(string appId) { return IndexOf(appId, false); }
    private int IndexOf(string text, bool isPath)
    {
        int retired = -1;
        for (int i = 0; i < entries.Count && !string.IsNullOrEmpty(text); i++)
        {
            string found = isPath ? TaskbarPinHelper.GetEntryPath(entries[i]) : TaskbarPinHelper.GetEntryAppId(entries[i]);
            if (!string.Equals(found, text, StringComparison.OrdinalIgnoreCase)) continue;
            if (IsActive(i)) return i;
            if (retired < 0) retired = i;
        }
        return retired;
    }

    public byte[] Favorites { get { return Join(entries, true); } }
    public byte[] Resolve { get { return Join(records, false); } }
    private static byte[] Join(List<byte[]> parts, bool isEnded)
    {
        MemoryStream ms = new MemoryStream();
        foreach (byte[] part in parts) ms.Write(part, 0, part.Length);
        if (isEnded) ms.WriteByte(0xFF);
        return ms.ToArray();
    }
}
'@
}
try {[System.Windows.Forms.Application]::EnableVisualStyles()}      catch {}
try {[DPIAware]::SetDpiAwareness([DPIAware]::PER_MONITOR_AWARE_V2)} catch {}

# Scaling of the primary display (its DPI, read once the process is DPI aware)
function Get-DisplayPrimaryScaling {
    $graphics = [System.Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
    try { if ($graphics.DpiX -gt 0) { return [float]($graphics.DpiX / 96.0) } else { return [float]1.0 } }
    finally { $graphics.Dispose() }
}
$script:DPI_Factor = Get-DisplayPrimaryScaling
$script:StartupDpiFactor = $script:DPI_Factor

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)

[TaskBarHelper]::SetAppId($script:AppId)

#region -- ICON -

$iconBase64 = ""
if ([string]::IsNullOrEmpty($iconBase64)) {
    # Drawn at the largest icon size : every smaller size is a reduction of it, none an enlargement
    $bmp = New-Object System.Drawing.Bitmap(256, 256)
    $bmp.SetResolution(96, 96)
    $g   = [System.Drawing.Graphics]::FromImage($bmp)
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAlias
    $g.Clear([System.Drawing.Color]::FromArgb(0, 120, 212))
    $f  = New-Object System.Drawing.Font("Segoe UI", 192, [System.Drawing.FontStyle]::Bold)
    $sf = New-Object System.Drawing.StringFormat
    $sf.Alignment = $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
    $g.DrawString("S", $f, [System.Drawing.Brushes]::White, (New-Object System.Drawing.RectangleF(0, 0, 256, 256)), $sf)
    $f.Dispose(); $sf.Dispose(); $g.Dispose()
    $iconImage = $bmp
    $script:AppIcoBytes = [IcoBuilder]::BuildFromBitmap($bmp)
} else {
    $iconBytes  = [Convert]::FromBase64String($iconBase64)
    $iconStream = New-Object IO.MemoryStream(,$iconBytes)
    $iconImage  = [System.Drawing.Image]::FromStream($iconStream)
    $script:AppIcoBytes = [IcoBuilder]::BuildFromBase64($iconBase64)
}

#region -- LOGGING -

$script:LogDir  = [System.IO.Path]::Combine($env:TEMP, $script:AppName)
if (!([System.IO.Directory]::Exists($script:LogDir))) { [System.IO.Directory]::CreateDirectory($script:LogDir) | Out-Null }
$script:LogFile = [System.IO.Path]::Combine($script:LogDir, "$($script:AppName)_$(Get-Date -Format 'yyyyMMdd').log")
if ([System.IO.File]::Exists($script:LogFile)) {
    [System.IO.File]::AppendAllText($script:LogFile, "`r`n`r`n`r`n------------------------------`r`n`r`n`r`n")
}
$logFiles = [System.IO.Directory]::GetFiles($script:LogDir, "*.log")
if ($logFiles.Count -gt 10) {
    $sorted = [System.Array]::CreateInstance([System.IO.FileInfo], $logFiles.Count)
    for ($i = 0; $i -lt $logFiles.Count; $i++) { $sorted[$i] = New-Object System.IO.FileInfo($logFiles[$i]) }
    [System.Array]::Sort($sorted, [System.Comparison[System.IO.FileInfo]]{ param($a, $b) $b.LastWriteTimeUtc.CompareTo($a.LastWriteTimeUtc) })
    for ($i = 10; $i -lt $sorted.Count; $i++) { [System.IO.File]::Delete($sorted[$i].FullName) }
}
function Write-Log {
    param([string]$Message, [ValidateSet('Info','Warning','Error','Debug')][string]$Level = 'Info')
    if ([string]::IsNullOrEmpty($script:LogFile)) { return }
    $ts  = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $msg = "[$ts] [$Level] $Message"
    switch ($Level) {
        'Error'   { Write-Host $msg -ForegroundColor Red }
        'Warning' { Write-Host $msg -ForegroundColor Yellow }
        'Debug'   { Write-Host $msg -ForegroundColor Gray }
        default   { Write-Host $msg -ForegroundColor White }
    }
    try { [IO.File]::AppendAllText($script:LogFile, "$msg`r`n") } catch {}
}
Write-Log "=== $($script:AppName) v$($script:Version) started ==="
Write-Log "PowerShell version : $($PSVersionTable.PSVersion)"
Write-Log "CLR version : $([Environment]::Version)"
Write-Log "OS : $([Environment]::OSVersion.VersionString)"
Write-Log "Display scaling : $($script:DPI_Factor)"
if ($isAdmin) { Write-Log "Running with administrator privileges" }
else          { Write-Log "Running without administrator privileges"}

Update-LoadingPopup 20  "Loading..."

#region -- PS2.0 HELPERS -

# .NET 3.5 does not have [string]::IsNullOrWhiteSpace
function Test-StringEmpty {
    param([string]$Value)
    if ($null -eq $Value) { return $true }
    return ($Value.Trim().Length -eq 0)
}

# Check whether the icon source panel has no valid icon selected
function Test-IconSourceEmpty {
    if ($radioIcon_TargetDefault.Checked) {
        return $false
    }
    if ($radioIcon_Base64.Checked) {
        return (Test-StringEmpty $TextboxIcon_Base64.Text)
    }
    return (Test-StringEmpty (Get-CleanInput $iconPathTextbox.Text))
}

#region -- SCRIPT VARIABLES -

$script:HitTestPassThruControls = New-Object System.Collections.Generic.List[System.Windows.Forms.Control]
$script:HitTestNativeWindows    = New-Object System.Collections.ArrayList
$script:UserPinnedStartMenu     = $false
$script:GroupPadding            = 10

$script:FormBorderPenLight = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(200,200,200), 1)
$script:FormBorderPenDark  = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(60,60,60), 1)
$script:DropZonePen        = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(255, 200, 0), 2)
$script:GroupBoxBorderPen  = New-Object System.Drawing.Pen([System.Drawing.SystemColors]::ControlDark)

$script:CurrentIconIndex    = 0
$script:CurrentExeIconCount = 0
$script:SuppressPreviewUpdate   = $false

$script:AdsProbeCache = @{}
$script:CplItemCache  = @{}
$script:CpItems       = $null   # Control Panel picker : its files and their icons, read once

# Characters an AUMID may hold here : those of "Company.App.1", plus "_" and "!" of a Store
# app's ("Microsoft.WindowsCalculator_8wekyb3d8bbwe!App")
# The regexes are not compiled : on such short inputs that only adds about 20 ms at startup
$script:AumidCleanRegex = New-Object System.Text.RegularExpressions.Regex('[^a-zA-Z0-9.\-_!]')
$script:AumidLeadDotRegex = New-Object System.Text.RegularExpressions.Regex('^\.+')

# Targets that run something, whose taskbar buttons an AUMID can group
$script:AumidExtensions = @('.exe', '.bat', '.cmd', '.ps1', '.vbs', '.com', '.msi', '.wsf', '.scr')

$script:BuiltIconMenuPath = $null
$script:PinButtonBusy  = $false
$script:LastPinnedFile = ''            # pinned shortcut last written, and the target|location it was made for
$script:LastPinnedKey  = ''
$script:SavedFields    = ''            # what the fields said of the shortcut last read or written (Get-FieldsKey)
$script:ImportedAumid  = ''            # AUMID of the shortcut last read, kept whatever its characters
$script:LnkHintShown          = $null  # warning under Shortcut location set by Update-CreateButtonState
$script:AutoAumid             = $null  # AUMID filled in by a dropped app, cleared with it when the target changes
$script:AutoAumidTarget       = $null
$script:CplIconTarget         = $null  # .cpl target whose icon the icon source was set to

# Shortcut limits (MS-SHLLINK spec)
$script:MaxTargetPath        = 259      # MAX_PATH less its terminating null : a longer target fails to save
$script:MaxArgsCreateProcess = 32767
$script:MaxArgsCmdExe        = 8191

# Supported file extensions
$script:ImageExtensions      = @('.png', '.jpg', '.jpeg', '.bmp', '.gif', '.ico', '.tiff')
$script:ExeExtensions        = @('.exe', '.dll', '.ocx', '.cpl', '.scr')
$script:StandardIconExt      = @('.ico', '.exe', '.dll', '.ocx', '.cpl', '.scr')
$script:CurrentPreviewBitmap = $null
$script:ActiveDropZone       = $null
$script:SuppressAutoFill     = $false
$script:PreviousTargetText   = ""
$script:DeclinedSplitText    = $null
$script:SuppressTargetSplit  = $false
$script:ArgsFromAutoSplit    = $false
$script:ShellTargetRegexOpts = [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
$script:ShellTargetRegex     = New-Object System.Text.RegularExpressions.Regex('^(::\{|\{[0-9a-fA-F]{8}-|shell:::\{|shell:[a-zA-Z])', $script:ShellTargetRegexOpts)
$script:IsUrlTarget          = $false
$script:IsShellTarget        = $false
$script:UrlTargetRegex       = New-Object System.Text.RegularExpressions.Regex('^[a-zA-Z][a-zA-Z0-9+.\-]*://', $script:ShellTargetRegexOpts)
$script:ExtSplitRegex        = New-Object System.Text.RegularExpressions.Regex('(?i)\.(exe|bat|cmd|ps1|vbs|com|msi|wsf|scr|cpl)\b')
$script:ProbeExts = if (-not [string]::IsNullOrEmpty($env:PATHEXT)) {
    $env:PATHEXT.Split(';') | Where-Object { $_.Length -gt 0 }
} else {
    [string[]]@('.exe', '.bat', '.cmd', '.com')
}
$script:PathDirs = $null      # PATH folders, listed on first use (a network one can take seconds)

# Theme color
$script:IsDarkMode       = $false
$script:SystemDarkMode   = $false      # the system's theme as last read : only its change overrides the user's toggle
$script:AboutNormalColor = [System.Drawing.Color]::FromArgb(228, 228, 228)
$script:AboutHoverColor  = [System.Drawing.Color]::FromArgb(210, 210, 210)

[DarkMode]::Init()

#region -- HELPER FUNCTIONS -

Update-LoadingPopup 50 "Loading..."

# -- True when Windows shows applications in dark mode --
function Test-SystemDarkMode {
    return [Microsoft.Win32.Registry]::GetValue('HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize', 'AppsUseLightTheme', 1) -eq 0
}

# Type cache for resolved control types (avoids repeated reflection lookups)
$script:ControlTypeCache = @{}
# Enum type map with pre-resolved [type] objects (avoids hashtable recreation + [type] cast per call)
$script:EnumTypeMap = @{
    Dock          = [System.Windows.Forms.DockStyle]
    Orientation   = [System.Windows.Forms.Orientation]
    FlowDirection = [System.Windows.Forms.FlowDirection]
    BorderStyle   = [System.Windows.Forms.BorderStyle]
    SizeMode      = [System.Windows.Forms.PictureBoxSizeMode]
    TextAlign     = [System.Drawing.ContentAlignment]
    ScrollBars    = [System.Windows.Forms.ScrollBars]
    View          = [System.Windows.Forms.View]
    FlatStyle     = [System.Windows.Forms.FlatStyle]
    StartPosition = [System.Windows.Forms.FormStartPosition]
    AutoSizeMode  = [System.Windows.Forms.AutoSizeMode]
}
# Reusable ref for integer parsing (avoids allocating [ref] per call)
$script:IntParseBuffer = 0
# Function that quick-create majority of controls
function New-Control {
    param(
        [Parameter(Mandatory=$false)][AllowNull()]     $container,
        [Parameter(Mandatory=$true)][string]           $type,
        [Parameter(ValueFromRemainingArguments=$true)] $args
    )
    $text = $x = $y = $width = $height = $null
    $additionalProps = New-Object 'System.Collections.Generic.List[string]'(8)
    $deferredAutoSize = $null
    if ($args -and $args.Count -gt 0) {
        $i = 0
        if ($args[$i] -is [string] -and $args[$i] -notmatch '^\w+=') { $text = $args[$i]; $i++ }
        if (($args.Count - $i) -ge 4) {
            $nums = $args[$i..($i+3)]; $allInt = $true
            foreach ($n in $nums) { if ($n -isnot [int] -and -not ($n -is [string] -and $n -match '^\d+$')) { $allInt = $false; break } }
            if ($allInt) { $x=[int]$nums[0]; $y=[int]$nums[1]; $width=[int]$nums[2]; $height=[int]$nums[3]; $i+=4 }
        }
        while ($i -lt $args.Count) { $additionalProps.Add($args[$i]); $i++ }
    }
    # Resolve and cache control type (avoids repeated -as [type] reflection)
    if (-not $script:ControlTypeCache.ContainsKey($type)) {
        if ($type.Contains('.')) {
            $script:ControlTypeCache[$type] = [type]$type
        } else {
            $wfType = "System.Windows.Forms.$type" -as [type]
            $script:ControlTypeCache[$type] = if ($null -ne $wfType) { $wfType } else { [type]$type }
        }
    }
    $control = [System.Activator]::CreateInstance($script:ControlTypeCache[$type])
    if ($null -ne $text) { try { $control.Text = $text } catch {} }
    if ($null -ne $x) {
        try { $control.Location = New-Object System.Drawing.Point($x, $y) } catch {}
        try { $control.Size     = New-Object System.Drawing.Size($width, $height) } catch {}
    }
    # TextBox auto-behavior : border style, Ctrl+A, suppress Enter beep
    if ($control -is [System.Windows.Forms.TextBox]) {
        $control.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
        # Explicit height DPI scaling fix for single-line TextBoxes
        $isMultilineArgument = $additionalProps | Where-Object { $_ -match '^Multiline\s*=\s*(\$true|True)$' }
        if ($null -ne $height -and $height -gt 0 -and -not $isMultilineArgument) {
            $dpiAdjustedHeight = [int][Math]::Round($height / $script:DPI_Factor)
            if ($dpiAdjustedHeight % 2 -ne 0) { $dpiAdjustedHeight++ }
            $control.Size = New-Object System.Drawing.Size($width, $dpiAdjustedHeight)
        }
        # Disable AutoSize when an explicit height is provided and no AutoSize argument exists
        $hasExplicitHeight   = ($null -ne $height -and $height -gt 0) -or ($additionalProps | Where-Object { $_ -match '^AutoSize\s*=' })
        $hasAutoSizeArgument = $additionalProps | Where-Object { $_ -match '^AutoSize\s*=' }
        if ($hasExplicitHeight -and -not $hasAutoSizeArgument) { $deferredAutoSize = $false }
        $control.Add_KeyPress({ if ($_.KeyChar -eq [char]13) { $_.Handled = $true } })
        $control.Add_KeyDown({
            if     ($_.Control -and $_.KeyCode -eq [System.Windows.Forms.Keys]::A) {$this.SelectAll();$_.Handled=$true;$_.SuppressKeyPress=$true}
            elseif ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter)             {$_.Handled=$true;$_.SuppressKeyPress=$true}
        })
    }
    # ListView auto-behavior : Ctrl+A to select all items
    if ($control -is [System.Windows.Forms.ListView]) {
        $control.Add_KeyDown({
            if ($_.Control -and $_.KeyCode -eq [System.Windows.Forms.Keys]::A) {
                $this.BeginUpdate()
                foreach ($item in $this.Items) { $item.Selected = $true }
                $this.EndUpdate()
                $_.Handled          = $true
                $_.SuppressKeyPress = $true
            }
        })
    }
    foreach ($prop in $additionalProps) {
        $eqIdx = $prop.IndexOf('=')
        if ($eqIdx -lt 1) { continue }
        $pn = $prop.Substring(0, $eqIdx).Trim()
        $pv = $prop.Substring($eqIdx + 1).Trim()
        # Nested property access (e.g. HorizontalScroll.Enabled)
        if ($pn.Contains('.')) {
            $parts  = $pn.Split('.')
            $target = $control
            for ($p = 0; $p -lt $parts.Count - 1; $p++) { $target = $target.($parts[$p]) }
            $leafPn = $parts[-1]
            if     ($pv -eq '$true'  -or $pv -eq 'True')  { $target.$leafPn = $true }
            elseif ($pv -eq '$false' -or $pv -eq 'False') { $target.$leafPn = $false }
            elseif ([int]::TryParse($pv, [ref]$script:IntParseBuffer)) { $target.$leafPn = $script:IntParseBuffer }
            else   { $target.$leafPn = $pv }
            continue
        }
        # Enum properties (most frequent in hot loops : Dock, FlowDirection, FlatStyle, AutoSizeMode...)
        if ($script:EnumTypeMap.ContainsKey($pn)) {
            $control.$pn = [Enum]::Parse($script:EnumTypeMap[$pn], $pv)
            continue
        }
        switch ($pn) {
            "AutoSize" {
                if     ($pv -eq '$true'  -or $pv -eq 'True')  { $deferredAutoSize = $true }
                elseif ($pv -eq '$false' -or $pv -eq 'False') { $deferredAutoSize = $false }
            }
            "Font" {
                $fontParts = $pv -split ',\s*'
                $fontName  = $fontParts[0].Trim('"')
                $fontSize  = [float]$fontParts[1].Trim()
                $fontStyle = if ($fontParts.Count -gt 2) { [System.Drawing.FontStyle]($fontParts[2].Trim() -replace '\s','') }
                             else                        { [System.Drawing.FontStyle]::Regular }
                $control.Font = New-Object System.Drawing.Font($fontName, $fontSize, $fontStyle)
            }
            { $_ -eq 'Padding' -or $_ -eq 'Margin' } {
                $values      = $pv -split '\s+'
                $control.$pn = if ($values.Count -eq 1) { New-Object System.Windows.Forms.Padding([int]$values[0]) }
                               else { New-Object System.Windows.Forms.Padding([int]$values[0], [int]$values[1], [int]$values[2], [int]$values[3]) }
            }
            { $_ -eq 'ForeColor' -or $_ -eq 'BackColor' -or $_ -eq 'BorderColor' -or $_ -eq 'HoverColor' } {
                $colorValues = $pv -split '\s+'
                if    ($pv -match 'Color \[A=(\d+), R=(\d+), G=(\d+), B=(\d+)\]'){$parsedColor=[System.Drawing.Color]::FromArgb([int]$Matches[1], [int]$Matches[2], [int]$Matches[3], [int]$Matches[4])}
                elseif($pv -match 'Color \[(\w+)\]')                             {$parsedColor=[System.Drawing.Color]::FromName($Matches[1])}
                elseif($colorValues.Count -eq 1)                                 {$parsedColor=[System.Drawing.ColorTranslator]::FromHtml($colorValues[0])}
                else                                                             {$parsedColor=[System.Drawing.Color]::FromArgb([int]$colorValues[0], [int]$colorValues[1], [int]$colorValues[2])}
                switch($pn) {
                    "ForeColor"   { $control.ForeColor                         = $parsedColor }
                    "BackColor"   { $control.BackColor                         = $parsedColor }
                    "BorderColor" { $control.FlatAppearance.BorderColor        = $parsedColor }
                    "HoverColor"  { $control.FlatAppearance.MouseOverBackColor = $parsedColor }
                }
            }
            "Anchor" {
                $combined = [System.Windows.Forms.AnchorStyles]::None
                foreach ($anchorValue in ($pv -split ',\s*')) { $combined = $combined -bor [System.Windows.Forms.AnchorStyles]::$anchorValue }
                $control.Anchor = $combined
            }
            default {
                if     ($pv -eq '$true'  -or $pv -eq 'True')  { $control.$pn = $true }
                elseif ($pv -eq '$false' -or $pv -eq 'False') { $control.$pn = $false }
                elseif ($pv.Length -gt 0 -and $pv[0] -eq '$') { $control.$pn = Invoke-Expression $pv }
                elseif ($pv -match '^New-Object|^\@\{|^\[.*\]::') { $control.$pn = Invoke-Expression $pv }
                elseif ([int]::TryParse($pv, [ref]$script:IntParseBuffer)) { $control.$pn = $script:IntParseBuffer }
                else   { $control.$pn = $pv }
            }
        }
    }
    if ($null -ne $container) {
        if     ($container -is [System.Windows.Forms.ToolStrip] -or $container -is [System.Windows.Forms.StatusStrip] -or
                $container -is [System.Windows.Forms.ContextMenuStrip]) { [void]$container.Items.Add($control) }
        elseif ($container -is [System.Windows.Forms.SplitContainer])   { [void]$container.Panel1.Controls.Add($control) }
        else   { [void]$container.Controls.Add($control) }
    }
    # Apply AutoSize after control is added to its container
    if ($null -ne $deferredAutoSize) { $control.AutoSize = $deferredAutoSize }
    return $control
}
Set-Alias -Name gen -Value New-Control

# -- Scale the controls of a window : places and sizes by SizeRatio, fonts by FontRatio --
function Resize-ControlTree {
    param([System.Windows.Forms.Control]$Root, [float]$SizeRatio, [float]$FontRatio)
    $controls = New-Object System.Collections.ArrayList
    $stack = New-Object System.Collections.Stack
    $stack.Push($Root)
    while ($stack.Count -gt 0) {
        foreach ($child in $stack.Pop().Controls) { $stack.Push($child); [void]$controls.Add($child) }
    }
    if ([Math]::Abs($FontRatio - 1) -ge 0.001) {
        # All the fonts are read first : a control may take that of its parent
        $textControls = @($controls | Where-Object {
            $_ -is [System.Windows.Forms.Label] -or $_ -is [System.Windows.Forms.ButtonBase] -or $_ -is [System.Windows.Forms.TextBox] -or
            $_ -is [System.Windows.Forms.ListView] -or $_ -is [System.Windows.Forms.GroupBox] })
        $fonts = @($textControls | ForEach-Object { $_.Font })
        $scaledFonts = @{}
        for ($i = 0; $i -lt $textControls.Count; $i++) {
            $font = $fonts[$i]
            $key  = '{0}|{1}|{2}' -f $font.FontFamily.Name, $font.Size, [int]$font.Style
            if (-not $scaledFonts.ContainsKey($key)) { $scaledFonts[$key] = New-Object System.Drawing.Font($font.FontFamily, [float]($font.Size * $FontRatio), $font.Style) }
            $textControls[$i].Font = $scaledFonts[$key]
        }
    }
    if ([Math]::Abs($SizeRatio - 1) -lt 0.001) { return }
    foreach ($control in $controls) {
        if ($control.Dock -eq [System.Windows.Forms.DockStyle]::None) {
            if (-not $control.AutoSize) { $control.Size = New-Object System.Drawing.Size([int]($control.Width * $SizeRatio), [int]($control.Height * $SizeRatio)) }
            $control.Location = New-Object System.Drawing.Point([int]($control.Location.X * $SizeRatio), [int]($control.Location.Y * $SizeRatio))
        }
        $limit = $control.MaximumSize
        if ($limit.Width -gt 0 -or $limit.Height -gt 0) { $control.MaximumSize = New-Object System.Drawing.Size([int]($limit.Width * $SizeRatio), [int]($limit.Height * $SizeRatio)) }
    }
}

# -- Show a dialog laid out for 96 dpi --
# Under the PowerShell host, WinForms keeps the DPI of the startup for every window, one opened after a
# change of scale included : the sizes are scaled by hand, by the scale of the display, and the fonts by
# its change since the startup. Both follow the display while the dialog is open. Layout, a script
# block, then places what depends on the size of the window.
$script:OpenDialog = $null
function Show-ScaledDialog {
    param($Dialog, [scriptblock]$Layout)
    $script:OpenDialog = @{ Form = $Dialog; Scale = 1.0; Layout = $Layout }
    Resize-OpenDialog $script:DPI_Factor ($script:DPI_Factor / $script:StartupDpiFactor)
    $Dialog.add_DpiScaleChanged({
        param($newScale)
        $ratio = [float]$newScale / $script:OpenDialog.Scale
        Resize-OpenDialog $ratio $ratio
    })
    $Dialog.Add_Load({ [DarkMode]::ApplyWindowFrame($this.Handle, $script:IsDarkMode) })
    try { [void]$Dialog.ShowDialog($form) }
    finally {
        $script:OpenDialog = $null
        $Dialog.Dispose()
    }
}
function Resize-OpenDialog {
    param([float]$SizeRatio, [float]$FontRatio)
    $dialog = $script:OpenDialog.Form
    $script:OpenDialog.Scale = [float]($script:OpenDialog.Scale * $SizeRatio)
    $dialog.SuspendLayout()
    try {
        Resize-ControlTree $dialog $SizeRatio $FontRatio
        $dialog.ClientSize = New-Object System.Drawing.Size([int]($dialog.ClientSize.Width * $SizeRatio), [int]($dialog.ClientSize.Height * $SizeRatio))
        if ($null -ne $script:OpenDialog.Layout) { & $script:OpenDialog.Layout }
    }
    finally { $dialog.ResumeLayout($true) }
    $dialog.Invalidate($true)
}

# -- Draw images at the best quality --
function Set-HighQuality {
    param([System.Drawing.Graphics]$Graphics)
    $Graphics.InterpolationMode  = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $Graphics.SmoothingMode      = [System.Drawing.Drawing2D.SmoothingMode]::HighQuality
    $Graphics.PixelOffsetMode    = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $Graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality
}
# Draws the image in the Tag of a control over all of it
$script:ImagePaintHandler = {
    param($s, $e)
    Set-HighQuality $e.Graphics
    $e.Graphics.DrawImage($s.Tag, 0, 0, $s.Width, $s.Height)
}

$script:GroupBoxPaintHandler = {
    param($s, $e)
    $g   = $e.Graphics
    $box = $s
    $bgBrush = New-Object System.Drawing.SolidBrush($box.BackColor)
    $g.FillRectangle($bgBrush, 0, 0, $box.Width, $box.Height)
    $bgBrush.Dispose()
    $textSize = $g.MeasureString($box.Text, $box.Font)
    $textLeft = 8
    $halfText = [int]($textSize.Height / 2)
    $textBrush = New-Object System.Drawing.SolidBrush($box.ForeColor)
    $g.DrawString($box.Text, $box.Font, $textBrush, $textLeft, 0)
    $textBrush.Dispose()
    $pen  = $script:GroupBoxBorderPen
    $rect = New-Object System.Drawing.Rectangle(0, $halfText, ($box.Width - 1), ($box.Height - $halfText - 1))
    $g.DrawLine($pen, $rect.X, $rect.Y, ($textLeft - 2), $rect.Y)
    $g.DrawLine($pen, ($textLeft + [int]$textSize.Width + 1), $rect.Y, $rect.Right, $rect.Y)
    $g.DrawLine($pen, $rect.X,     $rect.Y,      $rect.X,     $rect.Bottom)
    $g.DrawLine($pen, $rect.X,     $rect.Bottom,  $rect.Right, $rect.Bottom)
    $g.DrawLine($pen, $rect.Right, $rect.Y,       $rect.Right, $rect.Bottom)
}

# Parse a registry DefaultIcon value "path,index" into separate path and index
function Split-IconReference {
    param([string]$RawValue)
    $expanded = [System.Environment]::ExpandEnvironmentVariables($RawValue.Trim().Trim('"', "'"))
    $iconIndex = 0
    $lastComma = $expanded.LastIndexOf(',')
    if ($lastComma -gt 0 -and [int]::TryParse($expanded.Substring($lastComma + 1).Trim(), [ref]$iconIndex)) {
        $iconPath = $expanded.Substring(0, $lastComma).Trim().Trim('"', "'")
    }
    else {
        $iconPath  = $expanded
        $iconIndex = 0
    }
    return @{ Path = $iconPath; Index = $iconIndex }
}

# -- Show that the window is at work --
function Set-BusyCursor {
    param([bool]$IsBusy)
    $form.UseWaitCursor = $IsBusy
    $form.Cursor = if ($IsBusy) { [System.Windows.Forms.Cursors]::WaitCursor } else { [System.Windows.Forms.Cursors]::Default }
    if ($IsBusy) { [System.Windows.Forms.Application]::DoEvents() }
}

# -- A colour of the current theme, from its red, green and blue in dark mode, then in light mode --
function Get-ModeColor {
    param([int[]]$Dark, [int[]]$Light)
    $rgb = if ($script:IsDarkMode) { $Dark } else { $Light }
    return [System.Drawing.Color]::FromArgb($rgb[0], $rgb[1], $rgb[2])
}

# -- Set the target as it is, without looking for arguments in it --
function Set-TargetText {
    param([string]$Text)
    $script:SuppressTargetSplit = $true
    try { $textTarget.Text = $Text } finally { $script:SuppressTargetSplit = $false }
}

# Process a shell item drop (UWP apps, virtual shell objects) based on target zone
function Invoke-ShellItemDrop {
    param([System.Windows.Forms.IDataObject]$DataObject, [string]$Zone)
    Set-BusyCursor $true
    try {
        $stream = $DataObject.GetData("Shell IDList Array")
        if ($null -eq $stream) { return }
        $cidaBytes   = $stream.ToArray()
        $shellPath   = [ShellDropHelper]::ResolvePath($cidaBytes)
        $displayName = [ShellDropHelper]::ResolveDisplayName($cidaBytes)
        if (Test-StringEmpty $shellPath) {
            Write-Log "Shell item drop : the item has no path" -Level Warning
            return
        }
        Write-Log "Shell item drop : '$shellPath' ($displayName) on zone '$Zone'"
        switch ($Zone) {
            'icon' {
                $script:SuppressPreviewUpdate = $true
                try { [void](Set-BitmapIconSource ([ShellDropHelper]::ExtractIconFromCida($cidaBytes)) $displayName) }
                finally {
                    $script:SuppressPreviewUpdate = $false
                    Update-IconPreview
                }
            }
            'target' {
                Set-TargetText $shellPath
                # The app's AUMID, when the box can hold it as it is : a generated one such as
                # "{GUID}\App.exe" is left out, Windows gives the shortcut that one by itself
                $appsPrefix = "shell:AppsFolder\"
                $appAumid = if ($shellPath.StartsWith($appsPrefix, [StringComparison]::OrdinalIgnoreCase)) { $shellPath.Substring($appsPrefix.Length) } else { '' }
                if ($appAumid.Length -gt 0 -and $appAumid.Length -le 128 -and -not $script:AumidCleanRegex.IsMatch($appAumid)) {
                    $textAumid.Text = $appAumid
                    $script:AutoAumid = $appAumid
                    $script:AutoAumidTarget = $shellPath
                }
                if (-not (Test-StringEmpty $displayName)) { $textDescription.Text = $displayName }
                if (Test-IconSourceEmpty) { $radioIcon_TargetDefault.Checked = $true }
            }
            'lnk' {
                if (Test-StringEmpty $textLnkPath.Text) {
                    $script:SuppressAutoFill = -not (Test-StringEmpty $textTarget.Text)
                    try { $textLnkPath.Text = [IO.Path]::Combine([Environment]::GetFolderPath("Desktop"), (Get-SafeFileName $displayName) + $(if ($script:IsUrlTarget) { '.url' } else { '.lnk' })) }
                    finally { $script:SuppressAutoFill = $false }
                }
                if (Test-IconSourceEmpty) { $radioIcon_TargetDefault.Checked = $true }
            }
        }
    }
    catch { Write-Log "Shell item drop error : $($_.Exception.Message)" -Level Error }
    finally { Set-BusyCursor $false }
}

# -- Make a control transparent to hit-testing (clicks pass through to parent) --
function Enable-HitTestPassThrough {
    param([System.Windows.Forms.Control]$Control)
    $script:HitTestPassThruControls.Add($Control)
}

function Set-ControlRedraw {
    param([System.Windows.Forms.Control]$Control, [bool]$Enable)
    [NativeMethods]::SendMessage($Control.Handle, 0x000B, [int]$Enable, 0) | Out-Null
    if ($Enable) { $Control.Invalidate($true); $Control.Update() }
}

# Debounce timer for Update-CreateButtonState (avoids File.Exists on every keystroke)
$script:CreateBtnDebounceTimer = New-Object System.Windows.Forms.Timer
$script:CreateBtnDebounceTimer.Interval = 300
$script:CreateBtnDebounceTimer.Add_Tick({
    $this.Stop()
    Update-CreateButtonState
})

# Debounce timer for Base64 icon preview (avoids decoding on every keystroke)
$script:Base64DebounceTimer = New-Object System.Windows.Forms.Timer
$script:Base64DebounceTimer.Interval = 300
$script:Base64DebounceTimer.Add_Tick({
    $this.Stop()
    if ($script:SuppressPreviewUpdate) { return }
    Update-IconPreview
    Update-NtfsWarning
})

# Debounce timer for the target icon preview while the user types a target
$script:TargetPreviewDebounceTimer = New-Object System.Windows.Forms.Timer
$script:TargetPreviewDebounceTimer.Interval = 300
$script:TargetPreviewDebounceTimer.Add_Tick({
    $this.Stop()
    Update-AdminBox
    if ($script:SuppressPreviewUpdate) { return }
    # A .cpl typed or pasted brings its icon, as a dropped one does
    $typedTarget = Get-CleanInput $textTarget.Text
    if ($typedTarget -ne $script:CplIconTarget -and $typedTarget.EndsWith('.cpl', [StringComparison]::OrdinalIgnoreCase) -and
        -not $script:IsShellTarget -and -not $script:IsUrlTarget -and [IO.File]::Exists((Get-CplFullPath $typedTarget))) {
        Set-CplIconSource $typedTarget
        return
    }
    if ($radioIcon_TargetDefault.Checked) { Update-IconPreview }
})
$script:CreateBtnFlashTimer = $null
function Reset-CreateButtonFlash {
    if ($null -ne $script:CreateBtnFlashTimer) {
        $script:CreateBtnFlashTimer.Stop()
        $script:CreateBtnFlashTimer.Dispose()
        $script:CreateBtnFlashTimer = $null
        $btnCreate.Text = "Create Shortcut"
    }
}
function Invoke-CreateButtonFlash {
    param([string]$Text)
    Reset-CreateButtonFlash
    $btnCreate.Text = $Text
    $script:CreateBtnFlashTimer = New-Object System.Windows.Forms.Timer
    $script:CreateBtnFlashTimer.Interval = 2500
    $script:CreateBtnFlashTimer.Add_Tick({
        $this.Stop()
        $this.Dispose()
        $script:CreateBtnFlashTimer = $null
        $btnCreate.Text = "Create Shortcut"
    })
    $script:CreateBtnFlashTimer.Start()
}
function Request-CreateButtonUpdate {
    Reset-CreateButtonFlash
    $script:CreateBtnDebounceTimer.Stop()
    $script:CreateBtnDebounceTimer.Start()
}

# -- Trim whitespace and surrounding quotes from a string --
function Get-CleanInput {
    param([string]$Text)
    if (Test-StringEmpty $Text) { return "" }
    return $Text.Trim().Trim('"').Trim("'").Trim()
}

# -- The AUMID and the description to write : none from a field the target leaves disabled
#    (a document has no AUMID, a .url neither, nor a description) --
function Get-ActiveAumid {
    if (-not $textAumid.Enabled) { return '' }
    return Get-CleanInput $textAumid.Text
}
function Get-ActiveDescription {
    if (-not $textDescription.Enabled) { return '' }
    return $textDescription.Text.Trim()
}

# -- A name usable as a file name, never empty : the characters a file name cannot hold are
#    removed, as Explorer does ("Local Disk (C:)" gives "Local Disk (C)") --
function Get-SafeFileName {
    param([string]$Name)
    $clean = [regex]::Replace([regex]::Replace([string]$Name, '[\x00-\x1F<>:"/\\|?*]', ''), '\s{2,}', ' ').Trim()
    # At most 100 characters : a pinned shortcut's path plus its icon stream name must fit in 259
    if ($clean.Length -gt 100) { $clean = $clean.Substring(0, 100) }
    $clean = $clean.TrimEnd('.', ' ')
    if (Test-StringEmpty $clean) { return 'Shortcut' }
    return $clean
}

# -- Name (without extension) of a shortcut to the target, as Explorer would name it --
# A URL : its host. A shell item : the name the shell shows ("Calculator" for an
# AppsFolder app). A folder : its whole name, a drive the shell's name ("Local Disk (C)").
# A file : its name without extension.
function Get-TargetShortcutName {
    param([string]$TargetPath, [string]$Description)
    $name = ''
    try {
        if ($script:UrlTargetRegex.IsMatch($TargetPath)) {
            $name = ([Uri]$TargetPath).Host -replace '^www\.', ''
        }
        elseif ($script:ShellTargetRegex.IsMatch($TargetPath)) {
            $name = [ShortcutHelper]::GetShellDisplayName($TargetPath)
            if (Test-StringEmpty $name) { $name = $Description }
        }
        elseif ([IO.Directory]::Exists($TargetPath)) {
            $name = [IO.Path]::GetFileName($TargetPath.TrimEnd('\', '/'))
            if (Test-StringEmpty $name) { $name = [ShortcutHelper]::GetShellDisplayName($TargetPath) }
        }
        elseif ($TargetPath.EndsWith('.cpl', [StringComparison]::OrdinalIgnoreCase) -and [IO.File]::Exists((Get-CplFullPath $TargetPath))) {
            # A .cpl is pinned under its Control Panel name ("Mouse" for main.cpl)
            $cplItem = Resolve-CplControlPanelItem $TargetPath
            $name = if ($null -ne $cplItem) { $cplItem.Name } else { [IO.Path]::GetFileNameWithoutExtension($TargetPath) }
        }
        else {
            $name = [IO.Path]::GetFileNameWithoutExtension($TargetPath)
        }
    } catch {}
    return Get-SafeFileName $name
}

# -- Name (without extension) of the pinned shortcut : the shortcut location's, else the target's --
function Get-PinShortcutName {
    param([string]$LnkPath, [string]$TargetPath, [string]$Description)
    if (-not (Test-StringEmpty $LnkPath)) {
        try { return Get-SafeFileName ([IO.Path]::GetFileNameWithoutExtension($LnkPath)) } catch {}
    }
    return Get-TargetShortcutName $TargetPath $Description
}

# Check if path is on a volume that holds alternate data streams : NTFS, or ReFS (Dev Drive)
function Test-NtfsVolume {
    param([string]$Path)
    try {
        $root = [System.IO.Path]::GetPathRoot($Path)
        if (Test-StringEmpty $root) { return $true }
        # UNC paths : assume ADS-capable (most SMB shares are NTFS-backed)
        if ($root.StartsWith('\\')) { return $true }
        $drive = New-Object System.IO.DriveInfo($root)
        if (-not $drive.IsReady) { return $true }
        if ($drive.DriveFormat -ne 'NTFS' -and $drive.DriveFormat -ne 'ReFS') { return $false }
        # Find the deepest existing directory in the path
        $testDir = [System.IO.Path]::GetDirectoryName($Path)
        while (-not (Test-StringEmpty $testDir) -and -not [System.IO.Directory]::Exists($testDir)) {
            $testDir = [System.IO.Path]::GetDirectoryName($testDir)
        }
        if (Test-StringEmpty $testDir) { return $true }
        # Root-level directory : not probed, a drive's root is often not writable
        if ($testDir.TrimEnd('\') -eq $root.TrimEnd('\')) { return $true }
        # Check cache (avoids re-probing while user types)
        $cacheKey = $testDir.ToLower().TrimEnd('\')
        if ($script:AdsProbeCache.ContainsKey($cacheKey)) { return $script:AdsProbeCache[$cacheKey] }
        # Probe actual ADS support (handles CrossDevice, OneDrive, cloud filter drivers...)
        $probeFile = [IO.Path]::Combine($testDir, ".ads_probe_" + [Guid]::NewGuid().ToString('N').Substring(0,8))
        try {
            [IO.File]::WriteAllBytes($probeFile, [byte[]]@(0))
            [AdsHelper]::WriteStream($probeFile, "probe", [byte[]]@(0))
            $supported = ([AdsHelper]::GetStreamLength($probeFile, "probe") -gt 0)
            $script:AdsProbeCache[$cacheKey] = $supported
            Write-Log "ADS probe '$testDir' : $(if ($supported) {'supported'} else {'NOT supported'})" -Level Debug
            return $supported
        }
        catch {
            Write-Log "ADS probe failed '$testDir' : $($_.Exception.Message)" -Level Debug
            $script:AdsProbeCache[$cacheKey] = $false
            return $false
        }
        finally {
            try { if ([IO.File]::Exists($probeFile)) { [IO.File]::Delete($probeFile) } } catch {}
        }
    }
    catch { return $true }
}

# -- Say when the destination cannot hold an embedded icon --
function Update-NtfsWarning {
    $warning = 'Destination has no NTFS streams - ADS icon embedding will fail.'
    $lnkPath = Get-CleanInput $textLnkPath.Text
    $embeds  = ($radioIcon_Base64.Checked -or ($radioIcon_AnyFile.Checked -and $radioEmbedIcon.Checked)) -and -not (Test-IconSourceEmpty)
    if ($embeds -and $lnkPath -ne '' -and -not (Test-NtfsVolume $lnkPath)) {
        $labelLnkInfo.Text = $warning
        $labelLnkInfo.ForeColor = [System.Drawing.Color]::Red
    }
    elseif ($labelLnkInfo.Text -eq $warning) { $labelLnkInfo.Text = '' }
}

# -- A copy of an image that no file or stream holds any more, in 32 bits with transparency --
function Copy-Bitmap {
    param([System.Drawing.Image]$Image)
    return New-Object System.Drawing.Bitmap($Image, $Image.Width, $Image.Height)
}

# -- The largest image of an ICO, or $null --
# A PNG entry is read by itself : .NET Framework 2.0 to 3.5 cannot make an image of it
function Get-IcoBitmap {
    param([byte[]]$Bytes)
    $bestSize = 0; $bestOffset = 0; $bestLength = 0
    if ($Bytes.Length -lt 22) { return $null }
    for ($entry = 6; $entry -lt 6 + 16 * [BitConverter]::ToUInt16($Bytes, 4) -and $entry + 16 -le $Bytes.Length; $entry += 16) {
        # A size of 0 means 256
        $size   = [Math]::Max($(if ($Bytes[$entry]) { [int]$Bytes[$entry] } else { 256 }), $(if ($Bytes[$entry + 1]) { [int]$Bytes[$entry + 1] } else { 256 }))
        $length = [BitConverter]::ToUInt32($Bytes, $entry + 8)
        $offset = [BitConverter]::ToUInt32($Bytes, $entry + 12)
        if ($size -gt $bestSize -and $length -gt 4 -and $offset + $length -le $Bytes.Length) { $bestSize = $size; $bestOffset = [int]$offset; $bestLength = [int]$length }
    }
    if ($bestSize -eq 0) { return $null }
    $stream = $null; $source = $null
    try {
        if ($Bytes[$bestOffset] -eq 0x89 -and $Bytes[$bestOffset + 1] -eq 0x50) {
            $stream = New-Object System.IO.MemoryStream($Bytes, $bestOffset, $bestLength)
            $source = New-Object System.Drawing.Bitmap($stream)
        }
        else {
            $stream = New-Object System.IO.MemoryStream(,$Bytes)
            $ico    = New-Object System.Drawing.Icon($stream, $bestSize, $bestSize)
            $source = $ico.ToBitmap()
            $ico.Dispose()
        }
        return Copy-Bitmap $source
    }
    finally {
        if ($null -ne $source) { $source.Dispose() }
        if ($null -ne $stream) { $stream.Dispose() }
    }
}

# -- The image in the bytes of an image file, an ICO included; $null for anything else --
function Get-ImageBitmap {
    param([byte[]]$Bytes)
    $stream = $null; $source = $null
    try {
        if ($Bytes.Length -ge 4 -and $Bytes[0] -eq 0 -and $Bytes[1] -eq 0 -and $Bytes[2] -eq 1 -and $Bytes[3] -eq 0) { return Get-IcoBitmap $Bytes }
        $stream = New-Object System.IO.MemoryStream(,$Bytes)
        $source = New-Object System.Drawing.Bitmap($stream)
        return Copy-Bitmap $source
    }
    catch {
        Write-Log "No image could be read : $($_.Exception.Message)" -Level Debug
        return $null
    }
    finally {
        if ($null -ne $source) { $source.Dispose() }
        if ($null -ne $stream) { $stream.Dispose() }
    }
}

# -- The bytes of the image in the Base64 box ("data:image/png;base64," may come before it), or $null --
function Get-Base64Bytes {
    try { return ,[System.Convert]::FromBase64String(((Get-CleanInput $TextboxIcon_Base64.Text) -replace '^data:[^,]*,', '')) }
    catch { return $null }
}

# -- Load icon preview from file (image or executable) --
function Get-PreviewFromFile {
    param([string]$FilePath)
    try {
        if (-not [System.IO.File]::Exists($FilePath)) { return $null }
        $ext = [System.IO.Path]::GetExtension($FilePath).ToLower()
        if ($script:ImageExtensions -contains $ext) { return Get-ImageBitmap ([System.IO.File]::ReadAllBytes($FilePath)) }
        if ($script:ExeExtensions -notcontains $ext) { return $null }
        # The largest size the icon was drawn at (a negative index is a resource ID). When the
        # resources of the file give none but the icon extracts, 48 px : the size the embedded icon
        # gets then, as PrivateExtractIcons scales to any size asked.
        $idx = $script:CurrentIconIndex
        if ([IcoBuilder]::CanExtractIcon($FilePath, $idx)) {
            $bitmap = [IcoBuilder]::ExtractBitmapAtSize($FilePath, $idx, [IcoBuilder]::GetMaxNativeSize($FilePath, $idx))
            Write-Log "IcoBuilder diagnostic : $([IcoBuilder]::LastDiagnostic)" -Level Debug
            if ($null -ne $bitmap) { return $bitmap }
        }
        # Else the shell's icon (handles .cpl and similar)
        return [IconResolver]::ExtractShellIcon($FilePath)
    }
    catch {
        Write-Log "Get-PreviewFromFile failed for '$FilePath' : $($_.Exception.Message)" -Level Debug
        return $null
    }
}

# -- Build ICO bytes from the currently selected icon source --
# An ICO (a .ico file, or Base64 of one, as an imported shortcut's icon) is kept as it is,
# with every size it was drawn at; other images are rebuilt at the standard sizes. The bytes
# are returned as one array (",") : PowerShell would otherwise send them one by one.
function Get-IcoBytesFromCurrentSource {
    try {
        $bytes = $null
        if ($radioIcon_Base64.Checked) { $bytes = Get-Base64Bytes }
        else {
            $filePath = Get-CleanInput $iconPathTextbox.Text
            if (-not [System.IO.File]::Exists($filePath)) { return $null }
            $ext = [System.IO.Path]::GetExtension($filePath).ToLower()
            if ($script:ExeExtensions -contains $ext) {
                $result = [IcoBuilder]::BuildFromExecutable($filePath, $script:CurrentIconIndex)
                Write-Log "IcoBuilder diagnostic : $([IcoBuilder]::LastDiagnostic)" -Level Debug
                if ($null -eq $result) { return $null }
                return ,$result
            }
            if ($script:ImageExtensions -contains $ext) { $bytes = [System.IO.File]::ReadAllBytes($filePath) }
        }
        if ($null -eq $bytes) { return $null }
        if ([IcoBuilder]::IsValidIco($bytes)) { return ,$bytes }
        $bitmap = Get-ImageBitmap $bytes
        if ($null -eq $bitmap) { return $null }
        try { return ,([IcoBuilder]::BuildFromBitmap($bitmap)) } finally { $bitmap.Dispose() }
    }
    catch {
        Write-Log "Get-IcoBytesFromCurrentSource failed : $($_.Exception.Message)" -Level Debug
        return $null
    }
}

# -- Take an icon that no file holds (a stream, an item of the shell) as the icon source, in Base64 --
function Set-Base64IconSource {
    param([byte[]]$IcoBytes)
    $radioIcon_Base64.Checked = $true
    $TextboxIcon_Base64.Text  = [System.Convert]::ToBase64String($IcoBytes)
}
function Set-BitmapIconSource {
    param([System.Drawing.Bitmap]$Bitmap, [string]$Source)
    if ($null -eq $Bitmap) {
        Write-Log "No icon could be taken from $Source" -Level Warning
        return $false
    }
    Write-Log "Icon taken from $Source : $($Bitmap.Width)x$($Bitmap.Height)"
    try { Set-Base64IconSource ([IcoBuilder]::BuildFromBitmap($Bitmap)) } finally { $Bitmap.Dispose() }
    return $true
}
# Takes the icon the registry gives a class of the shell ({CLSID}); $false when it gives none
function Set-ClassIconSource {
    param([string]$Clsid, [string]$Source)
    $reference = [IconResolver]::GetClassIcon("CLSID\$Clsid")
    if (Test-StringEmpty $reference) { return $false }
    $icon = Split-IconReference $reference
    Write-Log "  [$Source] $Clsid -> $($icon.Path) index $($icon.Index)" -Level Debug
    return Set-ResolvedIconSource $icon.Path $icon.Index $Source
}

# -- A folder of its own for the shortcuts being made --
function New-StagingDirectory {
    $path = [IO.Path]::Combine([IO.Path]::GetTempPath(), 'shortcuterie-' + [Guid]::NewGuid().ToString('N'))
    return [IO.Directory]::CreateDirectory($path).FullName
}
function Remove-StagingDirectory {
    param([string]$Path)
    if ([IO.Path]::GetFileName($Path) -notmatch '^shortcuterie-[0-9a-f]{32}$') { return }
    try { [IO.Directory]::Delete($Path, $true) }
    catch { Write-Log "Staging folder kept : $($_.Exception.Message)" -Level Warning }
}

# -- The icon the fields give the shortcut --
# Mode : 'default' (its target's), 'embed' (IcoBytes, an ICO) or 'standard' (File and Index)
function Get-SelectedIcon {
    param([bool]$AlwaysEmbed)
    if ($radioIcon_TargetDefault.Checked -or (Test-IconSourceEmpty)) { return @{ Mode = 'default' } }
    if ($AlwaysEmbed -or $radioIcon_Base64.Checked -or $radioEmbedIcon.Checked) {
        $icoBytes = Get-IcoBytesFromCurrentSource
        if ($null -eq $icoBytes -or $icoBytes.Length -eq 0) { throw 'The icon could not be built from the icon source.' }
        return @{ Mode = 'embed'; IcoBytes = $icoBytes }
    }
    $iconFile = Get-CleanInput $iconPathTextbox.Text
    if (-not [IO.File]::Exists($iconFile)) { throw "The icon file does not exist : $iconFile" }
    return @{ Mode = 'standard'; File = $iconFile; Index = $script:CurrentIconIndex }
}

# -- Make the shortcut (.lnk or .url) the fields describe, for a file of that name --
# Returns its icon, which Write-ShortcutFile embeds when it has to be. ForPin : an address gives a
# shortcut that opens it, as the taskbar pins no .url.
function New-ShortcutFromFields {
    param([string]$OutputPath, [string]$Name, [switch]$ForPin)
    $target = Get-CleanInput $textTarget.Text
    $icon   = Get-SelectedIcon ($ForPin -and $script:IsUrlTarget)
    if ($script:IsUrlTarget -and -not $ForPin) {
        [ShortcutHelper]::CreateUrlShortcut($OutputPath, $target, $icon.File, [int]$icon.Index)
        return $icon
    }
    $data = New-Object ShortcutData
    $data.Description = Get-ActiveDescription
    $data.AppId       = Get-ActiveAumid
    $data.RunAsAdministrator = $chkAdmin.Checked
    if ($icon.Mode -eq 'standard') { $data.IconPath = $icon.File; $data.IconIndex = $icon.Index }
    $arguments = $textArgs.Text.Trim()
    $cplItem   = $null
    if ($script:IsUrlTarget) {
        # In quotes : Explorer cuts an address at a comma or an equals sign
        $data.TargetPath = [IO.Path]::Combine($env:SystemRoot, 'explorer.exe')
        $data.Arguments  = "`"$target`""
        if ($icon.Mode -eq 'default') {
            $iconIndex = 0
            try { $data.IconPath = [ShortcutHelper]::GetUrlIcon($target, [ref]$iconIndex); $data.IconIndex = $iconIndex } catch {}
        }
    }
    elseif ($script:IsShellTarget) { $data.ShellPath = $target }
    else {
        # A .cpl is made a shortcut to its Control Panel item, unless it is started with arguments, or
        # as administrator, which Windows does for the file only
        if ($target.EndsWith('.cpl', [StringComparison]::OrdinalIgnoreCase) -and $arguments.Length -eq 0) { $cplItem = Resolve-CplControlPanelItem $target }
        if ($null -ne $cplItem -and (Test-StringEmpty $data.Description)) { $data.Description = $cplItem.Name }
        if ($null -ne $cplItem -and -not $data.RunAsAdministrator) {
            $data.ShellPath = $cplItem.Path
            if (Test-StringEmpty $data.AppId) { $data.AppId = $cplItem.Path }
        }
        else {
            $data.TargetPath = $target
            $data.Arguments  = $arguments
            $data.WorkingDirectory = Get-CleanInput $textWorkDir.Text
            if ((Test-StringEmpty $data.WorkingDirectory) -and [IO.File]::Exists($target)) { $data.WorkingDirectory = [IO.Path]::GetDirectoryName($target) }
        }
    }
    if (Test-StringEmpty $data.Description) { $data.Description = $Name }
    [ShortcutHelper]::Create($OutputPath, $data)
    return $icon
}

# -- Put a shortcut made elsewhere in its place, its icon (IcoBytes, or $null) embedded --
# An existing file is changed in place : it keeps its position on the desktop, its pin and its other
# streams. Returns what Undo-ShortcutWrite and Remove-OldIconStream need, and whether it Changed.
function Write-ShortcutFile {
    param([string]$SourcePath, [byte[]]$IcoBytes, [string]$Path)
    $write = @{ Path = $Path; Existed = [IO.File]::Exists($Path); Changed = $false; Content = $null; WriteTime = $null; Attributes = $null; OldStream = $null; NewStream = $null }
    $streamName = $null
    $ownIcon    = ''
    if ($null -ne $IcoBytes) {
        $streamName = [AdsHelper]::IconStreamName($IcoBytes)
        $ownIcon    = "${Path}:$streamName"
    }
    if ($Path.EndsWith('.lnk', [StringComparison]::OrdinalIgnoreCase)) { [ShortcutHelper]::SetPlace($SourcePath, $Path, $ownIcon) }
    $content = [IO.File]::ReadAllBytes($SourcePath)
    if ($write.Existed) {
        $write.Content   = [IO.File]::ReadAllBytes($Path)
        $write.WriteTime = [IO.File]::GetLastWriteTimeUtc($Path)
        $write.OldStream = Get-OwnIconStream $Path
        # A read-only file refuses a change of its streams as well as of its content
        $write.Attributes = [IO.File]::GetAttributes($Path)
        [IO.File]::SetAttributes($Path, $write.Attributes -band -bnot [IO.FileAttributes]::ReadOnly)
    }
    try {
        if (-not $write.Existed) { $write.Changed = $true; [IO.File]::WriteAllBytes($Path, $content) }
        if ($null -ne $streamName -and [AdsHelper]::GetStreamLength($Path, $streamName) -ne $IcoBytes.Length) {
            $write.Changed   = $true
            $write.NewStream = $streamName
            [AdsHelper]::WriteStream($Path, $streamName, $IcoBytes)
            Write-Log "Icon embedded : ${Path}:$streamName ($($IcoBytes.Length) bytes)" -Level Debug
        }
        if ($write.Existed -and -not [TaskbarPinHelper]::IsSameShortcut($content, $write.Content)) { $write.Changed = $true; [AdsHelper]::WriteInPlace($Path, $content) }
    }
    catch { Undo-ShortcutWrite $write; throw }
    return $write
}
function Undo-ShortcutWrite {
    param($Write)
    if (-not $Write.Changed) { return }
    try {
        if (-not $Write.Existed) { [IO.File]::Delete($Write.Path); return }
        [AdsHelper]::WriteInPlace($Write.Path, $Write.Content)
        if ($null -ne $Write.NewStream) { [void][AdsHelper]::DeleteStream($Write.Path, $Write.NewStream) }
        [IO.File]::SetLastWriteTimeUtc($Write.Path, $Write.WriteTime)
        [IO.File]::SetAttributes($Write.Path, $Write.Attributes)
    }
    catch { Write-Log "The previous shortcut could not be put back : $($_.Exception.Message)" -Level Error }
}

# -- The stream of its own a shortcut keeps its icon in, or $null --
function Get-OwnIconStream {
    param([string]$LnkPath)
    if (-not $LnkPath.EndsWith('.lnk', [StringComparison]::OrdinalIgnoreCase)) { return $null }
    try { $icon = Split-AdsIconLocation ([ShortcutHelper]::GetIconPath($LnkPath)) } catch { return $null }
    if ($null -eq $icon -or -not [string]::Equals($icon.HostPath, $LnkPath, [StringComparison]::OrdinalIgnoreCase)) { return $null }
    return $icon.StreamName
}
# Removes the icon an updated shortcut uses no more
function Remove-OldIconStream {
    param($Write)
    if ($null -ne $Write.OldStream -and $Write.OldStream -ne (Get-OwnIconStream $Write.Path)) { [void][AdsHelper]::DeleteStream($Write.Path, $Write.OldStream) }
}

# -- The icon a shortcut keeps in an alternate data stream, or $null --
# Read in the file its icon location names, else in the shortcut itself (a copy takes its streams along)
function Read-AdsIcon {
    param([string]$LnkPath)
    $icon = Split-AdsIconLocation ([ShortcutHelper]::GetIconPath($LnkPath))
    if ($null -eq $icon) { return $null }
    foreach ($hostPath in @($icon.HostPath, $LnkPath)) {
        $icoBytes = [AdsHelper]::ReadStream($hostPath, $icon.StreamName)
        if ($null -ne $icoBytes -and $icoBytes.Length -gt 0) { return ,$icoBytes }
    }
    return $null
}
# -- Host file and stream name of an icon location in a stream, or $null --
function Split-AdsIconLocation {
    param([string]$IconPath)
    if (Test-StringEmpty $IconPath) { return $null }
    if ([Environment]::ExpandEnvironmentVariables($IconPath) -match '^(.{3,}):([^\\/:]+)$') { return @{ HostPath = $Matches[1]; StreamName = $Matches[2] } }
    return $null
}

# -- Everything the fields say about the shortcut, in one text --
# The one of the file last read or written ($script:SavedFields) tells whether they changed since
function Get-FieldsKey {
    $icon = if ($radioIcon_TargetDefault.Checked) { 'default' }
            elseif ($radioIcon_Base64.Checked)    { $TextboxIcon_Base64.Text }
            else                                  { "$($iconPathTextbox.Text)|$($script:CurrentIconIndex)|$($radioEmbedIcon.Checked)" }
    return [string]::Join("`n", @((Get-CleanInput $textLnkPath.Text), $textTarget.Text, $textArgs.Text, $textWorkDir.Text, $textDescription.Text, $textAumid.Text, $icon, $chkAdmin.Checked))
}

#region -- TASKBAR PIN -

$script:TaskbandSubKey = 'Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband'
$script:TaskbarPinBusy = $false
$script:PinListChanged = $false     # the pin list changed between its reading and its writing
$script:PinListChangesRead = 0

# The pin list in the taskbar's registry key, with the values it was read from
function Read-TaskbarPinList {
    param($Key)
    $option    = [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames
    $favorites = $Key.GetValue('Favorites', $null, $option)
    $resolve   = $Key.GetValue('FavoritesResolve', $null, $option)
    return @{ Favorites = $favorites; Resolve = $resolve; List = [TaskbarPinList]::Parse($favorites, $resolve) }
}

# True when the taskbar shows a pin of this shortcut file, or one under this AppID. WhenUnreadable
# is the answer when the pin list cannot be read.
function Test-TaskbarPin {
    param([string]$Path, [string]$AppId, [bool]$WhenUnreadable)
    # No pinned file, no pin : the list is read only when the file is there
    if (-not [IO.File]::Exists($Path)) { $Path = '' }
    if ($Path -eq '' -and $AppId -eq '') { return $false }
    $key = $null
    try {
        $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($script:TaskbandSubKey, $false)
        if ($null -eq $key) { return $WhenUnreadable }
        $list = (Read-TaskbarPinList $key).List
        return $list.IsActive($list.IndexOfPath($Path)) -or $list.IsActive($list.IndexOfAppId($AppId))
    }
    catch { return $WhenUnreadable }
    finally { if ($null -ne $key) { $key.Close() } }
}

# Takes the mutex of the pin list once the taskbar is up to date
function Enter-PinList {
    param($Key)
    for ($attempt = 1; $attempt -le 100; $attempt++) {
        $script:PinListChangesRead = [int]$Key.GetValue('FavoritesChanges', 0)
        [TaskbarPinHelper]::WaitForTaskbarReading()
        if (-not [TaskbarPinHelper]::AcquirePinMutex(5000)) { throw 'The taskbar is busy with its pins : try again.' }
        if ([int]$Key.GetValue('FavoritesChanges', 0) -eq $script:PinListChangesRead) { return }
        [TaskbarPinHelper]::ReleasePinMutex()
    }
    throw 'The pin list keeps changing : nothing was written.'
}

# The pin list about to be changed. One in a form unknown here is left alone; the pins a damaged one
# lists no more are added back
function Open-TaskbarPinList {
    param($Key)
    $state = Read-TaskbarPinList $Key
    $list  = $state.List
    $windowsCount = [TaskbarPinHelper]::CountPinnedItems()
    if ($Key.GetValue('FavoritesVersion', 0) -gt 3 -or $windowsCount -gt $list.Count) { throw 'Windows keeps its pin list in a form unknown here : nothing was written.' }
    $state.WindowsReadsIt = $windowsCount -eq $list.ActiveCount
    if ($list.WasDamaged) {
        Write-Log "The pin list is damaged : $($list.Count) pins could be read" -Level Warning
        foreach ($file in @([IO.Directory]::GetFiles($script:TaskbarPinDir, '*.lnk') | Sort-Object { [IO.File]::GetCreationTimeUtc($_) })) {
            if ($list.IndexOfPath($file) -ge 0) { continue }
            $appId = [TaskbarPinHelper]::GetShortcutAppId($file)
            if ($appId -eq '') { $appId = (Get-PinAppId $file).AppId }
            if ($appId -ne '') { [void]$list.Add([TaskbarPinHelper]::CreateEntry($file, $appId)); Write-Log "Listed again : $file" }
        }
    }
    return $state
}

# Writes the pin list. Nothing is written when it changed since it was read; everything is put back when
# that fails. Returns $false when there was nothing to write.
function Save-TaskbarPinList {
    param($Key, $State)
    $favorites = $State.List.Favorites
    $resolve   = $State.List.Resolve
    if ([TaskbarPinHelper]::BytesEqual($favorites, $State.Favorites) -and [TaskbarPinHelper]::BytesEqual($resolve, $State.Resolve)) { return $false }
    $current = Read-TaskbarPinList $Key
    $changes = [int]$Key.GetValue('FavoritesChanges', 0)
    $mayBeRead = $changes -ne $script:PinListChangesRead -and $favorites.Length -gt @($State.Favorites).Length
    if ($mayBeRead -or -not [TaskbarPinHelper]::BytesEqual($current.Favorites, $State.Favorites) -or -not [TaskbarPinHelper]::BytesEqual($current.Resolve, $State.Resolve)) {
        $script:PinListChanged = $true
        throw 'The pin list keeps changing : nothing was written.'
    }
    $binary = [Microsoft.Win32.RegistryValueKind]::Binary
    $dword  = [Microsoft.Win32.RegistryValueKind]::DWord
    $values = @(
        @{ Name = 'FavoritesResolve'; Data = $resolve;   Kind = $binary },
        @{ Name = 'Favorites';        Data = $favorites; Kind = $binary },
        @{ Name = 'FavoritesVersion'; Data = 3;          Kind = $dword },
        @{ Name = 'FavoritesChanges'; Data = [BitConverter]::ToInt32([BitConverter]::GetBytes([long]$changes + 1), 0); Kind = $dword })
    $previousValues = @()
    try {
        foreach ($value in $values) {
            $data = $Key.GetValue($value.Name, $null)
            $previousValues += @{ Name = $value.Name; Data = $data; Kind = $(if ($null -ne $data) { $Key.GetValueKind($value.Name) }) }
            $Key.SetValue($value.Name, $value.Data, $value.Kind)
        }
        if ($State.WindowsReadsIt -and [TaskbarPinHelper]::CountPinnedItems() -lt $State.List.ActiveCount) { throw 'Windows does not read the whole new pin list : the previous one was put back.' }
    }
    catch {
        [array]::Reverse($previousValues)
        foreach ($value in $previousValues) {
            try {
                if ($null -eq $value.Data) { $Key.DeleteValue($value.Name, $false) }
                else { $Key.SetValue($value.Name, $value.Data, $value.Kind) }
            }
            catch { Write-Log "$($value.Name) could not be put back : $($_.Exception.Message)" -Level Error }
        }
        throw
    }
    return $true
}

# True when Windows can tell the AppID of a shortcut
$script:AppResolverAnswers = $null
function Test-AppResolver {
    param([string]$Directory)
    if ($null -eq $script:AppResolverAnswers) {
        $probe = [IO.Path]::Combine($Directory, 'resolver-probe.lnk')
        try {
            [ShortcutHelper]::Create($probe, (New-Object ShortcutData -Property @{ TargetPath = [IO.Path]::Combine($env:SystemRoot, 'explorer.exe') }))
            $script:AppResolverAnswers = [TaskbarPinHelper]::GetShortcutAppId($probe) -ne ''
        }
        catch { $script:AppResolverAnswers = $false }
        if (-not $script:AppResolverAnswers) { Write-Log "Windows' application resolver does not answer : no AppID is written in pinned shortcuts" -Level Warning }
    }
    return $script:AppResolverAnswers
}

# The AppID of the application a shortcut opens in place of its target, '' for an ordinary shortcut
function Get-OpenedAppId {
    param([string]$LnkPath)
    $target = [ShortcutHelper]::GetTargetPath($LnkPath)
    if (-not $target.EndsWith('.exe', [StringComparison]::OrdinalIgnoreCase)) { return '' }
    $arguments = [ShortcutHelper]::GetArguments($LnkPath).Trim()
    $program   = [IO.Path]::GetFileName($target)
    $aliasDir  = [IO.Path]::Combine([Environment]::GetFolderPath('LocalApplicationData'), 'Microsoft\WindowsApps')
    $appId     = ''
    if (-not $target.StartsWith("$env:SystemRoot\", [StringComparison]::OrdinalIgnoreCase)) {
        if ($arguments -eq '') { $appId = [TaskbarPinHelper]::GetAliasAppId($target) }
    }
    elseif ($arguments -ne '') {
        if ($program -eq 'explorer.exe' -and $arguments -match '^"?shell:AppsFolder\\([^"]+)"?$') { $appId = $Matches[1] }
    }
    elseif ($program -eq 'control.exe') { return 'Microsoft.Windows.ControlPanel' }
    elseif ($program -eq 'calc.exe') { $appId = 'Microsoft.WindowsCalculator_8wekyb3d8bbwe!App' }
    else {
        $optionsKey = "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\$program"
        for ($i = 0; $appId -eq '' -and $null -ne ($path = [Microsoft.Win32.Registry]::GetValue("$optionsKey\$i", 'FilterFullPath', $null)); $i++) {
            if ($path -eq $target -and [Microsoft.Win32.Registry]::GetValue("$optionsKey\$i", 'AppExecutionAliasRedirect', 0) -eq 1) { $appId = [TaskbarPinHelper]::GetAliasAppId([IO.Path]::Combine($aliasDir, $program)) }
        }
    }
    # An application that is not installed opens nothing : the program itself starts
    if ($appId -eq '' -or $null -eq [ShortcutHelper]::GetShellDisplayName("shell:AppsFolder\$appId")) { return '' }
    return $appId
}

# The AppID a shortcut is pinned under, '' for a damaged one, and where it comes from (Source)
function Get-PinAppId {
    param([string]$LnkPath)
    try {
        $appId = [string][ShortcutHelper]::GetAppUserModelId($LnkPath)
        if ($appId -ne '') { return @{ AppId = $appId; Source = 'Own' } }
        $appId = Get-OpenedAppId $LnkPath
        if ($appId -ne '') { return @{ AppId = $appId; Source = 'Opened' } }
        $appId = [TaskbarPinHelper]::GetShortcutAppId($LnkPath)
        if ($appId -ne '') { return @{ AppId = $appId; Source = 'Windows' } }
        $target = [ShortcutHelper]::GetTargetPath($LnkPath)
        if ($target -eq '') { $appId = [TaskbarPinHelper]::GetItemAppId($LnkPath) }
        else { $appId = "$target $([ShortcutHelper]::GetArguments($LnkPath))".Trim() }
        if ($appId.EndsWith('.cpl', [StringComparison]::OrdinalIgnoreCase)) {
            $cplItem = Resolve-CplControlPanelItem $appId
            if ($null -ne $cplItem) { $appId = $cplItem.Path }
        }
        return @{ AppId = $appId; Source = 'Item' }
    }
    catch {
        Write-Log "Shortcut that cannot be read : $LnkPath ($($_.Exception.Message))" -Level Warning
        return @{ AppId = ''; Source = '' }
    }
}

# True when two shortcuts are the same item of the taskbar
function Test-SamePinnedItem {
    param([string]$LnkPath, [string]$OtherLnkPath)
    $pin = Get-PinAppId $LnkPath; $other = Get-PinAppId $OtherLnkPath
    if ($pin.AppId -eq '' -or $other.AppId -eq '') { return $false }
    if ($pin.AppId -eq $other.AppId) { return $true }
    if ($pin.Source -eq 'Own' -or $other.Source -eq 'Own') { return $false }
    $target = [ShortcutHelper]::GetTargetPath($LnkPath)
    return $target -ne '' -and $target -eq [ShortcutHelper]::GetTargetPath($OtherLnkPath) -and
        [ShortcutHelper]::GetArguments($LnkPath).Trim(' ', '"') -ceq [ShortcutHelper]::GetArguments($OtherLnkPath).Trim(' ', '"')
}

# False when what a shortcut starts is gone. True for an item of the shell, a network path (a server
# may be out of reach) and a drive that is not there.
function Test-ShortcutTarget {
    param([string]$LnkPath)
    $target = [ShortcutHelper]::GetTargetPath($LnkPath)
    if ($target -eq '' -or $target.StartsWith('\\') -or [IO.File]::Exists($target) -or [IO.Directory]::Exists($target)) { return $true }
    return -not [IO.Directory]::Exists([IO.Path]::GetPathRoot($target))
}

# The file of a new pin : the shortcut's name when it is free (or, with MayReplace, that of a dead pin),
# else ' (2)', ' (3)'... The shortcut of another application is never written over.
function Get-NewPinPath {
    param([string]$LnkPath, $PinList, [bool]$MayReplace)
    $name = [IO.Path]::GetFileNameWithoutExtension($LnkPath)
    $path = [IO.Path]::Combine($script:TaskbarPinDir, "$name.lnk")
    for ($suffix = 2; [IO.File]::Exists($path); $suffix++) {
        $index = $PinList.IndexOfPath($path)
        if ($MayReplace -or -not $PinList.IsActive($index)) {
            if (Test-SamePinnedItem $LnkPath $path) { break }
            if ((Get-PinAppId $path).AppId -ne '') { if (-not (Test-ShortcutTarget $path)) { break } }
            elseif (-not $PinList.IsActive($index) -or [TaskbarPinHelper]::GetEntryAppId($PinList.GetEntry($index)) -eq '') { break }
        }
        $path = [IO.Path]::Combine($script:TaskbarPinDir, "$name ($suffix).lnk")
    }
    return $path
}

# One try at pinning a shortcut, or at updating its pin. The pinned file is put back, or removed, when
# the pin list cannot be written. Returns the file (Path, Write), whether the list changed and whether
# the taskbar has to read the shortcut again (NeedsReload).
function Set-TaskbarPin {
    param($Key, [string]$LnkPath, [byte[]]$IcoBytes, [bool]$KeepSettings, [string]$StageDirectory)
    $state = Open-TaskbarPinList $Key
    $list  = $state.List
    $pin   = Get-PinAppId $LnkPath
    if ($pin.AppId -eq '') { throw 'The shortcut is damaged, or it points to nothing.' }

    # The pin to update, by its name, else by its AppID
    $path  = [IO.Path]::Combine($script:TaskbarPinDir, [IO.Path]::GetFileNameWithoutExtension($LnkPath) + '.lnk')
    $index = $list.IndexOfPath($path)
    $sameAppId = $list.IndexOfAppId($pin.AppId)
    if ($list.IsActive($index) -and [IO.File]::Exists($path) -and (Test-SamePinnedItem $LnkPath $path)) {
        if ($list.IsActive($sameAppId) -and $sameAppId -ne $index) {
            # Another pin has this AppID already : both stay
            $pin = @{ AppId = [TaskbarPinHelper]::GetEntryAppId($list.GetEntry($index)); Source = 'Windows' }
        }
    }
    else {
        $index = $sameAppId
        $path  = ''
        if ($list.IsActive($index)) {
            $pinnedPath = [TaskbarPinHelper]::GetEntryPath($list.GetEntry($index))
            if ($pinnedPath.EndsWith('.lnk', [StringComparison]::OrdinalIgnoreCase) -and [IO.File]::Exists($pinnedPath) -and
                [string]::Equals([IO.Path]::GetDirectoryName($pinnedPath), $script:TaskbarPinDir, [StringComparison]::OrdinalIgnoreCase)) { $path = $pinnedPath }
        }
        if ($path -eq '') {
            $isNew = -not $list.IsActive($index)
            $path  = Get-NewPinPath $LnkPath $list $isNew
            if ($isNew -and $list.IndexOfPath($path) -ge 0) { $index = $list.IndexOfPath($path) }
        }
    }
    $isUpdate  = [IO.File]::Exists($path)
    $wasActive = $list.IsActive($list.IndexOfPath($path))

    $staged = [IO.Path]::Combine($StageDirectory, 'pinned.lnk')
    [IO.File]::Copy($LnkPath, $staged, $true)
    [IO.File]::SetAttributes($staged, [IO.FileAttributes]::Normal)
    if ($KeepSettings -and $wasActive) { try { [ShortcutHelper]::CopySettings($path, $staged, -not $script:AdminChosen) } catch {} }
    if ($pin.Source -eq 'Opened' -or ($pin.Source -ne 'Own' -and (Test-AppResolver $StageDirectory))) {
        $keepsWindowsForm = $pin.Source -eq 'Windows' -and [ShortcutHelper]::GetTargetPath($staged) -match '\.(exe|com|msc)$'
        if ($keepsWindowsForm -and $wasActive) { try { $keepsWindowsForm = [ShortcutHelper]::GetAppUserModelId($path) -ne $pin.AppId } catch {} }
        if (-not $keepsWindowsForm) { [ShortcutHelper]::SetAppUserModelId($staged, $pin.AppId) }
    }
    # A shortcut keeps 259 characters of icon location : its own path plus ":icon-XXXXXXXX.ico"
    if ($null -ne $IcoBytes -and $path.Length + 18 -gt $script:MaxTargetPath) { throw "The name of the pinned shortcut is too long for its embedded icon : $([IO.Path]::GetFileName($path))" }

    $write = Write-ShortcutFile $staged $IcoBytes $path
    try {
        if ($isUpdate -and $write.Changed -and ([IO.File]::GetLastWriteTimeUtc($path) - $write.WriteTime).TotalSeconds -lt 2) { [IO.File]::SetLastWriteTimeUtc($path, $write.WriteTime.AddSeconds(2)) }
        $appId = [TaskbarPinHelper]::GetShortcutAppId($path)
        if ($appId -eq '') { $appId = $pin.AppId }
        # The pin keeps its position
        if ($list.IsActive($index) -and [string]::Equals([TaskbarPinHelper]::GetEntryPath($list.GetEntry($index)), $path, [StringComparison]::OrdinalIgnoreCase)) {
            $entry = [TaskbarPinHelper]::FixEntry($list.GetEntry($index), $appId)
            if ($null -ne $entry) { $list.SetEntry($index, $entry, $true) }
        }
        else {
            $entry = [TaskbarPinHelper]::CreateEntry($path, $appId)
            if ($index -ge 0) { $list.SetEntry($index, $entry, $false) } else { $index = $list.Add($entry) }
        }
        if ($list.NeedsRecord($index, $false)) { $list.SetRecord($index, [TaskbarPinHelper]::CreateRecord($list.GetEntry($index))) }
        for ($i = 0; $i -lt $list.Count; $i++) {
            if ($list.NeedsRecord($i, $true)) { try { $list.SetRecord($i, [TaskbarPinHelper]::CreateRecord($list.GetEntry($i))) } catch {} }
        }
        $listChanged = Save-TaskbarPinList $Key $state
    }
    catch { Undo-ShortcutWrite $write; throw }
    return @{ Path = $path; Write = $write; ListChanged = $listChanged; NeedsReload = $wasActive -and ($write.Changed -or $listChanged) }
}

# -- Pin a shortcut to the taskbar, or update its pin --
# IcoBytes : the icon to embed in the pinned shortcut, or $null. KeepSettings : the pinned shortcut keeps
# what the fields do not show (shortcut key...), the given one having been made from them.
function Invoke-TaskbarPin {
    param([string]$LnkPath, [byte[]]$IcoBytes, [bool]$KeepSettings)
    $script:TaskbarPinBusy = $true
    $stageDirectory = $null
    try {
        $key = $null
        try {
            $key = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey($script:TaskbandSubKey, $true)
            if ($null -eq $key) { throw 'The pin list of the taskbar cannot be opened.' }
            [void][IO.Directory]::CreateDirectory($script:TaskbarPinDir)
            $stageDirectory = New-StagingDirectory
            $pin = $null
            for ($attempt = 1; $null -eq $pin; $attempt++) {
                $script:PinListChanged = $false
                Enter-PinList $key
                try { $pin = Set-TaskbarPin $key $LnkPath $IcoBytes $KeepSettings $stageDirectory }
                catch { if (-not $script:PinListChanged -or $attempt -ge 5) { throw } }
                finally { [TaskbarPinHelper]::ReleasePinMutex() }
            }
        }
        finally { if ($null -ne $key) { $key.Close() } }
        if ($pin.ListChanged) { [TaskbarPinHelper]::SendPinNotify() }
        if ($pin.NeedsReload) { [TaskbarPinHelper]::NotifyShortcutChanged($pin.Path) }
        Remove-OldIconStream $pin.Write
        $script:LastPinnedFile = $pin.Path
        $script:LastPinnedKey  = (Get-CleanInput $textTarget.Text) + '|' + (Get-CleanInput $textLnkPath.Text)
        Write-Log "Pinned to the taskbar : $($pin.Path)"
    }
    finally {
        Remove-StagingDirectory $stageDirectory
        $script:TaskbarPinBusy = $false
    }
}

#region -- FIELDS AND PREVIEW -

# -- The icon Windows gives a shortcut to the target that has no icon of its own, or $null --
function Get-TargetDefaultPreview {
    param([string]$TargetPath)
    if (Test-StringEmpty $TargetPath) { return $null }
    if ($script:IsShellTarget) { return [ShellDropHelper]::ExtractIconFromShellPath($TargetPath) }
    # A shortcut's target may hold environment variables ("%windir%\notepad.exe")
    $file  = [Environment]::ExpandEnvironmentVariables($TargetPath)
    $index = 0
    try {
        # An address : its browser's icon
        if ($script:IsUrlTarget) { $file = [ShortcutHelper]::GetUrlIcon($TargetPath, [ref]$index) }
        if (Test-StringEmpty $file) { return $null }
        $ext = [IO.Path]::GetExtension($file).ToLower()
    } catch { return $null }
    # An executable's icon; a .cpl, like any other file or folder, the shell's icon (the one
    # Windows actually assigns to the shortcut)
    if ($ext -ne '.cpl' -and $script:ExeExtensions -contains $ext -and [IO.File]::Exists($file)) {
        return [IcoBuilder]::ExtractBitmapAtSize($file, $index, [IcoBuilder]::GetMaxNativeSize($file, $index))
    }
    if ([IO.File]::Exists($file) -or [IO.Directory]::Exists($file)) { return [IconResolver]::ExtractShellIcon($file) }
    return $null
}

# -- Update the icon preview display --
function Update-IconPreview {
    if ($script:SuppressPreviewUpdate) { return }
    Set-ControlRedraw $btnIconPreview $false
    try {
        $newBmp   = $null
        $missing  = ''        # what the label says without an image
        $detail   = ''
        $iconFile = Get-CleanInput $iconPathTextbox.Text
        if ($radioIcon_Base64.Checked) {
            $missing = 'No icon'
            if (-not (Test-StringEmpty $TextboxIcon_Base64.Text)) {
                $missing = 'Invalid Base64'
                $bytes = Get-Base64Bytes
                if ($null -ne $bytes) { $newBmp = Get-ImageBitmap $bytes }
            }
        }
        elseif ($radioIcon_AnyFile.Checked -and -not (Test-StringEmpty $iconFile)) {
            $missing = 'Invalid file'
            $newBmp  = Get-PreviewFromFile $iconFile
        }
        else {
            # Without an icon file, the one the target gives is shown as a hint
            $targetPath = Get-CleanInput $textTarget.Text
            $missing = if ($radioIcon_AnyFile.Checked) { 'No icon' } elseif (Test-StringEmpty $targetPath) { 'No target defined' } else { 'Default icon' }
            $detail  = ' (default)'
            $newBmp  = Get-TargetDefaultPreview $targetPath
        }
        Update-IconIndexMenu
        if ($radioIcon_AnyFile.Checked -and $iconFile -ne '' -and ($script:CurrentExeIconCount -gt 1 -or $script:CurrentIconIndex -ne 0)) { $detail = " (index $($script:CurrentIconIndex))" }
        $labelPreviewIconInfo.Text = if ($null -ne $newBmp) { "$($newBmp.Width) x $($newBmp.Height) px$detail" } else { $missing }
        # A .url references its icon file : an image cannot be one (Create stays disabled)
        if ($script:IsUrlTarget -and $null -ne $newBmp -and $iconFile -ne '' -and $script:StandardIconExt -notcontains [IO.Path]::GetExtension($iconFile).ToLower()) {
            $labelPreviewIconInfo.Text = 'A .url needs an .ico, .exe or .dll icon'
        }
        Write-Log "Icon preview updated : $($labelPreviewIconInfo.Text)" -Level Debug
        $oldBmp = $script:CurrentPreviewBitmap
        $script:CurrentPreviewBitmap = $newBmp
        if ($null -ne $oldBmp) { $oldBmp.Dispose() }
        if ($script:CurrentExeIconCount -gt 1 -and $null -ne $newBmp) {
            $btnIconPreview.Cursor = [System.Windows.Forms.Cursors]::Hand
            $btnIconPreview.FlatAppearance.MouseOverBackColor = Get-ModeColor 40,40,40 220,220,230
            $btnIconPreview.FlatAppearance.MouseDownBackColor = Get-ModeColor 50,50,50 210,210,220
        }
        else {
            $btnIconPreview.Cursor = [System.Windows.Forms.Cursors]::Default
            $btnIconPreview.FlatAppearance.MouseOverBackColor = $btnIconPreview.BackColor
            $btnIconPreview.FlatAppearance.MouseDownBackColor = $btnIconPreview.BackColor
        }
    }
    finally { Set-ControlRedraw $btnIconPreview $true }
    # Debounced : the button state reads the pin list, not to be done at every keystroke
    Request-CreateButtonUpdate
}

# -- Dispose the icon index menu items and their images --
function Clear-IconIndexMenuItems {
    foreach ($item in $script:IconIndexMenu.Items) {
        if ($item.Image) { $item.Image.Dispose(); $item.Image = $null }
    }
    $script:IconIndexMenu.Items.Clear()
    $script:BuiltIconMenuPath = $null
}

# -- Count the icons of the current icon file, which the menu offers (its items are built when it is shown) --
function Update-IconIndexMenu {
    Clear-IconIndexMenuItems
    $script:CurrentExeIconCount = 0
    # A negative index is the resource ID of one icon, not a place in the file
    if (-not $radioIcon_AnyFile.Checked -or $script:CurrentIconIndex -lt 0) { return }
    $filePath = Get-CleanInput $iconPathTextbox.Text
    if (-not [IO.File]::Exists($filePath) -or $script:ExeExtensions -notcontains [IO.Path]::GetExtension($filePath).ToLower()) { return }
    $script:CurrentExeIconCount = [IcoBuilder]::GetIconCount($filePath)
}

# -- Build the icon index dropdown items lazily (only when the menu is shown) --
function Build-IconIndexMenuItems {
    $filePath = Get-CleanInput $iconPathTextbox.Text
    if (Test-StringEmpty $filePath) { return }
    if ($filePath -eq $script:BuiltIconMenuPath -and $script:IconIndexMenu.Items.Count -gt 0) { return }
    Clear-IconIndexMenuItems
    if (-not [IO.File]::Exists($filePath)) { return }
    $iconCount = $script:CurrentExeIconCount
    if ($iconCount -le 1) { return }
    $script:IconIndexMenu.SuspendLayout()
    for ($idx = 0; $idx -lt $iconCount; $idx++) {
        $bmp = [IcoBuilder]::ExtractBitmapAtSize($filePath, $idx, 32)
        if ($null -eq $bmp) { continue }
        $menuItem = New-Object System.Windows.Forms.ToolStripMenuItem
        $menuItem.Text  = "Index $idx"
        $menuItem.Image = $bmp
        $menuItem.Tag   = $idx
        if ($idx -eq $script:CurrentIconIndex) {
            $menuItem.Checked = $true
        }
        $menuItem.Add_Click({
            param($s, $e)
            $selectedIndex = $s.Tag
            $script:CurrentIconIndex = $selectedIndex
            Write-Log "Icon index selected : $selectedIndex" -Level Debug
            foreach ($mi in $script:IconIndexMenu.Items) { $mi.Checked = ($mi.Tag -eq $selectedIndex) }
            Update-IconPreview
        })
        [void]$script:IconIndexMenu.Items.Add($menuItem)
    }
    $script:IconIndexMenu.ResumeLayout()
    $script:BuiltIconMenuPath = $filePath
}

# -- What the target is, beside its box : an item of the shell, an address, or a path and its length --
function Update-TargetLength {
    $length = (Get-CleanInput $textTarget.Text).Length
    if ($script:IsShellTarget) {
        $labelTargetLen.Text      = "Shell item"
        $labelTargetLen.ForeColor = Get-ModeColor 100,180,255 0,100,180
    }
    elseif ($script:IsUrlTarget) {
        $labelTargetLen.Text      = "URL"
        $labelTargetLen.ForeColor = Get-ModeColor 100,200,100 0,130,60
    }
    else {
        $labelTargetLen.Text      = "$length / $($script:MaxTargetPath)"
        $labelTargetLen.ForeColor = if ($length -gt $script:MaxTargetPath) { [System.Drawing.Color]::Red } else { Get-ModeColor 140,140,140 128,128,128 }
    }
}

# -- Update arguments length indicator with color coding and Explorer warning --
function Update-ArgsLength {
    $length = $textArgs.Text.Length
    $warning = [System.Drawing.Color]::FromArgb(220, 160, 0)
    $labelArgsLen.Text = "Max length : $length / $($script:MaxArgsCreateProcess)"
    $labelArgsLen.ForeColor = if ($length -gt $script:MaxArgsCreateProcess) { [System.Drawing.Color]::Red }
                              elseif ($length -gt $script:MaxArgsCmdExe)    { [System.Drawing.Color]::FromArgb(200, 150, 0) }
                              else                                          { Get-ModeColor 140,140,140 128,128,128 }
    # The Properties window of Explorer shows the target and the arguments in one field
    $targetLength = (Get-CleanInput $textTarget.Text).Length
    $fullLength   = if ($targetLength -gt 0) { $targetLength + 1 + $length } else { $length }
    $labelExplorerWarn.ForeColor = $warning
    $labelExplorerWarn.Text = if ($length -gt $script:MaxArgsCmdExe) { "Args > $script:MaxArgsCmdExe chars. May fail if launched via CMD." }
                              elseif ($fullLength -gt $script:MaxTargetPath) { "Full Target = $fullLength/$($script:MaxTargetPath). Not editable from Properties" }
                              else { "" }
    Request-CreateButtonUpdate
}

# -- Validate all fields and toggle the Create button --
function Update-CreateButtonState {
    $target  = Get-CleanInput $textTarget.Text
    $lnkPath = Get-CleanInput $textLnkPath.Text
    $iconExt = ''
    $iconOk  = $true
    $hint    = $null
    # The icon : an image, or a file that holds one; a .url can only point to an .ico, .exe or .dll
    if ($radioIcon_Base64.Checked) { $iconOk = $null -ne $script:CurrentPreviewBitmap }
    elseif ($radioIcon_AnyFile.Checked) {
        $iconPath = Get-CleanInput $iconPathTextbox.Text
        try { $iconExt = [IO.Path]::GetExtension($iconPath).ToLower() } catch {}
        if ($script:IsUrlTarget) { $iconOk = $iconPath -eq '' -or $script:StandardIconExt -contains $iconExt }
        else { $iconOk = ($script:ExeExtensions -contains $iconExt -or $script:ImageExtensions -contains $iconExt) -and [IO.File]::Exists($iconPath) }
    }
    # A shortcut keeps at most 259 characters of icon location : its own path plus
    # ":icon-XXXXXXXX.ico" (18) for an embedded icon, the icon file's path otherwise
    if (-not $script:IsUrlTarget -and -not $radioIcon_TargetDefault.Checked -and -not (Test-IconSourceEmpty)) {
        if ($radioIcon_Base64.Checked -or $radioEmbedIcon.Checked) {
            $length = $lnkPath.Length + $(if ($lnkPath.EndsWith('.lnk', [StringComparison]::OrdinalIgnoreCase)) { 0 } else { 4 })
            if ($length + 18 -gt $script:MaxTargetPath) { $hint = "Shortcut path too long for an embedded icon : $length / $($script:MaxTargetPath - 18) characters" }
        }
        elseif ($iconPath.Length -gt $script:MaxTargetPath) { $hint = "Icon file path too long for a shortcut : $($iconPath.Length) / $($script:MaxTargetPath) characters" }
    }
    $lengthsOk = $null -eq $hint -and $textArgs.Text.Length -le $script:MaxArgsCreateProcess -and
        ($script:IsShellTarget -or $script:IsUrlTarget -or $target.Length -le $script:MaxTargetPath)
    # Shortcut location : a full path ("test.lnk" alone would have no folder to go to)
    $lnkOk = $lnkPath -match '^([a-zA-Z]:\\|\\\\[^\\])'
    if (-not $lnkOk -and $lnkPath -ne '') { $hint = 'A full path is needed, e.g. C:\Users\...\Desktop\Name.lnk' }
    if ($null -ne $hint) {
        $labelLnkInfo.Text = $hint
        $labelLnkInfo.ForeColor = [System.Drawing.Color]::FromArgb(220, 160, 0)
    }
    elseif ($null -ne $script:LnkHintShown -and $labelLnkInfo.Text -eq $script:LnkHintShown) { $labelLnkInfo.Text = '' }
    $script:LnkHintShown = $hint
    $btnCreate.Enabled = $target -ne '' -and $lnkOk -and $iconOk -and $lengthsOk -and (Test-AumidText (Get-ActiveAumid))
    if ($btnCreate.Enabled) {
        $btnCreate.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 212)
        $btnCreate.ForeColor = [System.Drawing.Color]::White
    }
    else {
        $btnCreate.BackColor = Get-ModeColor 45,60,80 160,190,220
        $btnCreate.ForeColor = Get-ModeColor 120,120,120 200,200,200
    }
    Update-PinButtonState
}

# -- True for an AUMID that can be written : an imported one as it was, else its characters and no dot at either end --
function Test-AumidText {
    param([string]$Text)
    return $Text -eq '' -or $Text -ceq $script:ImportedAumid -or
        ($Text[0] -ne '.' -and $Text[$Text.Length - 1] -ne '.' -and -not $script:AumidCleanRegex.IsMatch($Text))
}

function Update-PinButtonState {
    $target    = Get-CleanInput $textTarget.Text
    $lnkPath   = Get-CleanInput $textLnkPath.Text
    $hasTarget = -not (Test-StringEmpty $target)
    $btnPin.Enabled = $hasTarget -and -not $script:PinButtonBusy -and -not $script:TaskbarPinBusy
    $isPinned = $false
    if ($hasTarget) {
        # The file the Pin button writes, else the one it wrote last for these fields
        $isPinned = Test-TaskbarPin ([IO.Path]::Combine($script:TaskbarPinDir, (Get-PinShortcutName $lnkPath $target (Get-ActiveDescription)) + '.lnk'))
        if (-not $isPinned -and $script:LastPinnedKey -eq "$target|$lnkPath") { $isPinned = Test-TaskbarPin $script:LastPinnedFile }
    }
    $btnPin.Text = if ($isPinned) { 'Update Pin' } else { 'Pin to Taskbar' }
}

# -- Follow the kind of target : an item of the shell, an address (.url) or a file --
# The fields such a shortcut cannot hold are disabled.
function Set-TargetMode {
    param([bool]$IsShell, [bool]$IsUrl, [bool]$HasAumid)
    $textArgs.Enabled         = -not ($IsShell -or $IsUrl)
    $textWorkDir.Enabled      = $textArgs.Enabled
    $btnBrowseWorkDir.Enabled = $textArgs.Enabled
    $textDescription.Enabled  = -not $IsUrl
    $textAumid.Enabled        = $HasAumid
    Update-FieldLabels
    $script:IsShellTarget = $IsShell
    if ($IsUrl -eq $script:IsUrlTarget) { return }
    $script:IsUrlTarget = $IsUrl
    Write-Log "Target is an address : $IsUrl" -Level Debug
    # A .url references an icon file : no embedded icon, no Base64, no icon of the target
    $radioIcon_TargetDefault.Enabled = -not $IsUrl
    $radioIcon_Base64.Enabled        = -not $IsUrl
    $radioEmbedIcon.Enabled          = -not $IsUrl
    if ($IsUrl) {
        $radioIcon_AnyFile.Checked = $true
        $radioStandardIcon.Checked = $true
    }
    $extensions = if ($IsUrl) { @('.lnk', '.url') } else { @('.url', '.lnk') }
    $lnkText = $textLnkPath.Text
    if ($lnkText.EndsWith($extensions[0], [StringComparison]::OrdinalIgnoreCase)) {
        $wasSuppressed = $script:SuppressAutoFill
        $script:SuppressAutoFill = $true
        try { $textLnkPath.Text = $lnkText.Substring(0, $lnkText.Length - 4) + $extensions[1] }
        finally { $script:SuppressAutoFill = $wasSuppressed }
    }
    $labelLnkPath.Text = "Shortcut location ($($extensions[1])) :"
    # The preview says whether the icon file suits a .url
    Update-IconPreview
}

# -- "Run as admin", for a target Windows can run as administrator --
# Its tick waits while the target cannot. An existing shortcut keeps its own setting until the user
# clicks the box, which shows it then.
$script:AdminWanted = $false
$script:AdminChosen = $false
function Update-AdminBox {
    $target = Get-CleanInput $textTarget.Text
    $chkAdmin.Enabled = $target -ne '' -and -not $script:IsUrlTarget -and [ShortcutHelper]::CanRunAsAdministrator($target, $script:IsShellTarget)
    $chkAdmin.Checked = $chkAdmin.Enabled -and $script:AdminWanted
}
function Set-AdminBox {
    param([bool]$Wanted)
    $script:AdminWanted = $Wanted
    $script:AdminChosen = $false
    Update-AdminBox
}
function Sync-AdminBox {
    param([string]$LnkPath)
    if (-not $script:AdminChosen) { Set-AdminBox ([ShortcutHelper]::GetRunAsAdministrator($LnkPath)) }
}

# -- Dim the labels of the disabled fields --
function Update-FieldLabels {
    $normal = Get-ModeColor 160,160,160 100,100,100
    $dimmed = Get-ModeColor 80,80,80 180,180,180
    $labelArgs.ForeColor        = if ($textArgs.Enabled)        { $normal } else { $dimmed }
    $labelWorkDir.ForeColor     = if ($textWorkDir.Enabled)     { $normal } else { $dimmed }
    $labelDescription.ForeColor = if ($textDescription.Enabled) { $normal } else { $dimmed }
    $labelAumid.ForeColor       = if ($textAumid.Enabled)       { $normal } else { $dimmed }
    $labelAumidHelp.ForeColor   = $labelAumid.ForeColor
}

# -- URL and icon of a .url file --
# The URL is read by Windows' own object. The icon, and the URL when that object cannot
# load the file, come from the file's text : Windows writes each value in the ANSI section
# and, in UTF-7, in [InternetShortcut.W] ; that Unicode copy is used while its ANSI form is
# still the ANSI value (an editor that only knows ANSI may have changed that one since).
function Read-UrlShortcut {
    param([string]$Path)
    $sections = @{}
    $section = ''
    $ansiEncoding = [ShortcutHelper]::AnsiEncoding()
    foreach ($line in [IO.File]::ReadAllLines($Path, $ansiEncoding)) {
        $trimmed = $line.Trim()
        if ($trimmed.StartsWith('[') -and $trimmed.EndsWith(']')) { $section = $trimmed; continue }
        $equals = $trimmed.IndexOf('=')
        if ($equals -lt 1) { continue }
        if (-not $sections.ContainsKey($section)) { $sections[$section] = @{} }
        $sections[$section][$trimmed.Substring(0, $equals).Trim()] = $trimmed.Substring($equals + 1).Trim()
    }
    $ansi = if ($sections.ContainsKey('[InternetShortcut]'))   { $sections['[InternetShortcut]'] }   else { @{} }
    $wide = if ($sections.ContainsKey('[InternetShortcut.W]')) { $sections['[InternetShortcut.W]'] } else { @{} }
    $readValue = {
        param([string]$Name)
        $value = [string]$ansi[$Name]
        if ($wide.ContainsKey($Name)) {
            $decoded = [System.Text.Encoding]::UTF7.GetString([System.Text.Encoding]::ASCII.GetBytes([string]$wide[$Name]))
            if ($ansiEncoding.GetString($ansiEncoding.GetBytes($decoded)) -ceq $value) { $value = $decoded }
        }
        return $value
    }
    $url = $null
    try { $url = [ShortcutHelper]::ReadUrlShortcut($Path) }
    catch { Write-Log "  .url read by the shell failed ($($_.Exception.Message)) : reading its text" -Level Debug }
    if ($null -eq $url) { $url = & $readValue 'URL' }
    $iconIndex = 0
    [void][int]::TryParse([string]$ansi['IconIndex'], [ref]$iconIndex)
    return @{ Url = [string]$url; IconFile = (& $readValue 'IconFile'); IconIndex = $iconIndex }
}

# -- Determine which drop zone a screen point falls into --
function Get-DropZone {
    param([System.Drawing.Point]$ScreenPoint)
    # Use cached zones during drag, fallback to live computation
    $zones = if ($null -ne $script:CachedDropZones) { $script:CachedDropZones }
             else { Build-DropZoneCache }
    # Exact hit detection first
    if ($zones[0].Rect.Contains($ScreenPoint)) { return 'icon' }
    $grpScreen = $groupShortcut.RectangleToScreen($groupShortcut.ClientRectangle)
    if ($grpScreen.Contains($ScreenPoint)) {
        for ($i = 1; $i -lt $zones.Count; $i++) {
            if ($ScreenPoint.Y -ge $zones[$i].Top -and $ScreenPoint.Y -lt $zones[$i].Bottom) {
                return $zones[$i].Name
            }
        }
    }
    # No exact hit - find closest zone by vertical distance to cursor
    $formRect = $form.RectangleToScreen($form.ClientRectangle)
    if (-not $formRect.Contains($ScreenPoint)) { return $null }
    $bestZone = $null
    $bestDist = [int]::MaxValue
    # Icon zone : distance to rectangle edges
    $iconRect = $zones[0].Rect
    $distX = [Math]::Max(0, [Math]::Max($iconRect.X - $ScreenPoint.X, $ScreenPoint.X - $iconRect.Right))
    $distY = [Math]::Max(0, [Math]::Max($iconRect.Y - $ScreenPoint.Y, $ScreenPoint.Y - $iconRect.Bottom))
    $dist  = ($distX * $distX) + ($distY * $distY)
    if ($dist -lt $bestDist) { $bestDist = $dist; $bestZone = 'icon' }
    # Right-panel zones : distance to vertical band
    for ($i = 1; $i -lt $zones.Count; $i++) {
        $distX = [Math]::Max(0, [Math]::Max($grpScreen.X - $ScreenPoint.X, $ScreenPoint.X - $grpScreen.Right))
        $distY = [Math]::Max(0, [Math]::Max($zones[$i].Top - $ScreenPoint.Y, $ScreenPoint.Y - $zones[$i].Bottom))
        $dist  = ($distX * $distX) + ($distY * $distY)
        if ($dist -lt $bestDist) { $bestDist = $dist; $bestZone = $zones[$i].Name }
    }
    return $bestZone
}

# -- Set the active drop zone and invalidate for repaint --
function Set-ActiveDropZone {
    param([string]$Zone)
    if ($script:ActiveDropZone -eq $Zone) { return }
    $script:ActiveDropZone = $Zone
    $groupIcon.Invalidate()
    $groupIcon.Update()
    $groupShortcut.Invalidate()
    $groupShortcut.Update()
}

# -- Import all fields from an existing shortcut --
function Import-ExistingShortcut {
    param([string]$LnkPath)
    if ($script:SuppressAutoFill) { return }
    $extension = [IO.Path]::GetExtension($LnkPath).ToLower()
    $script:SuppressAutoFill      = $true
    $script:SuppressPreviewUpdate = $true
    Set-BusyCursor $true
    try {
        Write-Log "Importing existing shortcut : $LnkPath"
        if ($extension -eq '.url') { Import-UrlShortcut $LnkPath } else { Import-LnkShortcut $LnkPath }
        $script:SavedFields = Get-FieldsKey
        $labelLnkInfo.Text = "Existing $extension detected : fields auto-filled"
        $labelLnkInfo.ForeColor = Get-ModeColor 100,180,255 0,100,180
    }
    catch {
        Write-Log "Error importing shortcut : $($_.Exception.Message)" -Level Error
        $labelLnkInfo.Text = "Existing shortcut detected (import error)"
        $labelLnkInfo.ForeColor = [System.Drawing.Color]::Red
    }
    finally {
        $script:SuppressPreviewUpdate = $false
        $script:SuppressAutoFill      = $false
        Set-BusyCursor $false
        Update-IconPreview
    }
    Update-CreateButtonState
}
# The file a shortcut points to, else the path of its item of the shell, '' when it points to nothing
function Get-ShortcutTarget {
    param([string]$LnkPath)
    $target = [ShortcutHelper]::GetTargetPath($LnkPath)
    if (Test-StringEmpty $target) { $target = [string][ShortcutHelper]::GetItemPath($LnkPath) }
    return $target
}
function Import-LnkShortcut {
    param([string]$LnkPath)
    $target = Get-ShortcutTarget $LnkPath
    if ($target -eq '') { Write-Log "  The shortcut points to nothing" -Level Warning }
    Set-TargetText $target
    $textArgs.Text        = [ShortcutHelper]::GetArguments($LnkPath)
    $textWorkDir.Text     = [ShortcutHelper]::GetWorkingDirectory($LnkPath)
    $textDescription.Text = [ShortcutHelper]::GetDescription($LnkPath)
    # Kept as it is, even with characters the box does not take
    $script:ImportedAumid = [string][ShortcutHelper]::GetAppUserModelId($LnkPath)
    $textAumid.Text       = $script:ImportedAumid
    Set-AdminBox ([ShortcutHelper]::GetRunAsAdministrator($LnkPath))
    # The icon : in a stream, the target's own (its first one, or none given), else in a file
    $icoBytes  = Read-AdsIcon $LnkPath
    $iconPath  = [Environment]::ExpandEnvironmentVariables([ShortcutHelper]::GetIconPath($LnkPath))
    $iconIndex = [ShortcutHelper]::GetIconIndex($LnkPath)
    Write-Log "  Target : $target | Args length : $($textArgs.Text.Length) | Icon : $iconPath index $iconIndex | AUMID : $($script:ImportedAumid)" -Level Debug
    if ($null -ne $icoBytes) { Set-Base64IconSource $icoBytes }
    elseif ($null -ne (Split-AdsIconLocation $iconPath)) {
        $radioIcon_AnyFile.Checked = $true
        $iconPathTextbox.Text = ''
        Write-Log "  The stream of the icon is gone : $iconPath" -Level Warning
    }
    elseif ((Test-StringEmpty $iconPath) -or $iconPath.StartsWith('@') -or ($iconIndex -eq 0 -and $iconPath -eq $target)) { $radioIcon_TargetDefault.Checked = $true }
    else {
        $script:CurrentIconIndex = $iconIndex
        $radioIcon_AnyFile.Checked = $true
        $iconPathTextbox.Text = $iconPath
    }
}
function Import-UrlShortcut {
    param([string]$UrlPath)
    $urlShortcut = Read-UrlShortcut $UrlPath
    foreach ($box in @($textArgs, $textWorkDir, $textDescription, $textAumid)) { $box.Text = '' }
    Set-TargetText $urlShortcut.Url
    Set-AdminBox $false
    $iconPath = [Environment]::ExpandEnvironmentVariables($urlShortcut.IconFile)
    Write-Log "  URL : $($urlShortcut.Url) | Icon : $iconPath index $($urlShortcut.IconIndex)" -Level Debug
    $iconExt = ''
    if ([IO.File]::Exists($iconPath)) { $iconExt = [IO.Path]::GetExtension($iconPath).ToLower() }
    if ($script:ExeExtensions -contains $iconExt -or $script:ImageExtensions -contains $iconExt) {
        $script:CurrentIconIndex = $urlShortcut.IconIndex
        $radioIcon_AnyFile.Checked = $true
        $iconPathTextbox.Text = $iconPath
    }
    else { $iconPathTextbox.Text = '' }
}

# -- Take an icon of a file as the icon source; $false when the file has none --
function Set-ResolvedIconSource {
    param([string]$Path, [int]$Index = 0, [string]$Source = 'File')
    if (-not [IO.File]::Exists($Path)) { return $false }
    $ext = [IO.Path]::GetExtension($Path).ToLower()
    if ($script:ImageExtensions -contains $ext) { $Index = 0 }
    elseif ($script:ExeExtensions -notcontains $ext -or -not [IcoBuilder]::CanExtractIcon($Path, $Index)) {
        Write-Log "  [$Source] no icon $Index in $Path" -Level Debug
        return $false
    }
    $script:SuppressAutoFill = $true
    try {
        $script:CurrentIconIndex = $Index
        $radioIcon_AnyFile.Checked = $true
        $iconPathTextbox.Text = $Path
    }
    finally { $script:SuppressAutoFill = $false }
    Write-Log "  [$Source] accepted : $Path index $Index" -Level Debug
    return $true
}

# -- Resolve the icon of any file and fill the left panel accordingly --
function Resolve-FileIcon {
    # Depth : shortcuts followed so far (two shortcuts may point to each other)
    param([string]$FilePath, [int]$Depth = 0)
    if (-not [IO.File]::Exists($FilePath)) { return }
    $ext = [IO.Path]::GetExtension($FilePath).ToLower()
    Write-Log "Resolving icon for : $FilePath" -Level Debug
    # An image or an executable is its own icon source
    if (Set-ResolvedIconSource $FilePath 0) { return }
    if ($ext -eq '.lnk') { Resolve-ShortcutIcon $FilePath $Depth; return }
    if ($ext -eq '.url') {
        # One without an icon of its own gets the icon of its type, below
        try {
            $urlShortcut = Read-UrlShortcut $FilePath
            if (Set-ResolvedIconSource ([Environment]::ExpandEnvironmentVariables($urlShortcut.IconFile)) $urlShortcut.IconIndex) { return }
        } catch { Write-Log "Error reading .url : $($_.Exception.Message)" -Level Warning }
    }
    if (-not (Test-StringEmpty $ext)) {
        $index = 0
        # Step 1 : SHGetFileInfo SHGFI_ICONLOCATION
        $path = [IconResolver]::GetIconLocation($FilePath, [ref]$index)
        $shellIndex = $index
        Write-Log "  [SHGetFileInfo] $([IconResolver]::LastDiagnostic)" -Level Debug
        if (Set-ResolvedIconSource $path $index 'SHGetFileInfo') { return }
        # Step 2 : AssocQueryString ASSOCSTR_DEFAULTICON
        $path = [IconResolver]::GetAssocDefaultIcon($ext, [ref]$index)
        Write-Log "  [AssocDefaultIcon] $([IconResolver]::LastDiagnostic)" -Level Debug
        if (Set-ResolvedIconSource $path $index 'AssocDefaultIcon') { return }
        # Step 3 : the registry, the icons of the type first, then those of the programs offered for it
        $primaryCount = 0
        $references = [IconResolver]::GetRegistryDefaultIcons($ext, [ref]$primaryCount)
        Write-Log "  [Registry] $([IconResolver]::LastDiagnostic)" -Level Debug
        for ($i = 0; $i -lt $references.Length; $i++) {
            $icon = Split-IconReference $references[$i]
            # The .ico of another program is no better than the icon the shell knows
            if ($i -ge $primaryCount -and $shellIndex -gt 0 -and $icon.Path.EndsWith('.ico', [StringComparison]::OrdinalIgnoreCase)) { continue }
            if (Set-ResolvedIconSource $icon.Path $icon.Index 'Registry') { return }
        }
        # Step 4 : the snap-in of a console file
        if ($ext -eq '.msc') {
            try {
                $snapIn = [regex]::Match([IO.File]::ReadAllText($FilePath), 'CLSID\s*=\s*"(\{[0-9a-fA-F\-]+\})"')
                if ($snapIn.Success -and (Set-ClassIconSource $snapIn.Groups[1].Value 'MscSnapIn')) { return }
            } catch { Write-Log "  [MscSnapIn] $($_.Exception.Message)" -Level Debug }
        }
    }
    # Step 5 : the image the shell shows
    [void](Set-BitmapIconSource ([IconResolver]::ExtractShellIcon($FilePath)) $FilePath)
}

# -- The icon of a shortcut : its own, else that of what it points to --
function Resolve-ShortcutIcon {
    param([string]$LnkPath, [int]$Depth)
    $icoBytes = Read-AdsIcon $LnkPath
    if ($null -ne $icoBytes) {
        Set-Base64IconSource $icoBytes
        Write-Log "Icon taken from the stream of a shortcut : $($icoBytes.Length) bytes"
        return
    }
    $iconPath = [Environment]::ExpandEnvironmentVariables([ShortcutHelper]::GetIconPath($LnkPath))
    # A stream that cannot be read : the file it is in
    $colon = $iconPath.LastIndexOf(':')
    if ($colon -gt 2) { $iconPath = $iconPath.Substring(0, $colon) }
    if (Set-ResolvedIconSource $iconPath ([ShortcutHelper]::GetIconIndex($LnkPath))) { return }
    $target = [ShortcutHelper]::GetTargetPath($LnkPath)
    if ([IO.File]::Exists($target)) {
        if ($Depth -ge 8) { Write-Log "Icon fallback stopped : shortcuts lead back to each other ($LnkPath)" -Level Warning; return }
        Write-Log "Icon fallback to the target of the shortcut : $target" -Level Debug
        Resolve-FileIcon $target ($Depth + 1)
        return
    }
    # An item of the shell (Control Panel, Recycle Bin...)
    try {
        $shellPath = [ShortcutHelper]::GetItemPath($LnkPath)
        if (Test-StringEmpty $shellPath) { Write-Log "Shortcut to nothing : $LnkPath" -Level Warning; return }
        Write-Log "Icon fallback to the item of the shell : $shellPath" -Level Debug
        $index = 0
        $path = [IconResolver]::GetIconLocation($shellPath, [ref]$index)
        if (Set-ResolvedIconSource $path $index 'Item') { return }
        $classes = [regex]::Matches($shellPath, '\{[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}\}')
        for ($i = $classes.Count - 1; $i -ge 0; $i--) { if (Set-ClassIconSource $classes[$i].Value 'ItemClass') { return } }
        [void](Set-BitmapIconSource ([ShellDropHelper]::ExtractIconFromShellPath($shellPath)) $shellPath)
    }
    catch { Write-Log "Icon of the item of the shell not found : $($_.Exception.Message)" -Level Warning }
}

# -- A .cpl target brings its own icon, embedded, whatever the icon source held --
# (Target Default would show the generic .cpl icon). Done once per target set.
function Set-CplIconSource {
    param([string]$CplPath)
    $script:CplIconTarget = $CplPath
    $cplFile = Get-CplFullPath $CplPath
    if (-not [IO.File]::Exists($cplFile)) { return }
    $script:SuppressPreviewUpdate = $true
    try {
        Resolve-FileIcon $cplFile
        if ($radioIcon_AnyFile.Checked) {
            $radioEmbedIcon.Checked = $true
        }
    }
    finally {
        $script:SuppressPreviewUpdate = $false
        Update-IconPreview
    }
}

# Full path of a .cpl : as given when it exists, else in System32 ("main.cpl")
function Get-CplFullPath {
    param([string]$CplFilePath)
    if ([IO.File]::Exists($CplFilePath)) { return $CplFilePath }
    try { $candidate = [IO.Path]::Combine([Environment]::SystemDirectory, [IO.Path]::GetFileName($CplFilePath)) } catch { return $CplFilePath }
    if ([IO.File]::Exists($candidate)) { return $candidate }
    return $CplFilePath
}

# Resolve a .cpl file to its Control Panel namespace item (shell path + display name) : the first
# one whose module or icon is that file, else whose icon file has a name starting like its own
# (Firewall.cpl : FirewallControlPanel.dll).
# Each item is looked up once per session : walking the Control Panel takes about 400 ms.
function Resolve-CplControlPanelItem {
    param([string]$CplFilePath)
    $CplFilePath = Get-CplFullPath $CplFilePath
    $cacheKey = $CplFilePath.ToLowerInvariant()
    if ($script:CplItemCache.ContainsKey($cacheKey)) { return $script:CplItemCache[$cacheKey] }
    $cplName  = [IO.Path]::GetFileName($CplFilePath)
    $baseName = [IO.Path]::GetFileNameWithoutExtension($CplFilePath)
    $found = $null; $namedAlike = $null
    $shell = New-Object -ComObject Shell.Application
    $controlPanel = $shell.Namespace('shell:ControlPanelFolder')
    foreach ($item in $controlPanel.Items()) {
        $itemPath = $item.Path
        foreach ($class in [regex]::Matches($itemPath, '\{[0-9A-Fa-f\-]+\}')) {
            $classKey = "HKEY_CLASSES_ROOT\CLSID\$($class.Value)"
            $module   = [string][Microsoft.Win32.Registry]::GetValue("$classKey\InprocServer32", '', '') -replace '^.*[\\/]', ''
            $iconFile = [string][Microsoft.Win32.Registry]::GetValue("$classKey\DefaultIcon", '', '') -replace '^.*[\\/]', '' -replace '"?\s*,\s*-?\d+\s*$', ''
            if ($module -eq $cplName -or $iconFile -eq $cplName) { $found = @{ Name = $item.Name; Path = $itemPath }; break }
            if ($null -eq $namedAlike -and $iconFile.StartsWith($baseName, [StringComparison]::OrdinalIgnoreCase)) { $namedAlike = @{ Name = $item.Name; Path = $itemPath } }
        }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($item)
        if ($null -ne $found) { break }
    }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($controlPanel)
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
    if ($null -eq $found) { $found = $namedAlike }
    if ($null -eq $found) { Write-Log "No Control Panel item for $CplFilePath" -Level Debug }
    $script:CplItemCache[$cacheKey] = $found
    return $found
}

# -- Split a pasted string into target path and arguments --
function Split-TargetAndArguments {
    param([string]$RawInput)
    $raw = $RawInput.Trim()
    if ($raw.Length -eq 0) { return @{ Target = ''; Arguments = '' } }
    # -- Case 1 : Quoted path at the start --
    $firstChar = $raw[0]
    if ($firstChar -eq '"' -or $firstChar -eq "'") {
        $closeIdx = $raw.IndexOf($firstChar, 1)
        if ($closeIdx -gt 0) {
            $target    = $raw.Substring(1, $closeIdx - 1)
            $afterQuote = $closeIdx + 1
            $remainder = if ($afterQuote -lt $raw.Length) { $raw.Substring($afterQuote).TrimStart() } else { '' }
            return @{ Target = $target; Arguments = $remainder }
        }
    }
    # -- Case 2 : Find executable extension boundaries --
    $allMatches = $script:ExtSplitRegex.Matches($raw)
    if ($allMatches.Count -gt 0) {
        # Pass 1 : try each match, check if the candidate path exists on disk
        for ($i = 0; $i -lt $allMatches.Count; $i++) {
            $splitPos = $allMatches[$i].Index + $allMatches[$i].Length
            $candidatePath = $raw.Substring(0, $splitPos)
            # Strip surrounding quotes without allocating a Trim char array
            if ($candidatePath.Length -gt 1 -and ($candidatePath[0] -eq '"' -or $candidatePath[0] -eq "'")) {
                $trim = if ($candidatePath[$candidatePath.Length - 1] -eq $candidatePath[0]) { 2 } else { 1 }
                $candidatePath = $candidatePath.Substring(1, $candidatePath.Length - $trim)
            }
            if ([IO.File]::Exists($candidatePath)) {
                $remainder = if ($splitPos -lt $raw.Length) { $raw.Substring($splitPos).TrimStart() } else { '' }
                return @{ Target = $candidatePath; Arguments = $remainder }
            }
        }
        # Pass 2 : split at the first extension followed by whitespace or end-of-string
        for ($i = 0; $i -lt $allMatches.Count; $i++) {
            $splitPos = $allMatches[$i].Index + $allMatches[$i].Length
            if ($splitPos -ge $raw.Length -or $raw[$splitPos] -eq ' ') {
                $target    = $raw.Substring(0, $splitPos).Trim('"', "'")
                $remainder = if ($splitPos -lt $raw.Length) { $raw.Substring($splitPos).TrimStart() } else { '' }
                return @{ Target = $target; Arguments = $remainder }
            }
        }
        # Pass 3 : fallback to last extension match
        $lastM    = $allMatches[$allMatches.Count - 1]
        $splitPos = $lastM.Index + $lastM.Length
        $target    = $raw.Substring(0, $splitPos).Trim('"', "'")
        $remainder = if ($splitPos -lt $raw.Length) { $raw.Substring($splitPos).TrimStart() } else { '' }
        return @{ Target = $target; Arguments = $remainder }
    }
    # -- Case 3 : No extension found, try to resolve first token via PATH --
    $spaceIdx = $raw.IndexOf(' ')
    if ($spaceIdx -gt 0) {
        if ($null -eq $script:PathDirs) {
            $script:PathDirs = @(([string]$env:PATH).Split(';') | Where-Object { $_.Length -gt 0 -and [IO.Directory]::Exists($_) })
        }
        $firstToken = $raw.Substring(0, $spaceIdx)
        $argsStart  = $spaceIdx + 1
        # Check if the bare token resolves to an executable in any PATH directory
        $foundInPath = $false
        foreach ($dir in $script:PathDirs) {
            foreach ($ext in $script:ProbeExts) {
                if ([IO.File]::Exists([IO.Path]::Combine($dir, [string]::Concat($firstToken, $ext)))) {
                    $foundInPath = $true
                    break
                }
            }
            if ($foundInPath) { break }
        }
        if ($foundInPath) {
            return @{ Target = $firstToken; Arguments = $raw.Substring($argsStart).TrimStart() }
        }
    }
    # -- Case 4 : Cannot determine split point, everything is the target --
    return @{ Target = $raw; Arguments = '' }
}

# -- Apply target/arguments split to the textboxes --
function Invoke-TargetSplit {
    param([string]$Text)
    if ($Text -eq $script:DeclinedSplitText) { return }
    # A whole existing path is a target, even with ".com " or ".exe " in a folder name
    $wholePath = Get-CleanInput $Text
    if ([IO.File]::Exists($wholePath) -or [IO.Directory]::Exists($wholePath)) { return }
    $parsed = Split-TargetAndArguments $Text
    if (Test-StringEmpty $parsed.Arguments) { return }
    $existingArgs = $textArgs.Text
    $hasExistingArgs = -not (Test-StringEmpty $existingArgs)
    # If args were manually typed (not from a previous auto-split), ask before replacing
    if ($hasExistingArgs -and -not $script:ArgsFromAutoSplit) {
        $result = [System.Windows.Forms.MessageBox]::Show(
            "The Arguments field already contains manually entered text :`n`n$($existingArgs.Substring(0, [Math]::Min($existingArgs.Length, 120)))$(if ($existingArgs.Length -gt 120) {'...'})`n`nReplace with the new split arguments ?`n`n$($parsed.Arguments.Substring(0, [Math]::Min($parsed.Arguments.Length, 120)))$(if ($parsed.Arguments.Length -gt 120) {'...'})",
            "Arguments conflict",
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)
        if ($result -ne [System.Windows.Forms.DialogResult]::Yes) {
            Write-Log "User declined auto-split argument replacement" -Level Debug
            $script:DeclinedSplitText = $Text
            return
        }
    }
    $script:SuppressTargetSplit = $true
    try {
        $textTarget.Text = $parsed.Target
        $textArgs.Text   = $parsed.Arguments
        $script:ArgsFromAutoSplit = $true
        Write-Log "Auto-split target : '$($parsed.Target)' | args : '$($parsed.Arguments)'" -Level Debug
    }
    finally {
        $script:SuppressTargetSplit = $false
    }
}

# -- Process a dropped file based on zone --
function Invoke-ZoneDrop {
    param([string]$FilePath, [string]$Zone)
    if (Test-StringEmpty $Zone) { return }
    Write-Log "Drop received : '$FilePath' on zone '$Zone'"
    Set-BusyCursor $true
    try {
        switch ($Zone) {
            'icon' {
                $script:SuppressPreviewUpdate = $true
                try { Resolve-FileIcon $FilePath }
                finally {
                    $script:SuppressPreviewUpdate = $false
                    Update-IconPreview
                }
            }
            'target'  { Set-DroppedTarget $FilePath }
            'workdir' { $textWorkDir.Text = Get-FolderOf $FilePath }
            'lnk'     { Set-DroppedLocation $FilePath }
        }
    }
    catch { Write-Log "Drop error : $($_.Exception.Message)" -Level Error }
    finally { Set-BusyCursor $false }
}

# -- A file given as the target (dropped, chosen or picked) : a shortcut gives what it points to --
function Set-DroppedTarget {
    param([string]$FilePath)
    $ext    = [IO.Path]::GetExtension($FilePath).ToLower()
    $target = $FilePath
    if ($ext -eq '.lnk') { $target = Get-ShortcutTarget $FilePath }
    elseif ($ext -eq '.url') { $target = (Read-UrlShortcut $FilePath).Url }
    if (Test-StringEmpty $target) { Write-Log "The shortcut points to nothing : $FilePath" -Level Warning; return }
    Set-TargetText $target
    if ($ext -eq '.url') { return }
    if ($ext -eq '.lnk') {
        # What the shortcut leaves empty stays as it was
        $script:ImportedAumid = [string][ShortcutHelper]::GetAppUserModelId($FilePath)
        $arguments = [ShortcutHelper]::GetArguments($FilePath)
        $folder    = [ShortcutHelper]::GetWorkingDirectory($FilePath)
        $comment   = [ShortcutHelper]::GetDescription($FilePath)
        if (-not (Test-StringEmpty $arguments)) { $textArgs.Text = $arguments }
        if (-not (Test-StringEmpty $folder))    { $textWorkDir.Text = $folder }
        if (-not (Test-StringEmpty $comment))   { $textDescription.Text = $comment }
        if (-not (Test-StringEmpty $script:ImportedAumid)) { $textAumid.Text = $script:ImportedAumid }
        if ([ShortcutHelper]::GetRunAsAdministrator($FilePath)) { Set-AdminBox $true }
    }
    elseif ((Test-StringEmpty $textWorkDir.Text) -and ([IO.File]::Exists($FilePath) -or [IO.Directory]::Exists($FilePath))) { $textWorkDir.Text = Get-FolderOf $FilePath }
    # The icon : a .cpl's own; the target's for a console, whose file holds none that can be read
    if ($target.EndsWith('.cpl', [StringComparison]::OrdinalIgnoreCase)) { Set-CplIconSource $target }
    elseif ($ext -eq '.msc' -or (Test-IconSourceEmpty)) { $radioIcon_TargetDefault.Checked = $true }
}

# -- The folder a file, a folder or a shortcut works in --
function Get-FolderOf {
    param([string]$Path)
    if ([IO.Directory]::Exists($Path)) { return $Path }
    if ($Path.EndsWith('.lnk', [StringComparison]::OrdinalIgnoreCase)) {
        $folder = [ShortcutHelper]::GetWorkingDirectory($Path)
        if (-not (Test-StringEmpty $folder)) { return $folder }
        $target = [ShortcutHelper]::GetTargetPath($Path)
        if ([IO.File]::Exists($target)) { return [IO.Path]::GetDirectoryName($target) }
    }
    return [IO.Path]::GetDirectoryName($Path)
}

# -- A file or a folder given as the shortcut's location : an existing shortcut is edited, a folder
#    receives the shortcut, named after the target, a file gives its place and its name --
function Set-DroppedLocation {
    param([string]$FilePath)
    $shortcutExt = if ($script:IsUrlTarget) { '.url' } else { '.lnk' }
    $location = if ([IO.Directory]::Exists($FilePath)) {
        [IO.Path]::Combine($FilePath, (Get-TargetShortcutName (Get-CleanInput $textTarget.Text) (Get-ActiveDescription)) + $shortcutExt)
    }
    elseif (@('.lnk', '.url') -contains [IO.Path]::GetExtension($FilePath).ToLower()) { $FilePath }
    else { [IO.Path]::ChangeExtension($FilePath, $shortcutExt) }
    # Fields already filled in are kept
    $script:SuppressAutoFill = -not (Test-StringEmpty $textTarget.Text)
    try { $textLnkPath.Text = $location } finally { $script:SuppressAutoFill = $false }
}

# -- Recursive dark scrollbar applicator --
function Set-DarkScrollbars {
    param([System.Windows.Forms.Control]$Root, [bool]$Dark)
    [DarkMode]::SetAppMode($Dark)
    $types = @('TextBox','TwoBarTextBox','RichTextBox','FlowLayoutPanel','Panel','CheckedListBox')
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue($Root)
    while ($queue.Count -gt 0) {
        $ctrl = $queue.Dequeue()
        if ($ctrl.IsHandleCreated -and ($types -contains $ctrl.GetType().Name)) {
            [DarkMode]::ApplyControl($ctrl.Handle, $Dark)
        }
        foreach ($child in $ctrl.Controls) { $queue.Enqueue($child) }
    }
}

#region -- START MENU SHORTCUT (ADS-embedded icon) -

Update-LoadingPopup 55 "Loading..."

# Multi-size Icon from full ICO byte array (supports all DPI scaling levels)
$taskIconStream = New-Object System.IO.MemoryStream(,$script:AppIcoBytes)
$taskIcon       = New-Object System.Drawing.Icon($taskIconStream)

# -- Shortcuterie's own shortcut in the Start Menu --
# Written at the start, for the icon and the pin of the window, and removed at the end unless Kept or pinned
function Get-OwnDescription {
    param([bool]$Kept)
    return "$($script:AppName)$(if ($Kept) { ' [UserPinned]' })"
}
function Save-StartMenuShortcut {
    param([bool]$Kept)
    if (Test-StringEmpty $batFile) { return }
    $path = [IO.Path]::Combine($script:StartMenuDir, $script:LnkName)
    $stageDirectory = $null
    try {
        $stageDirectory = New-StagingDirectory
        $staged = [IO.Path]::Combine($stageDirectory, $script:LnkName)
        [ShortcutHelper]::Create($staged, (New-Object ShortcutData -Property @{
            TargetPath  = $script:StartMenuTarget
            AppId       = $script:AppId
            Description = Get-OwnDescription $Kept }))
        Remove-OldIconStream (Write-ShortcutFile $staged $script:AppIcoBytes $path)
        $script:UserPinnedStartMenu = $Kept
        Write-Log "Start Menu shortcut written ($(if ($Kept) { 'kept' } else { 'temporary' }))"
    }
    catch { Write-Log "Failed to write the Start Menu shortcut : $($_.Exception.Message)" -Level Warning }
    finally { Remove-StagingDirectory $stageDirectory }
}

# -- The Shortcuterie script of a path : its version, or $null when there is none to read --
function Get-ScriptVersion {
    param([string]$Path)
    try {
        if ([UpdateHelper]::IsFileThere($Path, 2000) -and [IO.File]::ReadAllText($Path) -match "AppName\s+= `"$($script:AppName)`"\s+\`$script:Version\s+= \[version\]`"([\d.]+)`"") { return [version]$Matches[1] }
    } catch {}
    return $null
}
# -- Put a version of the script in the place of another one, which stays when that fails --
function Set-ScriptFile {
    param([string]$Path, [byte[]]$Content)
    $new = "$Path.$PID.new"
    $old = "$Path.$PID.old"
    try {
        [IO.File]::WriteAllBytes($new, $Content)
        [IO.File]::SetAttributes($Path, [IO.FileAttributes]::Normal)
        [IO.File]::Replace($new, $Path, $old)
    }
    finally {
        if ([IO.File]::Exists($old) -and -not [IO.File]::Exists($Path)) { [IO.File]::Move($old, $Path) }
        foreach ($file in @($new, $old)) { try { [IO.File]::Delete($file) } catch {} }
    }
}
# -- Make the copy a shortcut opens this version, when it is an older one --
# False when the shortcut cannot go on with it : it is gone, out of reach, or cannot be written
function Update-ScriptCopy {
    param([string]$Path)
    if ($Path -eq $batFile) { return $true }
    $version = Get-ScriptVersion $Path
    if ($null -eq $version) { Write-Log "No $($script:AppName) to open at $Path" -Level Warning; return $false }
    if ($version -ge $script:Version) { return $true }
    # Before 1.6, cmd.exe reads on in the file when its window closes : that copy waits for the end of this one
    if ($version -lt [version]'1.6' -and @(Get-Process powershell, pwsh -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowTitle -eq "$($script:AppName) v$version" }).Count) {
        $script:CopyWaits = $true
        return $true
    }
    try { Set-ScriptFile $Path ([IO.File]::ReadAllBytes($batFile)); Write-Log "Version $version updated : $Path"; return $true }
    catch { Write-Log "Version $version cannot be updated : $Path : $($_.Exception.GetBaseException().Message)" -Level Warning; return $false }
}
# -- Shortcuterie's own shortcuts, in the Start Menu and in the taskbar, open this version or a later one --
# Each keeps the copy it opens, updated, and opens this script when it cannot
function Update-OwnShortcuts {
    $script:CopyWaits = $false
    $script:StartMenuTarget = $batFile
    $description  = ''
    $startMenuLnk = [IO.Path]::Combine($script:StartMenuDir, $script:LnkName)
    if ([IO.File]::Exists($startMenuLnk)) {
        try { $description = [ShortcutHelper]::GetDescription($startMenuLnk); $script:StartMenuTarget = [ShortcutHelper]::GetTargetPath($startMenuLnk) } catch {}
    }
    $script:UserPinnedStartMenu = $description.Contains('[UserPinned]')
    if (-not (Update-ScriptCopy $script:StartMenuTarget)) { $script:StartMenuTarget = $batFile; $description = '' }
    if ($description -ne (Get-OwnDescription $script:UserPinnedStartMenu)) { Save-StartMenuShortcut $script:UserPinnedStartMenu }
    $pinnedLnk = [IO.Path]::Combine($script:TaskbarPinDir, $script:LnkName)
    if (-not [IO.File]::Exists($pinnedLnk) -or -not (Test-TaskbarPin $pinnedLnk $script:AppId $false)) { return }
    try { if (-not (Update-ScriptCopy ([ShortcutHelper]::GetTargetPath($pinnedLnk)))) { Invoke-TaskbarPin $startMenuLnk $script:AppIcoBytes $true } }
    catch { Write-Log "The taskbar pin of $($script:AppName) was left as it is : $($_.Exception.Message)" -Level Warning }
}
Update-OwnShortcuts

#region -- MAIN FORM -

Update-LoadingPopup 60 "Loading..."

$titleBarHeight = 34

$form = New-Object CustomForm
$form.SuspendLayout()
$form.AutoScaleDimensions = New-Object System.Drawing.SizeF(96,96)
$form.AutoScaleMode   = [System.Windows.Forms.AutoScaleMode]::DPI
$form.ShowInTaskbar   = $true
$form.Text            = "$($script:AppName) v$($script:Version)"
$form.FormBorderStyle = 'None'
$form.BackColor       = [System.Drawing.Color]::FromArgb(243, 243, 243)
$form.Icon            = $taskIcon
$form.ShowIcon        = $true
$form.StartPosition   = [System.Windows.Forms.FormStartPosition]::CenterScreen
$form.Font            = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Point)
$form.ClientSize      = New-Object System.Drawing.Size(840, 540)

# Subtle border (theme-aware)
$form.Add_Paint({
    param($s, $e)
    $pen = if ($script:IsDarkMode) { $script:FormBorderPenDark } else { $script:FormBorderPenLight }
    $e.Graphics.DrawRectangle($pen, 0, 0, $s.ClientSize.Width - 1, $s.ClientSize.Height - 1)
})

#region -- TITLE BAR -

$titleBar = gen $null "Win11TitleBar" "Dock=Top" "BackColor=240 240 240"
$titleBar.Height = $titleBarHeight

# Title bar icon with high-quality zoom (DPI-aware via custom paint)
$iconBox = gen $titleBar "PictureBox" 8 ([int](($titleBarHeight-20)/2)) 20 20 "SizeMode=Normal" "BackColor=240 240 240"
$iconBox.Tag = $iconImage
$iconBox.Add_Paint($script:ImagePaintHandler)
Enable-HitTestPassThrough $iconBox

# Title label (explicit font : leaf control)
$titleLabel = gen $titleBar "Label" "$($script:AppName) v$($script:Version)" 34 0 145 $titleBarHeight "ForeColor=30 30 30" "Font=Arial, 10, Bold" "BackColor=240 240 240" "TextAlign=MiddleLeft"
Enable-HitTestPassThrough $titleLabel

# Looked up by name : listing every installed font takes about 50 ms
$script:HasMDL2 = $false
try { $mdl2Family = New-Object System.Drawing.FontFamily('Segoe MDL2 Assets'); $script:HasMDL2 = $true; $mdl2Family.Dispose() } catch {}

# Window buttons (Dock=Right : first added = rightmost)
$btnMinimize = gen $titleBar "TitleBarButton" $(if($script:HasMDL2){[string][char]0xE921}else{[string][char]0x2015}) "Dock=Right" "Font=$(if($script:HasMDL2){'Segoe MDL2 Assets, 10'}else{'Arial, 10'})"
$btnMinimize.Add_Click({ $form.WindowState = 'Minimized' })

$btnClose = gen $titleBar "TitleBarButton" "r" "Dock=Right" "IsCloseButton=$true" "Font=Marlett, 10"
$btnClose.Add_Click({ $form.Close() })

$titleBar.Controls.AddRange(@($iconBox, $titleLabel))

# Console toggle (explicit font : leaf control)
$chkConsole = gen $titleBar "ScalingCheckBox" "Show console" 0 ([int](($titleBarHeight-18)/2)) 101 18 "Font=Arial, 8" "BackColor=240 240 240" "FlatStyle=Flat" "Anchor=Top,Right"
$chkConsole.Location = New-Object System.Drawing.Point(($btnMinimize.Left - $chkConsole.Width - 8), $chkConsole.Location.Y)
$chkConsole.Add_CheckedChanged({
    $h = [NativeMethods]::GetConsoleWindow()
    if ($h -ne [IntPtr]::Zero) {
        if ($this.Checked) { [NativeMethods]::ShowWindow($h, [NativeMethods]::SW_SHOW) | Out-Null }
        else               { [NativeMethods]::ShowWindow($h, [NativeMethods]::SW_HIDE) | Out-Null }
    }
})
$chkConsole.BringToFront()

# Dark mode toggle (explicit font : leaf control)
$chkDarkMode = gen $titleBar "ScalingCheckBox" "Dark mode" 0 ([int](($titleBarHeight-18)/2)) 85 18 "Font=Arial, 8" "BackColor=240 240 240" "FlatStyle=Flat" "Anchor=Top,Right"
$chkDarkMode.Location = New-Object System.Drawing.Point(($chkConsole.Left - $chkDarkMode.Width - 4), $chkDarkMode.Location.Y)
$chkDarkMode.BringToFront()

# Reset button
$btnReset = gen $titleBar "TitleBarButton" $(if($script:HasMDL2){[string][char]0xE72C}else{[string][char]0x21BB}) "Dock=None" "Font=$(if($script:HasMDL2){'Segoe MDL2 Assets, 8'}else{'Arial, 10'})"
$btnReset.Size = New-Object System.Drawing.Size(36, 20)
$btnReset.Location = New-Object System.Drawing.Point(($titleLabel.Right + 6), 8)
$script:ToolTip = New-Object System.Windows.Forms.ToolTip
$script:ToolTip.SetToolTip($btnReset, "Reset all fields")
$btnReset.Add_Click({
    $script:SuppressAutoFill      = $true
    $script:SuppressPreviewUpdate = $true
    $script:SuppressTargetSplit   = $true
    try {
        foreach ($box in @($textTarget, $textArgs, $textWorkDir, $textDescription, $textAumid, $textLnkPath, $iconPathTextbox, $TextboxIcon_Base64)) { $box.Text = '' }
        $labelLnkInfo.Text = ''
        $radioIcon_TargetDefault.Checked = $true
        $radioEmbedIcon.Checked   = $true
        $script:CurrentIconIndex  = 0
        $script:ArgsFromAutoSplit = $false
        $script:DeclinedSplitText = $null
        $script:SavedFields       = ''
        $script:LastPinnedFile    = ''
        Set-AdminBox $false
    }
    finally {
        $script:SuppressAutoFill      = $false
        $script:SuppressPreviewUpdate = $false
        $script:SuppressTargetSplit   = $false
        Update-IconPreview
        Update-CreateButtonState
    }
    Write-Log "Interface reset by user"
})

# -- A new version : GitHub is asked for the latest release once a day at most --
# Its answer, the tag of that release, stays in a file of the log folder, dated from then.
$script:ReleasePage = 'https://github.com/Freenitial/Shortcuterie/releases/latest'
$script:ReleaseFile = [IO.Path]::Combine($script:LogDir, 'latest-release.txt')
$script:NewVersion  = ''     # the one to tell of, '' for none

# The version a tag names ("v1.6"), '' unless it comes after this one
function Get-LaterVersion {
    param([string]$Tag)
    if ($Tag -notmatch '^v?(\d{1,5}(\.\d{1,5}){1,3})$') { return '' }
    $version = $Matches[1]
    $latest, $current = @($version, "$($script:Version)") | ForEach-Object { [version][string]::Join('.', "$_.0.0".Split('.'), 0, 4) }
    if ($latest -gt $current) { return $version }
    return ''
}
function Set-LatestRelease {
    param([string]$Tag)
    $script:NewVersion = Get-LaterVersion $Tag
    if ($script:NewVersion) { Write-Log "Version $($script:NewVersion) is available" }
    $btnAbout.Invalidate()
}
function Request-LatestRelease {
    $hours = ([DateTime]::UtcNow - [IO.File]::GetLastWriteTimeUtc($script:ReleaseFile)).TotalHours   # since 1601 without a file
    if ($hours -ge 0 -and $hours -lt 24) { return }
    [UpdateHelper]::AskTag($script:ReleasePage, "$($script:AppName)/$($script:Version)", $form, [Action[string]]{
        param($tag)
        try { [IO.File]::WriteAllText($script:ReleaseFile, $tag) } catch {}
        Set-LatestRelease $tag
    })
}

# -- The update itself : the signed file of the latest release takes the place of this script --
$script:ReleaseSigner = 'Leo Antonin Gillet'
$script:UpdateButton  = $null        # in the About window, while it is open
$script:IsUpdating    = $false
function Set-Updating {
    param([bool]$Updating)
    $script:IsUpdating = $Updating
    if ($null -eq $script:UpdateButton) { return }
    $script:UpdateButton.Text    = if ($Updating) { 'Updating...' } else { 'Update' }
    $script:UpdateButton.Enabled = -not $Updating
}
# Content : the downloaded file, or $null
function Install-Release {
    param([byte[]]$Content)
    $stageDirectory = $null
    try {
        if ($null -eq $Content) { throw 'The download did not succeed.' }
        $stageDirectory = New-StagingDirectory
        $file = [IO.Path]::Combine($stageDirectory, 'release.ps1')     # the name under which Windows reads its signature
        [IO.File]::WriteAllBytes($file, $Content)
        $signature = Get-AuthenticodeSignature $file
        if ($signature.Status -ne 'Valid' -or $signature.SignerCertificate.GetNameInfo('SimpleName', $false) -ne $script:ReleaseSigner) { throw 'The signature of the downloaded file could not be verified.' }
        if ((Get-LaterVersion "$(Get-ScriptVersion $file)") -eq '') { throw 'The downloaded file is not a later version.' }
        Set-ScriptFile $batFile $Content
        Write-Log "Version $($script:NewVersion) installed : $batFile"
        $script:Restarts = $true
        [System.Windows.Forms.Application]::Exit()
    }
    catch {
        Write-Log "Version $($script:NewVersion) was not installed : $($_.Exception.GetBaseException().Message)" -Level Error
        Set-Updating $false
        [void][System.Windows.Forms.MessageBox]::Show("Version $($script:NewVersion) could not be installed.`n`n$($_.Exception.GetBaseException().Message)`n`nIts page opens, to download it.", $script:AppName, [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Warning)
        Start-Process $script:ReleasePage
    }
    finally { if ($null -ne $stageDirectory) { Remove-StagingDirectory $stageDirectory } }
}

# About button (notch-style trapezoid)
$script:notchTopWidth    = 96
$script:notchBottomWidth = 64
$script:notchHeight      = 21

$btnAbout = gen $null "DoubleBufferedPanel" 0 0 $script:notchTopWidth $script:notchHeight "BackColor=228 228 228"
$btnAbout.Location = New-Object System.Drawing.Point(([int](($form.ClientSize.Width - $script:notchTopWidth) / 2)), 0)
$btnAbout.Cursor   = [System.Windows.Forms.Cursors]::Hand

$btnAbout.Add_Resize({
    $w = $this.Width
    $h = $this.Height
    $inset = [int](($w - ($w * $script:notchBottomWidth / $script:notchTopWidth)) / 2)
    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $path.AddPolygon([System.Drawing.Point[]]@(
        (New-Object System.Drawing.Point(0, 0)),
        (New-Object System.Drawing.Point($w, 0)),
        (New-Object System.Drawing.Point(($w - $inset), $h)),
        (New-Object System.Drawing.Point($inset, $h))
    ))
    if ($this.Region) { $this.Region.Dispose() }
    $this.Region = New-Object System.Drawing.Region($path)
    $path.Dispose()
})
$btnAbout.GetType().GetMethod('OnResize', [System.Reflection.BindingFlags]'NonPublic,Instance').Invoke($btnAbout, @([System.EventArgs]::Empty))

$btnAbout.Add_Paint({
    param($s, $e)
    try {
        $g = $e.Graphics
        $g.SmoothingMode     = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::ClearTypeGridFit
        $borderPen = New-Object System.Drawing.Pen((Get-ModeColor 70,70,70 180,180,180), 1)
        $ins = [int](($s.Width - ($s.Width * $script:notchBottomWidth / $script:notchTopWidth)) / 2)
        $g.DrawLine($borderPen, 0, 0, $ins, $s.Height-1)
        $g.DrawLine($borderPen, $ins, $s.Height-1, $s.Width-$ins, $s.Height-1)
        $g.DrawLine($borderPen, $s.Width-$ins, $s.Height-1, $s.Width, 0)
        $borderPen.Dispose()
        $sf = New-Object System.Drawing.StringFormat
        $sf.Alignment = $sf.LineAlignment = [System.Drawing.StringAlignment]::Center
        $aboutFontSize = 8.0
        if ($script:StartupDpiFactor -gt 0) { $aboutFontSize = 8.0 * $script:DPI_Factor / $script:StartupDpiFactor }
        $font = New-Object System.Drawing.Font("Arial", $aboutFontSize)
        $textBr = if ($script:IsDarkMode) { [System.Drawing.Brushes]::White } else { [System.Drawing.Brushes]::Black }
        $area = New-Object System.Drawing.RectangleF(0,1,$s.Width,$s.Height)
        if ($script:NewVersion) {
            # A dot after the text, at the middle of its letters; both are centered together
            $letters = [TextInk]::Measure("About", $font, $area, $sf, $g.TextRenderingHint, $s.Width, $s.Height)
            $size    = [int]($s.Height * 0.3)
            $size   += ($letters.Height - $size) % 2
            $gap     = [int]($s.Height * 0.25)
            $room    = $s.Width + 1 - $letters.Width - $size     # the right edge is drawn one pixel further than the left one
            $gap    += ($room - $gap) % 2
            $start   = ($room - $gap) / 2
            $area.X  = $start - $letters.X
            $dotBr   = New-Object System.Drawing.SolidBrush((Get-ModeColor 40,160,255 0,120,212))
            $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Half
            $g.FillEllipse($dotBr, ($start + $letters.Width + $gap), ($letters.Y + ($letters.Height - $size) / 2), $size, $size)
            $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::Default
            $dotBr.Dispose()
        }
        $g.DrawString("About", $font, $textBr, $area, $sf)
        $font.Dispose(); $sf.Dispose()
    }
    catch {
        Write-Log "About notch paint error : $($_.Exception.Message)" -Level Debug
    }
})

$btnAbout.Add_MouseEnter({ $this.BackColor = $script:AboutHoverColor;  $this.Invalidate() })
$btnAbout.Add_MouseLeave({ $this.BackColor = $script:AboutNormalColor; $this.Invalidate() })

$btnAbout.Add_Click({
    try {
        $bgCol = Get-ModeColor 45,45,48 243,243,243
        $fgCol = Get-ModeColor 255,255,255 0,0,0
        $hdrBg = Get-ModeColor 32,32,32 255,255,255
        $subFg = Get-ModeColor 170,170,170 120,120,120
        $edge  = Get-ModeColor 80,80,80 180,180,180
        $top = if ($script:NewVersion) { 130 } else { 90 }     # where the text starts, under the band of a new version
        $aboutForm = gen $null "CustomForm" "About" 0 0 380 ($top + 220) "StartPosition=CenterParent" 'MaximizeBox=$false' 'MinimizeBox=$false' 'FormBorderStyle=FixedDialog' "BackColor=$bgCol" "ForeColor=$fgCol"
        $aboutForm.SuspendLayout()
        $aboutForm.Font = New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Regular, [System.Drawing.GraphicsUnit]::Point)
        $aboutForm.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
        $aboutForm.ClientSize = New-Object System.Drawing.Size(380, ($top + 220))
        $headerPanel = gen $aboutForm "Panel" 0 0 380 90 "BackColor=$hdrBg"
        $headerIcon = gen $headerPanel "PictureBox" 20 13 64 64 "SizeMode=Normal"
        $headerIcon.Tag = $iconImage
        $headerIcon.Add_Paint($script:ImagePaintHandler)
        gen $headerPanel "Label" "$($script:AppName)" 94 12 0 0 "Font=Arial, 18, Bold" 'AutoSize=$true' "ForeColor=$fgCol" | Out-Null
        gen $headerPanel "Label" "v$($script:Version)" 94 48 0 0 "Font=Arial, 10" 'AutoSize=$true' "ForeColor=$subFg" | Out-Null
        $btnShowLogs = gen $headerPanel "Button" "Show logs" 160 56 75 26 "FlatStyle=Flat" "Font=Arial, 8" "AutoSize=$false" "BackColor=$bgCol" "ForeColor=$fgCol" "BorderColor=$edge" 'TabStop=$false'
        $btnShowLogs.Add_Click({ [void][System.Diagnostics.Process]::Start("explorer.exe", "`"$($script:LogDir)`"") })
        # Keep in Start Menu button
        $btnPinStart = gen $headerPanel "Button" "" 240 56 130 26 "FlatStyle=Flat" "Font=Arial, 8"  "AutoSize=$false" "BackColor=$bgCol" "ForeColor=$fgCol" "BorderColor=$edge" 'TabStop=$false'
        $btnPinStart.Text = if ($script:UserPinnedStartMenu) { [char]0x2714 + " Start Menu" } else { "Keep in Start Menu" }
        $btnPinStart.Add_Click({
            Save-StartMenuShortcut (-not $script:UserPinnedStartMenu)
            $this.Text = if ($script:UserPinnedStartMenu) { [char]0x2714 + " Start Menu" } else { "Keep in Start Menu" }
        })
        if ($script:NewVersion) {
            $newsBand = gen $aboutForm "Panel" 0 90 380 40 "BackColor=0 78 140"
            gen $newsBand "Label" "Version $($script:NewVersion) is available" 20 0 240 40 "TextAlign=MiddleLeft" "Font=Segoe UI, 9, Bold" "ForeColor=255 255 255" | Out-Null
            $script:UpdateButton = gen $newsBand "Button" "" 272 9 88 22 "FlatStyle=Flat" "BackColor=255 255 255" "ForeColor=0 78 140" "HoverColor=222 236 249" 'TabStop=$false'
            $script:UpdateButton.FlatAppearance.BorderSize = 0
            Set-Updating $script:IsUpdating
            $script:UpdateButton.Add_Click({
                Set-Updating $true
                [UpdateHelper]::Download("$($script:ReleasePage)/download/$($script:AppName).bat", "$($script:AppName)/$($script:Version)", $form, [Action[object]]{ param($content) Install-Release $content })
            })
        }
        $lblMadeBy = gen $aboutForm "Label" "Made by L$([char]0xE9)o Gillet - Freenitial" 20 ($top + 18) 0 0 "Font=Arial, 10" "AutoSize=$true" "ForeColor=$fgCol"
        $linkGitHub = gen $aboutForm "LinkLabel" "(GitHub)" ($lblMadeBy.Location.X + $lblMadeBy.PreferredWidth + 2) ($top + 18) 0 0 "Font=Arial, 10" "AutoSize=$true"
        $linkGitHub.LinkColor        = Get-ModeColor 100,180,255 0,102,204
        $linkGitHub.ActiveLinkColor  = Get-ModeColor 140,200,255 0,80,180
        $linkGitHub.VisitedLinkColor = $linkGitHub.LinkColor
        $linkGitHub.Add_LinkClicked({ Start-Process "https://github.com/Freenitial" })
        gen $aboutForm "Label" "Embeds icons directly into .lnk files via NTFS ADS." 20 ($top + 41) 0 0 "Font=Arial, 9" "AutoSize=$true" "ForeColor=$subFg" | Out-Null
        gen $aboutForm "Panel" "" 20 ($top + 70) 340 2 "BorderStyle=FixedSingle" | Out-Null
        gen $aboutForm "Label" "Changelog :" 20 ($top + 84) 0 0 "Font=Arial, 10, Bold" "AutoSize=$true" "ForeColor=$fgCol" | Out-Null
        $aboutFormText = @"
$([char]0x2022)  v1.6 : "Run as admin" box
          Updates itself from this window
          Pins shown next to another taskbar
          Order of the pins kept

$([char]0x2022)  v1.5 : Notepad, Calculator and Store apps pinned
          as the app they open
          Pin follows the fields, settings kept
          Web addresses open whole from their pin
          Sharper icons, many fixes

$([char]0x2022)  v1.4 : Pins of .cpl, scripts, documents and
          folders kept when updated
          .cpl targets bring their own icon
          PowerShell 7 support

$([char]0x2022)  v1.3 : Update existing pins and icons
          Taskbar pin fixes
          Faster start, many fixes

$([char]0x2022)  v1.2 : Fix pin already pinned

$([char]0x2022)  v1.1 : Live DPI rescaling - UI polish
          Taskbar pin improvements
          New Control Panels selector

$([char]0x2022)  v1.0 : Initial release
"@
        $changelogPanel = gen $aboutForm "Panel" "" 20 ($top + 105) ($aboutForm.ClientSize.Width - 40) 100 "AutoScroll=$true" "BackColor=$bgCol"
        $changelogLabel = gen $changelogPanel "Label" $aboutFormText 5 0 0 0 "Font=Consolas, 8" "AutoSize=$true" "ForeColor=$fgCol"
        $changelogLabel.MaximumSize = New-Object System.Drawing.Size(($changelogPanel.Width - 25), 0)
        $aboutForm.ResumeLayout($true)
        $aboutForm.Add_Shown({ Set-DarkScrollbars -Root $this -Dark $script:IsDarkMode })
        Show-ScaledDialog $aboutForm
        $script:UpdateButton = $null
    }
    catch { Write-Log "About dialog error : $($_.Exception.Message)" -Level Error }
})

$titleBar.Add_Resize({ $btnAbout.Location = New-Object System.Drawing.Point(([int](($titleBar.Width - $btnAbout.Width) / 2)), 0) })
$titleBar.Controls.Add($btnAbout)
$btnAbout.BringToFront()

$form.Controls.Add($titleBar)

#region -- LEFT PANEL : ICON SOURCE -

Update-LoadingPopup 70 "Loading..."

$panelLeft = gen $null "Panel" 10 ($titleBarHeight + 10) 385 ($form.ClientSize.Height - $titleBarHeight - 70) "Anchor=Top,Left,Bottom"

# GroupBox panel left
$groupIcon = gen $panelLeft "GroupBox" "Icon Source (optional)" "Dock=Fill"
$groupIcon.Add_Paint($script:GroupBoxPaintHandler)
$dr = $groupIcon.DisplayRectangle
$xLeft = $dr.X + $script:GroupPadding
$innerWidth = $dr.Width - ($script:GroupPadding * 2)

# Icon preview button (clickable for icon index selection)
$btnIconPreview = gen $groupIcon "Button" "" (([int](($innerWidth - 96) / 2) + $xLeft)) 22 96 96 "FlatStyle=Flat" "BackColor=230 230 230" "BorderColor=LightGray" "HoverColor=220 220 230"
$btnIconPreview.Padding = [System.Windows.Forms.Padding]::Empty
$btnIconPreview.TabStop = $false
$btnIconPreview.Add_GotFocus({ $form.ActiveControl = $null })
$btnIconPreview.Add_Paint({
    param($s, $e)
    try {
        $g = $e.Graphics
        Set-HighQuality $g
        # Draw centered preview image from Tag
        $previewBmp = $script:CurrentPreviewBitmap
        if ($null -ne $previewBmp) {
            $borderW = $s.FlatAppearance.BorderSize
            $innerW  = $s.Width  - ($borderW * 2)
            $innerH  = $s.Height - ($borderW * 2)
            # Center at natural size if smaller, scale down if larger
            if ($previewBmp.Width -lt $innerW -and $previewBmp.Height -lt $innerH) {
                $drawX = $borderW + [int](($innerW - $previewBmp.Width)  / 2)
                $drawY = $borderW + [int](($innerH - $previewBmp.Height) / 2)
                $g.DrawImage($previewBmp, $drawX, $drawY, $previewBmp.Width, $previewBmp.Height)
            }
            else {
                $scaleX = $innerW / [double]$previewBmp.Width
                $scaleY = $innerH / [double]$previewBmp.Height
                $scale  = [Math]::Min($scaleX, $scaleY)
                $drawW  = [int]($previewBmp.Width  * $scale)
                $drawH  = [int]($previewBmp.Height * $scale)
                $drawX  = $borderW + [int](($innerW - $drawW) / 2)
                $drawY  = $borderW + [int](($innerH - $drawH) / 2)
                $g.DrawImage($previewBmp, $drawX, $drawY, $drawW, $drawH)
            }
        }
        # Dropdown triangle indicator
        if ($script:CurrentExeIconCount -gt 1 -and $radioIcon_AnyFile.Checked) {
            $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
            $triSize = 6
            $triX = $s.Width - $triSize * 2 - 4
            $triY = $s.Height - $triSize - 4
            $brush = New-Object System.Drawing.SolidBrush((Get-ModeColor 180,180,180 80,80,80))
            $points = [System.Drawing.Point[]]@(
                (New-Object System.Drawing.Point($triX, $triY)),
                (New-Object System.Drawing.Point(($triX + $triSize * 2), $triY)),
                (New-Object System.Drawing.Point(($triX + $triSize), ($triY + $triSize)))
            )
            $g.FillPolygon($brush, $points)
            $brush.Dispose()
        }
    }
    catch {
        Write-Log "IconPreview paint error : $($_.Exception.Message)" -Level Debug
    }
})
# Icon index context menu
$script:IconIndexMenu = New-Object System.Windows.Forms.ContextMenuStrip
$script:IconIndexMenu.ImageScalingSize = New-Object System.Drawing.Size(32, 32)
$script:IconIndexMenu.Add_Opening({ Build-IconIndexMenuItems })
$btnIconPreview.Add_Click({
    if (-not $radioIcon_AnyFile.Checked) { return }
    if ($script:CurrentExeIconCount -le 1) { return }
    Build-IconIndexMenuItems
    if ($script:IconIndexMenu.Items.Count -eq 0) { return }
    $script:IconIndexMenu.Show($this, (New-Object System.Drawing.Point(0, $this.Height)))
})
$labelPreviewIconInfo = gen $groupIcon "Label" "No icon" $xLeft 122 $innerWidth 18 "TextAlign=MiddleCenter" "Anchor=Top,Left,Right"

# Icon source radio buttons
$labelIconSource = gen $groupIcon "Label" "Get icon from :" $xLeft 149 95 20 "Font=Segoe UI, 9, Bold"
$radioIcon_TargetDefault = gen $groupIcon "ScalingRadioButton" "Target" ($xLeft + 100) 148 66 22 "Checked=$true"
$radioIcon_AnyFile = gen $groupIcon "ScalingRadioButton" "Any file" ($xLeft + 170) 148 68 22
$radioIcon_Base64 = gen $groupIcon "ScalingRadioButton" "Base64" ($xLeft + 248) 148 65 22

# Target Default explanation label (visible by default since Target Default is the default radio)
$labelTargetDefaultInfo = gen $groupIcon "Label" "No custom icon. Windows will assign the default icon`nbased on the target type, same as a normal shortcut`ncreated from Explorer." $xLeft 176 $innerWidth 44 "Font=Segoe UI, 8.25"

# File path textbox + browse button (hidden by default, Target Default is selected)
$btnBrowseIcon = gen $groupIcon "Button" "Browse..." ($xLeft + $innerWidth - 80) 176 80 20 "Anchor=Top,Right" "Visible=$false"
$iconPathTextbox = gen $groupIcon "TextBox" $xLeft 176 ($innerWidth - 90) 20 "Anchor=Top,Left,Right" "Visible=$false"

# visible in File mode (hidden by default, Target Default is selected)
$labelDropHint = gen $groupIcon "Label" "You can also drag && drop any file onto this window" $xLeft 210 $innerWidth 20 "TextAlign=TopCenter" "Anchor=Top,Left,Right" "Visible=$false"
$panelIconMethod = gen $groupIcon "Panel" $xLeft 250 $innerWidth 170 "Anchor=Top,Left,Right" "Visible=$false"
$labelIconMethod = gen $panelIconMethod "Label" "Icon reference :" 0 0 $innerWidth 18 "Font=Segoe UI, 9, Bold"
$radioEmbedIcon = gen $panelIconMethod "ScalingRadioButton" "Embed icon (ADS injection)" 0 30 $innerWidth 22 "Checked=$true"
$labelEmbedInfo = gen $panelIconMethod "Label" "Icon stored inside the .lnk via NTFS Alternate Data Streams.`nIcon lost if shortcut is copied to a non-NTFS drive.`nE.g. USB FAT32, exFAT, cloud..." 0 54 $innerWidth 44 "Font=Segoe UI, 8.25"
$radioStandardIcon = gen $panelIconMethod "ScalingRadioButton" "Standard path" 0 110 $innerWidth 22
$labelStandardInfo = gen $panelIconMethod "Label" "Shortcut points to an existing .ico / .exe / .dll on disk.`nIcon breaks if the referenced file is moved or deleted." 0 134 $innerWidth 44 "Font=Segoe UI, 8.25"

# Base64 textbox
$base64Top = 176
$base64Height = $dr.Y + $dr.Height - $base64Top - $script:GroupPadding
$TextboxIcon_Base64 = gen $groupIcon "TwoBarTextBox" $xLeft $base64Top $innerWidth $base64Height "Multiline=$true" "ScrollBars=Both" "WordWrap=$false" "Font=Consolas, 8" "Anchor=Top,Left,Bottom,Right" "Visible=$false" "MaxLength=0"
$TextboxIcon_Base64.Add_GotFocus({ $this.SelectAll() })
$TextboxIcon_Base64.Add_Click({ $this.SelectAll() })

$form.Controls.Add($panelLeft)

$panelRight = gen $null "Panel" 405 ($titleBarHeight + 10) ($form.ClientSize.Width - 415) ($form.ClientSize.Height - $titleBarHeight - 70) "Anchor=Top,Left,Bottom,Right"

# GroupBox panel right
$groupShortcut = gen $panelRight "GroupBox" "Shortcut Configuration" "Dock=Fill"
$groupShortcut.Add_Paint($script:GroupBoxPaintHandler)
$drR = $groupShortcut.DisplayRectangle
$xLeftR = $drR.X + $script:GroupPadding
$innerWidthR = $drR.Width - ($script:GroupPadding * 2)

# Target path
$labelTarget = gen $groupShortcut "Label" "Target (executable, file, folder, or command) :" $xLeftR 23 250 18  "AutoSize=$true"
$labelTargetLen = gen $groupShortcut "Label" "0 / $($script:MaxTargetPath)" ($xLeftR + 246) 25 ($innerWidthR - 290) 18 "TextAlign=TopRight" "Font=Segoe UI, 7.5" "Anchor=Top,Left,Right" "AutoSize=$true"
$btnBrowseTarget = gen $groupShortcut "Button" "Browse..." ($xLeftR + $innerWidthR - 70) 45 70 20 "Anchor=Top,Right"
$btnControlPanel = gen $groupShortcut "Button" "Control Panel" ($xLeftR + $innerWidthR - 166) 45 88 20 "Anchor=Top,Right"
$textTarget = gen $groupShortcut "TextBox" $xLeftR 45 ($innerWidthR - 174) 20 "Anchor=Top,Left,Right"
$chkAdmin = gen $groupShortcut "ScalingCheckBox" "Run as admin" ($xLeftR + $innerWidthR - 96) 22 96 18 "Font=Segoe UI, 8.25" "Enabled=$false" "Anchor=Top,Right"
$labelTargetLen.BringToFront()   # its margin is over that of the label before it
# The counter comes right after the colon, which Windows draws at a place of its own at each scale
function Set-CounterPlace {
    $area    = New-Object System.Drawing.RectangleF(0, 0, $labelTarget.Width, $labelTarget.Height)
    $letters = [TextInk]::Measure($labelTarget.Text, $labelTarget.Font, $area, (New-Object System.Drawing.StringFormat), 'SystemDefault', $labelTarget.Width, $labelTarget.Height)
    $labelTargetLen.Left = $labelTarget.Left + $letters.Right
}

# Arguments
$labelArgs = gen $groupShortcut "Label" "Arguments (optional) :" $xLeftR 78 150 18 "AutoSize=$true"
$labelArgsHelp = gen $groupShortcut "Label" "Limits : 8,191 (cmd.exe) | 32,767 (CreateProcess)" ($xLeftR + 150) 80 ($innerWidthR - 150) 18 "Font=Segoe UI, 7.5" "TextAlign=TopRight" "Anchor=Top,Left,Right"
# Explicit font on multiline TextBox
$textArgs = gen $groupShortcut "TextBox" $xLeftR 100 $innerWidthR 68 "Multiline=$true" "ScrollBars=Vertical" "WordWrap=$true" "Font=Segoe UI, 9" "Anchor=Top,Left,Right" "MaxLength=0"
$labelArgsLen = gen $groupShortcut "Label" "Max length : 0 / $($script:MaxArgsCreateProcess)" $xLeftR 171 $innerWidthR 17 "TextAlign=TopRight" "Anchor=Top,Left,Right"
$labelExplorerWarn = gen $labelArgsLen "Label" "" "Dock=Fill" "Font=Segoe UI, 7.5" "TextAlign=MiddleLeft" "BackColor=Transparent"

# Working directory
$labelWorkDir = gen $groupShortcut "Label" "Working directory (optional) :" $xLeftR 196 $innerWidthR 18 "AutoSize=$true"
$btnBrowseWorkDir = gen $groupShortcut "Button" "Browse..." ($xLeftR + $innerWidthR - 70) 217 70 20 "Anchor=Top,Right"
# A shortcut keeps at most 259 characters of working directory and 260 of description
$textWorkDir = gen $groupShortcut "TextBox" $xLeftR 217 ($innerWidthR - 80) 20 "Anchor=Top,Left,Right" "MaxLength=259"

# Description
$labelDescription = gen $groupShortcut "Label" "Comment / Description (optional) :" $xLeftR 250 $innerWidthR 18 "AutoSize=$true"
$textDescription = gen $groupShortcut "TextBox" $xLeftR 272 $innerWidthR 20 "Anchor=Top,Left,Right" "MaxLength=260"

# AUMID
$labelAumid = gen $groupShortcut "Label" "AUMID (optional) :" $xLeftR 305 150 18 "AutoSize=$true"
$labelAumidHelp = gen $groupShortcut "Label" "Give a name to FORCE UNIQUE TASKBAR GROUP" ($xLeftR + 100) 307 ($innerWidthR - 100) 18 "Font=Segoe UI, 7.5" "TextAlign=TopRight" "Anchor=Top,Left,Right"
$textAumid = gen $groupShortcut "HintTextBox" $xLeftR 327 $innerWidthR 20 "Anchor=Top,Left,Right" "MaxLength=128"
$textAumid.Hint = "Letters, digits, . - _ ! - 128 chars max. e.g. 'MyApp.MyCompany.1'"

# Shortcut location (.lnk)
$labelLnkPath = gen $groupShortcut "Label" "Shortcut location (.lnk) :" $xLeftR 360 $innerWidthR 18 "Anchor=Top,Left,Right"
$btnBrowseLnk = gen $groupShortcut "Button" "Browse..." ($xLeftR + $innerWidthR - 70) 380 70 20 "Anchor=Top,Right"
$textLnkPath = gen $groupShortcut "TextBox" $xLeftR 380 ($innerWidthR - 80) 20 "Anchor=Top,Left,Right"
$labelLnkInfo = gen $groupShortcut "Label" "" $xLeftR 406 $innerWidthR 18 "Font=Segoe UI, 7.5" "Anchor=Top,Left,Right"

# Create / Pin / Test buttons
$btnPinWidth    = 140
$btnGap         = 6
$fullBtnWidth   = $form.ClientSize.Width - 20
$btnCreateWidth = $fullBtnWidth - $btnPinWidth - $btnGap
$btnRowTop      = $form.ClientSize.Height - 50
$btnCreate = gen $form "Button" "Create Shortcut" 10 $btnRowTop $btnCreateWidth 40 "Font=Segoe UI Semibold, 11" "Enabled=$false" "Anchor=Bottom,Left,Right"
$btnPin    = gen $form "Button" "Pin to Taskbar" (10 + $btnCreateWidth + $btnGap) $btnRowTop $btnPinWidth 40 "Font=Segoe UI Semibold, 11" "Enabled=$false" "Anchor=Bottom,Right"
$btnPin.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat

$form.Controls.Add($panelRight)

#region -- SET-THEME FUNCTION -

Update-LoadingPopup 80 "Loading..."

function Set-Theme {
    param([bool]$IsDark)
    $script:IsDarkMode = $IsDark
    $back     = Get-ModeColor 45,45,48 243,243,243
    $fore     = Get-ModeColor 255,255,255 30,30,30
    $dim      = Get-ModeColor 160,160,160 100,100,100
    $border   = Get-ModeColor 80,80,80 200,200,200
    $field    = Get-ModeColor 55,55,55 255,255,255
    $button   = Get-ModeColor 60,60,60 240,240,240
    $titleBack  = Get-ModeColor 32,32,32 240,240,240
    $titleHover = Get-ModeColor 55,55,55 218,218,218
    $script:AboutNormalColor = Get-ModeColor 50,50,50 228,228,228
    $script:AboutHoverColor  = Get-ModeColor 65,65,65 210,210,210
    # GroupBox border pen (disposed and recreated on theme switch)
    $script:GroupBoxBorderPen.Dispose()
    $script:GroupBoxBorderPen = New-Object System.Drawing.Pen($(if ($IsDark) { [System.Drawing.Color]::FromArgb(50,90,120) } else { [System.Drawing.SystemColors]::ControlDark }))
    $form.SuspendLayout()
    $form.BackColor = $back
    $form.ForeColor = $fore
    # Title bar
    foreach ($control in @($titleBar, $titleLabel, $iconBox, $chkConsole, $chkDarkMode)) { $control.BackColor = $titleBack; $control.ForeColor = $fore }
    foreach ($btn in @($btnMinimize, $btnClose, $btnReset)) {
        $btn.NormalBack = $titleBack; $btn.NormalFore = $fore; $btn.HoverBack = $titleHover
        $btn.BackColor  = $titleBack; $btn.ForeColor  = $fore
    }
    $btnAbout.BackColor = $script:AboutNormalColor
    # Panels and group boxes
    foreach ($control in @($panelLeft, $panelRight, $panelIconMethod, $groupIcon, $groupShortcut)) { $control.BackColor = $back }
    foreach ($control in @($groupIcon, $groupShortcut, $labelIconSource, $labelIconMethod, $chkAdmin,
                           $radioIcon_TargetDefault, $radioIcon_Base64, $radioIcon_AnyFile, $radioEmbedIcon, $radioStandardIcon)) { $control.ForeColor = $fore }
    $btnIconPreview.BackColor = Get-ModeColor 25,25,25 230,230,230
    $btnIconPreview.FlatAppearance.BorderColor = $border
    Update-IconPreview
    # Labels
    foreach ($label in @($labelPreviewIconInfo, $labelTarget, $labelArgsLen, $labelLnkPath, $labelArgsHelp, $labelTargetLen, $labelDropHint,
                         $labelLnkInfo, $labelExplorerWarn, $labelEmbedInfo, $labelStandardInfo, $labelTargetDefaultInfo)) { $label.ForeColor = $dim }
    Update-FieldLabels
    foreach ($box in @($TextboxIcon_Base64, $iconPathTextbox, $textTarget, $textArgs, $textLnkPath, $textWorkDir, $textDescription, $textAumid)) { $box.BackColor = $field; $box.ForeColor = $fore }
    # Hint lighter than the dim labels, still readable on the field
    $textAumid.HintColor = Get-ModeColor 125,125,125 150,150,150
    # Buttons (Update-CreateButtonState gives the Create button its colours)
    foreach ($btn in @($btnBrowseIcon, $btnBrowseTarget, $btnBrowseLnk, $btnBrowseWorkDir, $btnControlPanel, $btnPin, $btnCreate)) {
        $btn.BackColor = $button; $btn.ForeColor = $fore
        $btn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btn.FlatAppearance.BorderColor = $border
        $btn.FlatAppearance.BorderSize = 1
    }
    $btnCreate.FlatAppearance.BorderColor = [System.Drawing.Color]::FromArgb(0,120,212)
    Update-TargetLength
    Update-ArgsLength
    Update-CreateButtonState
    # Dark scrollbars
    if ($form.IsHandleCreated) {
        Set-DarkScrollbars -Root $form -Dark $IsDark
        [DarkMode]::ApplyWindowFrame($form.Handle, $IsDark)
    }
    $form.ResumeLayout($true)
    $form.Invalidate($true)
    Write-Log "Theme applied : $(if ($IsDark) {'Dark'} else {'Light'})" -Level Debug
}

$chkDarkMode.Add_CheckedChanged({ Set-Theme $chkDarkMode.Checked })

#region -- EVENT HANDLERS -

Update-LoadingPopup 85 "Loading..."

# Drop zone highlight paint (yellow borders around active drop zone)
$groupShortcut.Add_Paint({
    param($s, $e)
    if ($null -eq $script:ActiveDropZone -or $script:ActiveDropZone -eq 'icon') { return }
    $pad = 4
    $rect = $null
    switch ($script:ActiveDropZone) {
        'target' {
            $top = $labelTarget.Top - $pad
            $bot = $labelArgs.Top - $pad
            $rect = New-Object System.Drawing.Rectangle(($xLeftR - $pad), $top, ($innerWidthR + $pad * 2), ($bot - $top))
        }
        'workdir' {
            $top = $labelWorkDir.Top - $pad
            $bot = $labelDescription.Top - $pad
            $rect = New-Object System.Drawing.Rectangle(($xLeftR - $pad), $top, ($innerWidthR + $pad * 2), ($bot - $top))
        }
        'lnk' {
            $top = $labelLnkPath.Top - $pad
            $bot = $labelLnkInfo.Top + $labelLnkInfo.Height + $pad
            $rect = New-Object System.Drawing.Rectangle(($xLeftR - $pad), $top, ($innerWidthR + $pad * 2), ($bot - $top))
        }
    }
    if ($null -ne $rect) { $e.Graphics.DrawRectangle($script:DropZonePen, $rect) }
})

# Drop zone highlight paint for icon group
$groupIcon.Add_Paint({
    param($s, $e)
    if ($script:ActiveDropZone -ne 'icon') { return }
    $e.Graphics.DrawRectangle($script:DropZonePen, 0, 0, ($s.Width - 1), ($s.Height - 1))
})

# Radio button toggle
# Shared visibility updater for icon source radio buttons
function Update-IconSourceVisibility {
    $isTargetDefault = $radioIcon_TargetDefault.Checked
    $isBase64 = $radioIcon_Base64.Checked
    $isAnyFile = $radioIcon_AnyFile.Checked
    $labelTargetDefaultInfo.Visible = $isTargetDefault
    $TextboxIcon_Base64.Visible = $isBase64
    $iconPathTextbox.Visible = $isAnyFile
    $btnBrowseIcon.Visible = $isAnyFile
    $labelDropHint.Visible = $isAnyFile
    $panelIconMethod.Visible = $isAnyFile
    if ($isBase64 -and $TextboxIcon_Base64.IsHandleCreated) {
        [DarkMode]::ApplyControl($TextboxIcon_Base64.Handle, $script:IsDarkMode)
    }
    $modeName = if ($isTargetDefault) {'Target (Default)'} elseif ($isBase64) {'Base64'} else {'File'}
    Write-Log "Icon source mode : $modeName" -Level Debug
    Update-IconPreview
    Update-NtfsWarning
}

$script:IconRadioChangedHandler = {
    if (-not $this.Checked) { return }
    $ownCursor = -not $form.UseWaitCursor
    if ($ownCursor) { [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::WaitCursor }
    # Auto-fill icon path from target when switching to Any File with empty icon path
    if ($this -eq $radioIcon_AnyFile -and (Test-StringEmpty (Get-CleanInput $iconPathTextbox.Text))) {
        if (-not $script:IsShellTarget -and -not $script:IsUrlTarget) {
            $targetPath = Get-CleanInput $textTarget.Text
            if (-not (Test-StringEmpty $targetPath) -and [IO.File]::Exists($targetPath)) {
                $iconPathTextbox.Text = $targetPath
            }
        }
    }
    Update-IconSourceVisibility
    if ($ownCursor) { [System.Windows.Forms.Cursor]::Current = [System.Windows.Forms.Cursors]::Default }
}
$radioIcon_TargetDefault.Add_CheckedChanged($script:IconRadioChangedHandler)
$radioIcon_AnyFile.Add_CheckedChanged($script:IconRadioChangedHandler)
$radioIcon_Base64.Add_CheckedChanged($script:IconRadioChangedHandler)

$TextboxIcon_Base64.Add_TextChanged({
    if ($script:SuppressPreviewUpdate) { return }
    $script:Base64DebounceTimer.Stop()
    $script:Base64DebounceTimer.Start()
})

# File path text changed
$iconPathTextbox.Add_TextChanged({
    # Only reset index to 0 when the user manually changes the path
    if (-not $script:SuppressAutoFill) {
        $script:CurrentIconIndex = 0
    }
    $filePath = Get-CleanInput $iconPathTextbox.Text
    if (-not (Test-StringEmpty $filePath)) {
        $ext = [System.IO.Path]::GetExtension($filePath).ToLower()
        $canUseStandard = ($script:StandardIconExt -contains $ext)
        $radioStandardIcon.Enabled = $canUseStandard
        if ($canUseStandard) {
            $radioStandardIcon.Checked = $true
        }
        elseif ($radioStandardIcon.Checked) {
            $radioEmbedIcon.Checked = $true
        }
    }
    else {
        $radioStandardIcon.Enabled = $true
    }
    Update-IconPreview
    Update-NtfsWarning
})

$radioEmbedIcon.Add_CheckedChanged({
    Write-Log "Icon method : $(if ($this.Checked) {'Embed (ADS)'} else {'Standard'})" -Level Debug
    Update-NtfsWarning
    Request-CreateButtonUpdate
})

# Browse for icon source file
$btnBrowseIcon.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title = "Select any file to extract icon"
    $ofd.Filter = "All supported|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico;*.tiff;*.exe;*.dll;*.ocx;*.cpl;*.scr|Images|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.ico;*.tiff|Executables|*.exe;*.dll;*.ocx;*.cpl;*.scr|All files|*.*"
    if ($ofd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $iconPathTextbox.Text = $ofd.FileName
        Write-Log "Icon source file selected : $($ofd.FileName)"
    }
    $ofd.Dispose()
})

# -- Control Panel picker --
# Lists the .cpl and .msc files of Windows (icon, name, description) with a search box. Apply does what
# dropping the file on the target does. Its state is in $script: variables, which the handlers see
# (those made with GetNewClosure cannot reach the script's functions under this host's launch model).
function Get-ControlPanelItems {
    $items = New-Object System.Collections.ArrayList
    foreach ($pattern in @("*.cpl", "*.msc")) {
        foreach ($path in [IO.Directory]::GetFiles([Environment]::SystemDirectory, $pattern)) {
            $description = ''; $icon = $null
            try { $description = ([string][System.Diagnostics.FileVersionInfo]::GetVersionInfo($path).FileDescription).Trim() } catch {}
            try { $ico = [System.Drawing.Icon]::ExtractAssociatedIcon($path); $icon = $ico.ToBitmap(); $ico.Dispose() } catch {}
            [void]$items.Add((New-Object PSObject -Property @{ Path = $path; Name = [IO.Path]::GetFileName($path); Description = $description; Icon = $icon }))
        }
    }
    return @($items | Sort-Object Name)
}
function Update-CpList {
    param([string]$Filter)
    $Filter = $Filter.Trim()
    $script:CpList.BeginUpdate()
    $script:CpList.Items.Clear()
    for ($i = 0; $i -lt $script:CpItems.Count; $i++) {
        $item = $script:CpItems[$i]
        if ($item.Name.IndexOf($Filter, [StringComparison]::OrdinalIgnoreCase) -lt 0 -and $item.Description.IndexOf($Filter, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        $row = New-Object System.Windows.Forms.ListViewItem($item.Name)
        $row.Tag = $i
        [void]$row.SubItems.Add($item.Description)
        [void]$script:CpList.Items.Add($row)
    }
    $script:CpList.EndUpdate()
}
function Invoke-CpApply {
    if ($script:CpList.SelectedItems.Count -eq 0) { return }
    $path = $script:CpItems[$script:CpList.SelectedItems[0].Tag].Path
    $script:OpenDialog.Form.Close()
    Invoke-ZoneDrop $path 'target'
}
# The search box and the list as wide as the window, the buttons at its bottom
function Set-CpLayout {
    $scale  = $script:OpenDialog.Scale
    $width  = $script:OpenDialog.Form.ClientSize.Width
    $margin = [int](12 * $scale); $gap = [int](8 * $scale)
    $bottom = $script:OpenDialog.Form.ClientSize.Height - $margin - $script:CpApply.Height
    $script:CpSearch.SetBounds($margin, $margin, $width - 2 * $margin, $script:CpSearch.Height)
    $script:CpClose.Location = New-Object System.Drawing.Point($margin, $bottom)
    $script:CpApply.Location = New-Object System.Drawing.Point(($width - $margin - $script:CpApply.Width), $bottom)
    $top = $margin + $script:CpSearch.Height + $gap
    $script:CpList.SetBounds($margin, $top, $width - 2 * $margin, [Math]::Max(40, $bottom - $top - $gap))
}
function Show-ControlPanelPicker {
    # The files and their icons are read at the first opening only (about 0.5 s)
    if ($null -eq $script:CpItems) {
        Set-BusyCursor $true
        try { $script:CpItems = @(Get-ControlPanelItems) } finally { Set-BusyCursor $false }
    }
    $fore   = Get-ModeColor 255,255,255 0,0,0
    $field  = Get-ModeColor 30,30,30 255,255,255
    $border = Get-ModeColor 80,80,80 160,160,160
    $button = Get-ModeColor 60,60,63 225,225,225
    $dlg = New-Object CustomForm
    $dlg.SuspendLayout()
    $dlg.Text = "Control Panel  -  pick a .cpl / .msc"
    $dlg.FormBorderStyle = [System.Windows.Forms.FormBorderStyle]::FixedDialog
    $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.StartPosition = [System.Windows.Forms.FormStartPosition]::CenterParent
    $dlg.AutoScaleMode = [System.Windows.Forms.AutoScaleMode]::None
    $dlg.Font = New-Object System.Drawing.Font("Segoe UI", 9)
    $dlg.BackColor = Get-ModeColor 45,45,48 243,243,243
    $dlg.ForeColor = $fore
    $dlg.ClientSize = New-Object System.Drawing.Size(620, 440)

    # Set-CpLayout places the controls
    $script:CpSearch = New-Object System.Windows.Forms.TextBox
    $script:CpSearch.BackColor = $field; $script:CpSearch.ForeColor = $fore
    $script:CpSearch.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    $script:CpList = New-Object System.Windows.Forms.ListView
    $script:CpList.View = [System.Windows.Forms.View]::Details
    $script:CpList.FullRowSelect = $true; $script:CpList.MultiSelect = $false; $script:CpList.HideSelection = $false
    $script:CpList.HeaderStyle = [System.Windows.Forms.ColumnHeaderStyle]::Nonclickable
    $script:CpList.BackColor = $field; $script:CpList.ForeColor = $fore
    $script:CpList.BorderStyle = [System.Windows.Forms.BorderStyle]::FixedSingle
    [void]$script:CpList.Columns.Add("Name", 160)
    [void]$script:CpList.Columns.Add("Description", 272)
    # The list has no images of its own : an empty image list sets the height of its rows
    $iconSize = [Math]::Max(16, [int](18 * $script:DPI_Factor))
    $rowHeight = New-Object System.Windows.Forms.ImageList
    $rowHeight.ImageSize = New-Object System.Drawing.Size($iconSize, $iconSize)
    $script:CpList.SmallImageList = $rowHeight
    $script:CpClose = New-Object System.Windows.Forms.Button
    $script:CpClose.Text = "Close"
    $script:CpApply = New-Object System.Windows.Forms.Button
    $script:CpApply.Text = "Apply"
    foreach ($btn in @($script:CpClose, $script:CpApply)) {
        $btn.Size = New-Object System.Drawing.Size(96, 28)
        $btn.FlatStyle = [System.Windows.Forms.FlatStyle]::Flat
        $btn.BackColor = $button; $btn.ForeColor = $fore; $btn.FlatAppearance.BorderColor = $border
    }
    $dlg.Controls.AddRange(@($script:CpSearch, $script:CpList, $script:CpClose, $script:CpApply))

    # Drawn here : native headers stay light in dark mode, and the dark theme of Explorer writes the
    # selected row in black
    $script:CpList.OwnerDraw = $true
    $script:CpTextFlags = [System.Windows.Forms.TextFormatFlags]'VerticalCenter, Left, EndEllipsis'
    $script:CpList.Add_DrawColumnHeader({
        param($s, $e)
        $area = $e.Bounds
        $brush = New-Object System.Drawing.SolidBrush((Get-ModeColor 55,55,58 230,230,230))
        $pen   = New-Object System.Drawing.Pen((Get-ModeColor 80,80,80 160,160,160))
        $e.Graphics.FillRectangle($brush, $area)
        $e.Graphics.DrawLine($pen, ($area.Right - 1), $area.Y, ($area.Right - 1), $area.Bottom)
        $e.Graphics.DrawLine($pen, $area.X, ($area.Bottom - 1), $area.Right, ($area.Bottom - 1))
        $brush.Dispose(); $pen.Dispose()
        [System.Windows.Forms.TextRenderer]::DrawText($e.Graphics, $e.Header.Text, $s.Font, (New-Object System.Drawing.Rectangle(($area.X + 6), $area.Y, ($area.Width - 8), $area.Height)), $s.ForeColor, $script:CpTextFlags)
    })
    # Item.Selected, not State : a list drawn by its owner reports every row as selected in the latter
    $script:CpList.Add_DrawItem({
        param($s, $e)
        $brush = New-Object System.Drawing.SolidBrush($(if ($e.Item.Selected) { Get-ModeColor 50,90,120 204,232,255 } else { $s.BackColor }))
        $e.Graphics.FillRectangle($brush, $e.Bounds)
        $brush.Dispose()
    })
    $script:CpList.Add_DrawSubItem({
        param($s, $e)
        $area = $e.Bounds
        $left = $area.X + 6
        if ($e.ColumnIndex -eq 0) {
            $size = $s.SmallImageList.ImageSize.Width
            $icon = $script:CpItems[$e.Item.Tag].Icon
            if ($null -ne $icon) { $e.Graphics.DrawImage($icon, ($area.X + 4), ($area.Y + [int](($area.Height - $size) / 2)), $size, $size) }
            $left = $area.X + $size + 9
        }
        [System.Windows.Forms.TextRenderer]::DrawText($e.Graphics, $e.SubItem.Text, $s.Font, (New-Object System.Drawing.Rectangle($left, $area.Y, [Math]::Max(0, $area.Right - $left - 2), $area.Height)), $s.ForeColor, $script:CpTextFlags)
    })

    $script:CpSearch.Add_TextChanged({ Update-CpList $this.Text })
    $script:CpList.Add_DoubleClick({ Invoke-CpApply })
    $script:CpList.Add_KeyDown({ if ($_.KeyCode -eq [System.Windows.Forms.Keys]::Enter) { Invoke-CpApply } })
    $script:CpList.Add_Resize({
        $width = $this.ClientSize.Width
        $this.Columns[0].Width = [int]($width * 0.34)
        $this.Columns[1].Width = [Math]::Max(40, $width - $this.Columns[0].Width)
    })
    $script:CpApply.Add_Click({ Invoke-CpApply })
    $script:CpClose.Add_Click({ $script:OpenDialog.Form.Close() })
    $dlg.Add_Shown({
        if ($script:IsDarkMode) {
            [DarkMode]::SetAppMode($true)
            [DarkMode]::ApplyControl($this.Handle, $true)
            [DarkMode]::ApplyControl($script:CpList.Handle, $true)
        }
        # LVM_SETEXTENDEDLISTVIEWSTYLE, LVS_EX_DOUBLEBUFFER : the list paints through its own buffer,
        # without flicker (the DoubleBuffered property does not cover it)
        [void][NativeMethods]::SendMessage($script:CpList.Handle, 0x1036, 0x10000, 0x10000)
        [void]$script:CpSearch.Focus()
    })
    Update-CpList ''
    $dlg.ResumeLayout($true)
    try { Show-ScaledDialog $dlg { Set-CpLayout } }
    finally { $rowHeight.Dispose() }
}

$btnControlPanel.Add_Click({ Show-ControlPanelPicker })

$btnBrowseTarget.Add_Click({
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title = "Select target file"
    $ofd.Filter = "All files|*.*|Executables|*.exe;*.bat;*.cmd;*.ps1;*.vbs"
    $ofd.CheckFileExists = $false
    $ofd.CheckPathExists = $false
    if ($ofd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        Write-Log "Target file selected : $($ofd.FileName)"
        Set-DroppedTarget $ofd.FileName
    }
    $ofd.Dispose()
})

# Target text changed : kind of target, length, arguments pasted with it
$textTarget.Add_TextChanged({
    $currentText = $textTarget.Text
    $target      = Get-CleanInput $currentText
    if ($currentText -ne $script:PreviousTargetText) { $script:DeclinedSplitText = $null }
    # An AUMID filled in by a dropped app is that app's : it goes when the target changes,
    # or another shortcut would take the app's pin
    if ($null -ne $script:AutoAumid -and $target -ne $script:AutoAumidTarget) {
        if ($textAumid.Text -eq $script:AutoAumid) { $textAumid.Text = '' }
        $script:AutoAumid = $null
        $script:AutoAumidTarget = $null
    }
    $isShell = $script:ShellTargetRegex.IsMatch($target)
    $isUrl   = -not $isShell -and $script:UrlTargetRegex.IsMatch($target)
    # A document, a folder or a console has no AUMID
    $targetExt = ''
    try { $targetExt = [IO.Path]::GetExtension($target).ToLower() } catch {}
    Set-TargetMode $isShell $isUrl ($isShell -or $target -eq '' -or (-not $isUrl -and $script:AumidExtensions -contains $targetExt))
    # A paste (more than one character at once) may hold arguments
    if (-not $script:SuppressTargetSplit -and $currentText.Length - $script:PreviousTargetText.Length -gt 1 -and $currentText.Contains(' ')) {
        Invoke-TargetSplit $currentText
        $target = Get-CleanInput $textTarget.Text
    }
    # An item of the shell is looked for : once the user pauses while typing
    if (-not $isShell -or -not $textTarget.Focused -or $script:SuppressTargetSplit) { Update-AdminBox }
    # A .cpl typed again after another target brings its icon again
    if ($null -ne $script:CplIconTarget -and $target -ne $script:CplIconTarget) { $script:CplIconTarget = $null }
    # Refresh icon preview when Target Default is selected (icon depends on target), and take
    # the icon of a .cpl the user types : once the user pauses while typing, at once when the
    # program sets the target (an imported shortcut keeps its own icon)
    if ($textTarget.Focused -and -not $script:SuppressTargetSplit) {
        $script:TargetPreviewDebounceTimer.Stop()
        $script:TargetPreviewDebounceTimer.Start()
    }
    elseif ($radioIcon_TargetDefault.Checked) { Update-IconPreview }
    $script:PreviousTargetText = $textTarget.Text
    Update-TargetLength
    Update-ArgsLength
})
$chkAdmin.Add_Click({
    $script:AdminWanted = $this.Checked
    $script:AdminChosen = $true
    Write-Log "Run as administrator : $($this.Checked)"
    Request-CreateButtonUpdate
})
$script:ToolTip.SetToolTip($chkAdmin, 'Windows asks for permission at each start')
# A disabled box gets no mouse event : the group around it does
$script:AdminTipShown = $false
$groupShortcut.Add_MouseMove({
    param($s, $e)
    $isOver = -not $chkAdmin.Enabled -and $textTarget.Text.Trim() -ne '' -and $chkAdmin.Bounds.Contains($e.Location)
    if ($isOver -eq $script:AdminTipShown) { return }
    $script:AdminTipShown = $isOver
    if ($isOver) { $script:ToolTip.Show('Windows cannot run this kind of target as administrator', $groupShortcut, $chkAdmin.Left, $chkAdmin.Bottom) }
    else         { $script:ToolTip.Hide($groupShortcut) }
})
$groupShortcut.Add_MouseLeave({ if ($script:AdminTipShown) { $script:AdminTipShown = $false; $script:ToolTip.Hide($groupShortcut) } })

# Target lost focus : auto-split if user typed a target+args combo manually
$textTarget.Add_Leave({
    $currentText = $textTarget.Text
    if (-not $script:SuppressTargetSplit -and $currentText.Contains(' ')) {
        Invoke-TargetSplit $currentText
    }
})

# Arguments length tracking + manual edit detection
$textArgs.Add_TextChanged({
    if (-not $script:SuppressTargetSplit) {
        $script:ArgsFromAutoSplit = $false
    }
    Update-ArgsLength
})

# Browse for working directory
$btnBrowseWorkDir.Add_Click({
    $fbd = New-Object System.Windows.Forms.FolderBrowserDialog
    $fbd.Description = "Select working directory"
    $fbd.ShowNewFolderButton = $true
    if ($fbd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $textWorkDir.Text = $fbd.SelectedPath
        Write-Log "Working directory selected : $($fbd.SelectedPath)"
    }
    $fbd.Dispose()
})

$pasteCleanHandler = {
    if ($_.Control -and $_.KeyCode -eq [System.Windows.Forms.Keys]::V) {
        $clip = [System.Windows.Forms.Clipboard]::GetText()
        if ($clip.Contains("`r") -or $clip.Contains("`n")) {
            $_.Handled = $true
            $_.SuppressKeyPress = $true
            $clean = $clip -replace '[\r\n]+', ' '
            $selStart = $this.SelectionStart
            $before = $this.Text.Substring(0, $selStart)
            $after  = $this.Text.Substring($selStart + $this.SelectionLength)
            $this.Text = ($before + $clean + $after)
            $this.SelectionStart = [Math]::Min($before.Length + $clean.Length, $this.Text.Length)
        }
    }
}
$textTarget.Add_KeyDown($pasteCleanHandler)
$textWorkDir.Add_KeyDown($pasteCleanHandler)
$textLnkPath.Add_KeyDown($pasteCleanHandler)
$textDescription.Add_KeyDown($pasteCleanHandler)
$textAumid.Add_KeyDown($pasteCleanHandler)

# AUMID input filtering : block invalid characters during typing
$textAumid.Add_KeyPress({
    $c = $_.KeyChar
    # Allow control characters (backspace, delete, etc.)
    if ([char]::IsControl($c)) { return }
    # Allow only letters, digits, dots, hyphens, and the "_" "!" of a Store app's AUMID
    if ($c -match '[a-zA-Z0-9.\-_!]') { return }
    $_.Handled = $true
})

# AUMID sanitization on text change (handles paste with invalid chars)
$textAumid.Add_TextChanged({
    $current = $this.Text
    if ($current -cne $script:ImportedAumid) {
        $clean = $script:AumidLeadDotRegex.Replace($script:AumidCleanRegex.Replace($current, ''), '')
        if ($clean -ne $current) {
            $position = $this.SelectionStart - ($current.Length - $clean.Length)
            $this.Text = $clean
            $this.SelectionStart = [Math]::Max(0, [Math]::Min($position, $clean.Length))
        }
    }
    Request-CreateButtonUpdate
})

# AUMID trim trailing dots on leave
$textAumid.Add_Leave({
    $txt = $this.Text.TrimEnd('.')
    if ($txt -ne $this.Text) { $this.Text = $txt }
})

# Description has no impact on create button but trigger state refresh for consistency
$textDescription.Add_TextChanged({ Request-CreateButtonUpdate })

# Browse for .lnk save location
$btnBrowseLnk.Add_Click({
    $sfd = New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Title = "Save shortcut as"
    $sfd.Filter = "LNK Shortcut|*.lnk|URL Shortcut|*.url|All shortcuts|*.lnk;*.url"
    $sfd.FilterIndex = if ($script:IsUrlTarget) { 2 } else { 1 }
    $sfd.DefaultExt = if ($script:IsUrlTarget) { "url" } else { "lnk" }
    $sfd.OverwritePrompt = $false
    if ($sfd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
        $textLnkPath.Text = $sfd.FileName
        Write-Log "Shortcut save location selected : $($sfd.FileName)"
    }
    $sfd.Dispose()
})

# .lnk path changed : detect existing files and auto-fill
function Update-LnkPathState {
    $lnkPath = Get-CleanInput $textLnkPath.Text
    if ((-not (Test-StringEmpty $lnkPath)) -and [System.IO.File]::Exists($lnkPath)) {
        $lnkExt = [IO.Path]::GetExtension($lnkPath).ToLower()
        if ($lnkExt -eq '.lnk' -or $lnkExt -eq '.url') {
            Import-ExistingShortcut $lnkPath
        }
    }
    else {
        $labelLnkInfo.Text = ""
    }
    Request-CreateButtonUpdate
    Update-NtfsWarning
}
# Checked once the user pauses while typing (a path on a disconnected network drive blocks
# each check for seconds), at once when the program sets the location
$script:LnkPathDebounceTimer = New-Object System.Windows.Forms.Timer
$script:LnkPathDebounceTimer.Interval = 300
$script:LnkPathDebounceTimer.Add_Tick({
    $this.Stop()
    Update-LnkPathState
})
$textLnkPath.Add_TextChanged({
    if ($textLnkPath.Focused) {
        Request-CreateButtonUpdate
        $script:LnkPathDebounceTimer.Stop()
        $script:LnkPathDebounceTimer.Start()
    }
    else {
        $script:LnkPathDebounceTimer.Stop()
        Update-LnkPathState
    }
})

#region -- CREATE SHORTCUT LOGIC -

# A location typed just before a click is checked first, as when the user pauses
function Complete-LnkPathEntry {
    if (-not $script:LnkPathDebounceTimer.Enabled) { return }
    $script:LnkPathDebounceTimer.Stop()
    Update-LnkPathState
}

$btnCreate.Add_Click({
    $stageDirectory = $null
    try {
        Complete-LnkPathEntry
        $extension = if ($script:IsUrlTarget) { '.url' } else { '.lnk' }
        $lnkPath = Get-CleanInput $textLnkPath.Text
        if (-not $lnkPath.EndsWith($extension, [StringComparison]::OrdinalIgnoreCase)) { $lnkPath += $extension }
        $length = $textArgs.Text.Length
        if ($length -gt $script:MaxArgsCmdExe -and $length -le $script:MaxArgsCreateProcess) {
            $answer = [System.Windows.Forms.MessageBox]::Show(
                "Arguments exceed 8,191 characters (cmd.exe limit).`nThe shortcut may not work if launched via cmd.exe.`n`nContinue?",
                "Warning", [System.Windows.Forms.MessageBoxButtons]::YesNo, [System.Windows.Forms.MessageBoxIcon]::Warning)
            if ($answer -ne [System.Windows.Forms.DialogResult]::Yes) { return }
        }
        $stageDirectory = New-StagingDirectory
        $staged = [IO.Path]::Combine($stageDirectory, "shortcut$extension")
        $icon   = New-ShortcutFromFields $staged ([IO.Path]::GetFileNameWithoutExtension($lnkPath))
        if ($icon.Mode -eq 'embed' -and -not (Test-NtfsVolume $lnkPath)) {
            throw "The destination cannot hold NTFS alternate data streams (FAT, exFAT, some cloud folders), which embedding an icon requires.`n`nSwitch to 'Standard path' or choose an NTFS or ReFS destination."
        }
        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($lnkPath))
        # An existing shortcut keeps what the fields do not show (shortcut key...)
        if ($extension -eq '.lnk' -and [IO.File]::Exists($lnkPath)) { try { [ShortcutHelper]::CopySettings($lnkPath, $staged, -not $script:AdminChosen) } catch {} }
        $write = Write-ShortcutFile $staged $icon.IcoBytes $lnkPath
        Remove-OldIconStream $write
        if ($write.Existed) { [TaskbarPinHelper]::NotifyShortcutChanged($lnkPath) }
        if ($extension -eq '.lnk') { Sync-AdminBox $lnkPath }
        $script:SavedFields = Get-FieldsKey
        $action = if ($write.Existed) { 'Updated' } else { 'Created' }
        Write-Log "Shortcut $($action.ToLower()) : $lnkPath -> $(Get-CleanInput $textTarget.Text) (icon : $($icon.Mode))"
        Invoke-CreateButtonFlash ([char]0x2714 + " $action")
    }
    catch {
        $reason = $_.Exception.GetBaseException().Message
        Write-Log "Error creating shortcut : $reason" -Level Error
        [void][System.Windows.Forms.MessageBox]::Show("Error creating shortcut :`n$reason", "Error",
            [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
    finally {
        Remove-StagingDirectory $stageDirectory
        Request-CreateButtonUpdate
    }
})

$btnPin.Add_Click({
    if ($script:PinButtonBusy -or $script:TaskbarPinBusy) { return }
    $script:PinButtonBusy = $true
    $stageDirectory = $null
    try {
        $btnPin.Enabled = $false
        Set-BusyCursor $true
        Complete-LnkPathEntry
        $lnkPath  = Get-CleanInput $textLnkPath.Text
        $isOnDisk = $lnkPath.EndsWith('.lnk', [StringComparison]::OrdinalIgnoreCase) -and [IO.File]::Exists($lnkPath)
        if ($isOnDisk -and $script:SavedFields -ceq (Get-FieldsKey)) {
            Write-Log "Pin to Taskbar : the shortcut as it is on disk, $lnkPath"
            Invoke-TaskbarPin $lnkPath (Read-AdsIcon $lnkPath) $false
        }
        else {
            $name = Get-PinShortcutName $lnkPath (Get-CleanInput $textTarget.Text) (Get-ActiveDescription)
            $stageDirectory = New-StagingDirectory
            $staged = [IO.Path]::Combine($stageDirectory, "$name.lnk")
            Write-Log "Pin to Taskbar : a shortcut made from the fields, $name"
            $icon = New-ShortcutFromFields $staged $name -ForPin
            if ($isOnDisk) { try { [ShortcutHelper]::CopySettings($lnkPath, $staged, -not $script:AdminChosen) } catch {} }
            Invoke-TaskbarPin $staged $icon.IcoBytes (-not $isOnDisk)
            Sync-AdminBox $script:LastPinnedFile
        }
    }
    catch {
        $reason = $_.Exception.GetBaseException().Message
        Write-Log "Taskbar pin failed : $reason" -Level Error
        [void][System.Windows.Forms.MessageBox]::Show("Failed to pin the shortcut to the taskbar :`n$reason", "Pin to Taskbar",
            [System.Windows.Forms.MessageBoxButtons]::OK, [System.Windows.Forms.MessageBoxIcon]::Error)
    }
    finally {
        Remove-StagingDirectory $stageDirectory
        $script:PinButtonBusy = $false
        Set-BusyCursor $false
        Update-PinButtonState
    }
})

#region -- GLOBAL EVENTS -

Update-LoadingPopup 90 "Loading..."

# Refresh the Pin button when the window regains focus, so an external unpin done
# from the taskbar while the app was in the background is reflected on return.
$form.Add_Activated({ try { Update-PinButtonState } catch {} })

# -- Drop zone cache --
$script:CachedDropZones = $null
function Build-DropZoneCache {
    return @(
        @{ Name = 'icon';    Rect = $panelLeft.RectangleToScreen($panelLeft.ClientRectangle) }
        @{ Name = 'target';  Top = $labelTarget.PointToScreen([System.Drawing.Point]::Empty).Y;      Bottom = $labelArgs.PointToScreen([System.Drawing.Point]::Empty).Y }
        @{ Name = 'workdir'; Top = $labelWorkDir.PointToScreen([System.Drawing.Point]::Empty).Y;     Bottom = $labelDescription.PointToScreen([System.Drawing.Point]::Empty).Y }
        @{ Name = 'lnk';     Top = $labelLnkPath.PointToScreen([System.Drawing.Point]::Empty).Y;     Bottom = $btnCreate.PointToScreen([System.Drawing.Point]::Empty).Y }
    )
}

# -- .NET OLE drag-drop (yellow borders during drag, requires STA thread) --
$oleDragDropEnabled = $false
$isSta = ([Threading.Thread]::CurrentThread.GetApartmentState() -eq [Threading.ApartmentState]::STA)
if ($isSta -and -not $isAdmin) {
    try {
        $form.AllowDrop = $true
        $oleDragDropEnabled = $true
    } catch {}
}
if ($oleDragDropEnabled) {
    $form.Add_DragEnter({
        if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop) -or
            $_.Data.GetDataPresent("Shell IDList Array")) {
            $_.Effect = $_.AllowedEffect
            $script:CachedDropZones = Build-DropZoneCache
            $zone = Get-DropZone ([System.Windows.Forms.Cursor]::Position)
            Set-ActiveDropZone $zone
        }
        else { $_.Effect = [System.Windows.Forms.DragDropEffects]::None }
    })
    $form.Add_DragOver({
        if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop) -or
            $_.Data.GetDataPresent("Shell IDList Array")) {
            $_.Effect = $_.AllowedEffect
            $zone = Get-DropZone ([System.Windows.Forms.Cursor]::Position)
            Set-ActiveDropZone $zone
        }
    })
    $form.Add_DragLeave({
        Set-ActiveDropZone $null
        $script:CachedDropZones = $null
    })
    $form.Add_DragDrop({
        Set-ActiveDropZone $null
        $script:CachedDropZones = $null
        if ($_.Data.GetDataPresent([System.Windows.Forms.DataFormats]::FileDrop)) {
            $files = $_.Data.GetData([System.Windows.Forms.DataFormats]::FileDrop)
            if ($files.Count -gt 0) {
                $zone = Get-DropZone ([System.Windows.Forms.Cursor]::Position)
                Invoke-ZoneDrop $files[0] $zone
            }
        }
        elseif ($_.Data.GetDataPresent("Shell IDList Array")) {
            $zone = Get-DropZone ([System.Windows.Forms.Cursor]::Position)
            Invoke-ShellItemDrop $_.Data $zone
        }
    })
    Write-Log "OLE drag-drop registered (STA + non-admin)" -Level Debug
}
else {
    Write-Log "OLE drag-drop disabled ($(if (-not $isSta) {'non-STA'} elseif ($isAdmin) {'admin UIPI'} else {'unknown'})), using WM_DROPFILES fallback" -Level Warning
}

# WM_DROPFILES + WM_SETTINGCHANGE (admin fallback via DragAcceptFiles, works on all PS versions)
$form.add_OnWindowMessage({
    $wndMsg = $args[1]
    switch ($wndMsg.Msg) {
        0x0233 {
            Set-ActiveDropZone $null
            try {
                $hDrop = $wndMsg.WParam
                if ($null -ne $hDrop -and $hDrop -ne [IntPtr]::Zero) {
                    $files = [DragDropFix]::GetDroppedFiles($hDrop)
                    if ($files.Count -gt 0) {
                        $zone = Get-DropZone ([System.Windows.Forms.Cursor]::Position)
                        Invoke-ZoneDrop $files[0] $zone
                    }
                }
            }
            catch { Write-Log "WM_DROPFILES error : $($_.Exception.Message)" -Level Error }
            return
        }
        0x001A {
            try {
                $isDarkNow = Test-SystemDarkMode
                # Windows broadcasts this message for many settings : only a change of the
                # system theme itself overrides the user's own Dark mode choice
                if ($isDarkNow -ne $script:SystemDarkMode) {
                    $script:SystemDarkMode = $isDarkNow
                    $chkDarkMode.Checked = $isDarkNow
                    Write-Log "System theme change detected : $(if ($isDarkNow) {'Dark'} else {'Light'})"
                }
            } catch {}
            return
        }
    }
})

# Live per-monitor DPI change. Geometry is rescaled with the framework's own
# Control.Scale (which repositions/resizes every control AND honours anchors,
# so nested anchored controls inside Dock=Fill containers don't collapse).
# Control.Scale does NOT touch fonts, which are scaled separately.
$form.add_DpiScaleChanged({
    param($newScale)
    $ratio = [float]$newScale / [float]$script:DPI_Factor
    if ([Math]::Abs($ratio - 1.0) -lt 0.001) { return }
    $formLoc = $form.Location
    $form.SuspendLayout()
    try {
        $form.Scale((New-Object System.Drawing.SizeF([float]$ratio, [float]$ratio)))
        Resize-ControlTree $form 1 $ratio
        $script:DPI_Factor = [float]$newScale
    } finally {
        $form.Location = $formLoc
        $form.ResumeLayout($true)
    }
    # The About trapezoid derives its inset from the button's ACTUAL Width and
    # the constant notchBottomWidth/notchTopWidth ratio (scale-invariant), so
    # both the region and the border stay matched : the notch vars must NOT be
    # rescaled. Only re-center the button, authoritatively, after Control.Scale
    # + the titleBar Resize handler.
    $btnAbout.Location = New-Object System.Drawing.Point([int](($titleBar.Width - $btnAbout.Width) / 2), 0)
    Set-CounterPlace
    $form.Invalidate($true)
})

$form.Add_Load({
    Update-LoadingPopup 95 "Finalizing..."
    Set-CounterPlace
    # Detect and apply system theme before the form becomes visible
    $isDarkSystem = $false
    try { $isDarkSystem = Test-SystemDarkMode } catch {}
    Write-Log "System theme detected : $(if ($isDarkSystem) {'Dark'} else {'Light'})"
    $script:SystemDarkMode = $isDarkSystem
    if ([IO.File]::Exists($script:ReleaseFile)) { try { Set-LatestRelease ([IO.File]::ReadAllText($script:ReleaseFile).Trim()) } catch {} }
    # The theme is applied in both cases : the box already unchecked raises no CheckedChanged
    if ($chkDarkMode.Checked -eq $isDarkSystem) { Set-Theme $isDarkSystem }
    else                                         { $chkDarkMode.Checked = $isDarkSystem }
})

$form.Add_Shown({
    Update-LoadingPopup 100 "Finalizing..."
    Close-LoadingPopup
    $form.Activate()
    [DwmHelper]::SetRoundedCorners($form)
    [DragDropFix]::Enable($form.Handle)
    # Apply HTTRANSPARENT to all registered pass-through controls
    foreach ($passThruCtrl in $script:HitTestPassThruControls) {
        try {
            $grip = New-Object HitTestPassThrough
            $grip.AssignHandle($passThruCtrl.Handle)
            $script:HitTestNativeWindows.Add($grip)
        } catch { }
    }
    Set-DarkScrollbars -Root $form -Dark $script:IsDarkMode
    [DarkMode]::ApplyWindowFrame($form.Handle, $script:IsDarkMode)
    Update-ArgsLength
    Update-CreateButtonState
    $form.BringToFront()
    Request-LatestRelease
    [System.Windows.Forms.Application]::DoEvents()
    Write-Log "Main form initialization complete"
})

$form.Add_Click({ $form.ActiveControl = $null })

#region -- CLEANUP -

$script:CleanupDone = $false
function Invoke-ApplicationCleanup {
    if ($script:CleanupDone) { return }
    $script:CleanupDone = $true
    Write-Log "Performing application cleanup"
    # Release HitTestPassThrough native windows
    foreach ($nw in $script:HitTestNativeWindows) {
        try { $nw.ReleaseHandle() } catch {}
    }
    $script:HitTestNativeWindows.Clear()
    # Stop the timers
    foreach ($timer in @($script:CreateBtnDebounceTimer, $script:Base64DebounceTimer, $script:TargetPreviewDebounceTimer, $script:LnkPathDebounceTimer)) { $timer.Stop(); $timer.Dispose() }
    try { Reset-CreateButtonFlash } catch {}
    # Dispose GDI resources
    foreach ($pen in @($script:FormBorderPenLight, $script:FormBorderPenDark, $script:DropZonePen, $script:GroupBoxBorderPen)) {
        if ($null -ne $pen) { try { $pen.Dispose() } catch {} }
    }
    if ($null -ne $script:CurrentPreviewBitmap) { try { $script:CurrentPreviewBitmap.Dispose() } catch {} }
    # Dispose icon index menu and its images
    foreach ($item in $script:IconIndexMenu.Items) {
        if ($item.Image) { try { $item.Image.Dispose() } catch {} }
    }
    try { $script:IconIndexMenu.Dispose() } catch {}
    foreach ($item in @($script:CpItems)) { if ($null -ne $item -and $null -ne $item.Icon) { $item.Icon.Dispose() } }
    # Dispose icon resources
    if ($null -ne $iconImage)      { try { $iconImage.Dispose() }      catch {} }
    if ($null -ne $taskIcon)       { try { $taskIcon.Dispose() }       catch {} }
    if ($null -ne $taskIconStream) { try { $taskIconStream.Dispose() } catch {} }
    # Start Menu shortcut lifecycle
    if ($script:CopyWaits) { Update-OwnShortcuts }
    $taskbarPinExists = Test-TaskbarPin ([IO.Path]::Combine($script:TaskbarPinDir, $script:LnkName)) $script:AppId $true
    if ($taskbarPinExists) { Write-Log "Taskbar pin exists, preserving Start Menu shortcut as icon source" }
    $startMenuLnk = [IO.Path]::Combine($script:StartMenuDir, $script:LnkName)
    if ([IO.File]::Exists($startMenuLnk)) {
        $isUserPinned = $false
        try { $isUserPinned = [ShortcutHelper]::GetDescription($startMenuLnk).Contains('[UserPinned]') } catch {}
        if (-not $isUserPinned -and -not $taskbarPinExists) {
            try { [IO.File]::Delete($startMenuLnk); Write-Log "Cleaned up temporary Start Menu shortcut" } catch {}
        } elseif ($isUserPinned) { Write-Log "Start Menu shortcut kept (user pinned)" }
    }
}

[System.Windows.Forms.Application]::add_ThreadException({
    param($s, $e)
    Write-Log "Unhandled thread exception : $($e.Exception.Message)" -Level Error
})

[AppDomain]::CurrentDomain.add_UnhandledException({
    param($s, $e)
    Write-Log "Unhandled domain exception : $($e.ExceptionObject.Message)" -Level Error
    Invoke-ApplicationCleanup
})

$form.Add_FormClosed({
    Write-Log "Form closed by user"
    Invoke-ApplicationCleanup
})

#region -- RUN -

Write-Log "ResumeLayout completed, autoscaling applied"
$form.ResumeLayout($true)
[System.Windows.Forms.Application]::Run($form)
try { $form.Dispose() } catch {}
Write-Log "=== $($script:AppName) ended ==="
if ($script:Restarts) { [void][System.Diagnostics.Process]::Start((New-Object System.Diagnostics.ProcessStartInfo -ArgumentList $batFile -Property @{ UseShellExecute = $true })) }

# SIG # Begin signature block
# MIIjRAYJKoZIhvcNAQcCoIIjNTCCIzECAQExDzANBglghkgBZQMEAgEFADB5Bgor
# BgEEAYI3AgEEoGswaTA0BgorBgEEAYI3AgEeMCYCAwEAAAQQH8w7YFlLCE63JNLG
# KX7zUQIBAAIBAAIBAAIBAAIBADAxMA0GCWCGSAFlAwQCAQUABCC4z46K9KRFI/SK
# hLKhFfNtnYZANla7FTWYpDTcqH3W+aCCDcowggbWMIIEvqADAgECAhBIhx2qURo9
# DzW+lpkouSS/MA0GCSqGSIb3DQEBCwUAMHUxCzAJBgNVBAYTAkdSMTcwNQYDVQQK
# DC5IZWxsZW5pYyBBY2FkZW1pYyBhbmQgUmVzZWFyY2ggSW5zdGl0dXRpb25zIENB
# MS0wKwYDVQQDDCRIQVJJQ0EgQ29kZSBTaWduaW5nIFJTQSBSb290IENBIDIwMjEw
# HhcNMjEwMzE5MDkyMTM0WhcNMzYwMzE1MDkyMTMzWjBoMQswCQYDVQQGEwJHUjE3
# MDUGA1UECgwuSGVsbGVuaWMgQWNhZGVtaWMgYW5kIFJlc2VhcmNoIEluc3RpdHV0
# aW9ucyBDQTEgMB4GA1UEAwwXSEFSSUNBIENvZGUgU2lnbmluZyBSU0EwggIiMA0G
# CSqGSIb3DQEBAQUAA4ICDwAwggIKAoICAQDfUCW6ir2aCBceDtMsUY5RNUO58QmM
# AoyFJgzi+H3wPEVQ8ITSyhRy+PgBxt86rQStcb3cxbaj/xvLIhJY8NO7sIpJjMXb
# HrsYRyMCU691CflRk68jZ/DzrvbtDQYdnvv4R8FGQtwsc8QZ5WziaRyG0vJ0qO/j
# b8uyq73/kBxhaujTeVh/Wr74s6ZomNKxy9gt0A8+fOb4Br0Uhlzcrcl5nV3E2FPp
# 8CF5Z4A7gnGcFPaTtBrWgmonW7q3dFiJp2OyFFUDAOrr9ZUJbSHKw8H0a5AQWREq
# CSlCNy9mobbIIwhXL1wJFCMhBYb0tKct7O/ABqfixQjPOCgAGKh0JTsZzq4myyF2
# MdQGIzFDOxt3mso9lg+T66KJdo3pXks/Tv322t5EiHqHeHXXUchNcTatAMQGx0qt
# qd2fihRNTPdVkw7pctADrGk8CKfHshIN2Q7dU6QRh5szEMX/uWjUZKCuA+8U9FU1
# aE/Ed1WtGQHz9kqD3QfI/SDff02SYPCFWqhkrgSIvknfTffD5T4c2jB6A0rGfxvW
# D+8HpkeVUEYK6Cw77vszpnz+i6TvnkmvxMiBzKf8Iopp2xvvjyjL8C+qa+IU4z6K
# U5GNlVY4VfLzZB2MENql8w4zomq1IVRO9/k6ZVcN0gcy+iwJa6tFhdtUqBM2A5dW
# AlEBqq5AFqG1zQIDAQABo4IBbTCCAWkwEgYDVR0TAQH/BAgwBgEB/wIBADAfBgNV
# HSMEGDAWgBS0ZBZI6PxaSzMpieuZQLkgtPZhGjBcBggrBgEFBQcBAQRQME4wTAYI
# KwYBBQUHMAKGQGh0dHA6Ly9yZXBvLmhhcmljYS5nci9jZXJ0cy9IQVJJQ0EtQ29k
# ZVNpZ25pbmctUm9vdC0yMDIxLVJTQS5jZXIwRAYDVR0gBD0wOzA5BgRVHSAAMDEw
# LwYIKwYBBQUHAgEWI2h0dHA6Ly9yZXBvLmhhcmljYS5nci9kb2N1bWVudHMvQ1BT
# MBMGA1UdJQQMMAoGCCsGAQUFBwMDMEoGA1UdHwRDMEEwP6A9oDuGOWh0dHA6Ly9j
# cmwuaGFyaWNhLmdyL0hBUklDQS1Db2RlU2lnbmluZy1Sb290LTIwMjEtUlNBLmNy
# bDAdBgNVHQ4EFgQUqew1FOtuZwUOxG0JDKByBiG0yi4wDgYDVR0PAQH/BAQDAgGG
# MA0GCSqGSIb3DQEBCwUAA4ICAQCFxToy2YA32LeW4gEX8moH4LIKqVz1MW67R38a
# LU9Tzox/qyoioA5uINwzgn+4vZBaiBSTkZlvVs0JEGuaE+/0LysWxt40olh0MRa2
# yVdCued32+kAqS6sb2KY1bhET+Ow9XbxPYiIdYRgDTMaI/SrIDIRW/BKe0SkWKBq
# yWEsW1Wp/S4IYi8dEx90PndZNerfuwifBwb9bYLTNyejc9Qryq0K8Xtw7WO6MbGw
# sb+HRuWb4zpvT12g7WJKrdIA7iTC577sC8H3ummjhcqBynUqrosaXhHNpzbcp4xG
# S5zCh80gtFsgHDF1p652jNvpci+AZ40+YWrvUd0vMFLSL1PLGx/hWOUmPW9rOdxI
# XHPnpEM3J6d2VhHf1tmtDoUyvpbn++3VzB57seVWedC900yIVf/65YfyTPb2s/mr
# U0RDHzGNXtacOoAOdtPMahSD0/cZHky/ib21KS1S7paqx6sAFZ/x7QvcKW9QpycJ
# 4b+XJduZBbFEgatYAyZRI/X8FVqMhNSsQNaqusGZSUKhKlrQ5nuV+aVD9C1pa/Cs
# ZE2BsvHtGCqXGyN4m1lSgHALecU07qPzRAEJAR2zFRYphmZdOdK6Ibrc7/A435OZ
# asztJvGpuJlEgbD3RodPZsr7wJ8yBJ3GXWQlPzjh/cHIlvaocD7PaXDQmrBWnTs5
# GSvDATCCBuwwggTUoAMCAQICEBw6LqlTWyPXYfr3cXAXou8wDQYJKoZIhvcNAQEL
# BQAwaDELMAkGA1UEBhMCR1IxNzA1BgNVBAoMLkhlbGxlbmljIEFjYWRlbWljIGFu
# ZCBSZXNlYXJjaCBJbnN0aXR1dGlvbnMgQ0ExIDAeBgNVBAMMF0hBUklDQSBDb2Rl
# IFNpZ25pbmcgUlNBMB4XDTI2MDkyODA1MzY0M1oXDTI3MDkyODA1MzY0M1owaDEL
# MAkGA1UEBhMCRlIxFTATBgNVBAcMDFNhaW50LUF1bsOoczEPMA0GA1UEBAwGR2ls
# bGV0MRQwEgYDVQQqDAtMZW8gQW50b25pbjEbMBkGA1UEAwwSTGVvIEFudG9uaW4g
# R2lsbGV0MIICIjANBgkqhkiG9w0BAQEFAAOCAg8AMIICCgKCAgEAuVPmpa86snLl
# x30vDPw+Y0Uw5LoKcY99gCfqnFTTIdBALrTvXoPrbhzW+R3IDcewwcdUbNDHiEiO
# Na5tzO9wFQH0apUs9AlxCRqZMZ9t+BXpTxMKZwDez/37gHAFkRNfHzuMDTzo/xif
# jOCoGaIecFT3ytazkI1FObG+KQ8JQ9l5E+sg8zo5x8qD8VkoFAUH/9nH++QBoYa0
# AXp+DuClJWhnrRwsxLQaVk3IkJTKNxXLTZPHO6t5Z83HQo1yOYx0Xhlrqq5bxk97
# T+wUlt8Rq9mwP09dlTTxjCPeb+n322/+GuGJL0X2lFtBz4FjTxTBWuS7GgovUC5a
# KfWsFjdx9175oHrO/KCzLUiZDhTETe2EHL/3ToyHG24GBFzhdk9l3oQ3zimOZduk
# mVzv9aSmcjmU9Mn1OJ6aaecb+39CX8WU0nM97qlHqKxSX0ZVWdsC7AwwPSlPP9sq
# UxkiZpdKewgQjIoG9nnNv8lpZZqH8yY/63OnRqT3S55svJJN9SxvZvCiKnI6vER2
# SEyxJAWe1rUJrH1bZDE1WTUXHxPIOjXwgcTmSU8Hsb78I7OiSNw3siKXVIe6ilE8
# Xq6jvFw67v7j6TqgYkp/1Xl80wh0OR7cZtFwGTtzuays2ceeWiW2paQbTGlJnfnC
# dpprswnKSOGCFxNWggwsNTucqItewucCAwEAAaOCAZAwggGMMAkGA1UdEwQCMAAw
# HwYDVR0jBBgwFoAUqew1FOtuZwUOxG0JDKByBiG0yi4wcQYIKwYBBQUHAQEEZTBj
# MD4GCCsGAQUFBzAChjJodHRwOi8vY3J0LmhhcmljYS5nci9IQVJJQ0EtQ29kZVNp
# Z25pbmctU3ViLVIxLmNlcjAhBggrBgEFBQcwAYYVaHR0cDovL29jc3AuaGFyaWNh
# LmdyMGIGA1UdIARbMFkwCAYGZ4EMAQQBMAgGBgQAj3oBAjBDBg0rBgEEAYHPEQEB
# AwICMDIwMAYIKwYBBQUHAgEWJGh0dHBzOi8vcmVwby5oYXJpY2EuZ3IvZG9jdW1l
# bnRzL0NQUzATBgNVHSUEDDAKBggrBgEFBQcDAzBDBgNVHR8EPDA6MDigNqA0hjJo
# dHRwOi8vY3JsLmhhcmljYS5nci9IQVJJQ0EtQ29kZVNpZ25pbmctU3ViLVIxLmNy
# bDAdBgNVHQ4EFgQUoBsMLYoDDmZ21Lta4WBeDoVnbDYwDgYDVR0PAQH/BAQDAgeA
# MA0GCSqGSIb3DQEBCwUAA4ICAQCXrQoZs4nsKGHzeEjnaWZSdMLqVcEzVTg9c/nq
# 9Rk+NokzU4RbgQFHXxNds8T5VxkYw3yEttowxnihzFCOrTlUvcdZz6rNTvCvssWU
# HzEEv3z9YrE6ztYpGPbYrHBabeMafqZ8gUVaTaB449RmlztB/sR53BLXGUGusUNS
# QOYePvva18gmBwFIt9tOtFpyq4FUQHwnlUTJmVTHOBjGYQSIdHIBlMc6YUq1FNJB
# okFv9/XeEGp58k7FgSxKxTPnDtG7Kj5kCBMMGIGgyNygfonD6mYlojWt5uzbSj5o
# LqgSaP1AzibOa/AjPSKkPv5nvKg7HVPJO2i7xUfsc998bQyx68lJF7F9j77EQqB5
# QQu3t5Q0kjhRW4WzED0yM+ifAFrY9bjTNXsD0Rzsw4/uFN67FEzV3yYTA4ZDqWIS
# 3AkKU7or0lo2byDLCY0q+WSFXHItgHt6nP7eZqixEVCHWBbzq7C5ZWHEn9X53R2r
# xtYJxB43O+samQ6cWax8aX8jPGUb0i5IT6LNZ0rWHWu1l4hsTZQOIqb+uDfTZDt7
# RNVyyrYv9y+J5iWQ5u9GdMfI6JwjEXmW4cFaM88s3NMAAw2GoGo870aHobhU7pkV
# EIHxxqiuojQzxr3GCNhUBAPxJ/IECBjO1G7L9hIlB/uJiTQQOp5gXijpVHeuyKCo
# F5QVDzGCFNAwghTMAgEBMHwwaDELMAkGA1UEBhMCR1IxNzA1BgNVBAoMLkhlbGxl
# bmljIEFjYWRlbWljIGFuZCBSZXNlYXJjaCBJbnN0aXR1dGlvbnMgQ0ExIDAeBgNV
# BAMMF0hBUklDQSBDb2RlIFNpZ25pbmcgUlNBAhAcOi6pU1sj12H693FwF6LvMA0G
# CWCGSAFlAwQCAQUAoIHGMBkGCSqGSIb3DQEJAzEMBgorBgEEAYI3AgEEMBwGCisG
# AQQBgjcCAQsxDjAMBgorBgEEAYI3AgEVMC8GCSqGSIb3DQEJBDEiBCAUquPNlGAM
# MYmQmGoxiWTYL4HwX2guMt/4yaC19B+mCTBaBgorBgEEAYI3AgEMMUwwSqAagBgA
# UwBoAG8AcgB0AGMAdQB0AGUAcgBpAGWhLIAqaHR0cHM6Ly9naXRodWIuY29tL0Zy
# ZWVuaXRpYWwvU2hvcnRjdXRlcmllMA0GCSqGSIb3DQEBAQUABIICAD+xNtz4qpXO
# 21wDz1qaBARFJ7HETuERB/SicYiuB+csbJa8PIZ55rFoE09nmBBJrZOuBt8SbvCs
# XhLOen6ih8nvyyi8C7QezJ3gFzTrB67nhN8orpaxOJEzBl/YoBEXFZri1+oa7ekr
# iLfhPBSjr8nmFRQ7+wqf/Lbr6YpUNV23lHaAR5Q1XbfqREQNyJgm5lzGVf00Ovs+
# hHmFZKy1l2iKdX1ijrlRRtNIg77etC7X86nZM+J9sF6oaBBrpJ+7sp96a1hf2Fom
# SIGeA9VJM1aHlVn/IItOJk2yvc1vU8pym+9ncWrFJV11TpSMq1b95/NzPelmB7pK
# mnGLto7tC4luy6WSFydKoeUxjO7saZRjzhqghsBCBBcT/oWjNIOgbZ2og4XAb0Yl
# WQ3JOHp2JRKf1IcYM3PN44iMSt4RvdVGhNALbwQyxXMvSs8FFmo0vkLEgLSyIM3V
# kNBuIR8nche0nyTasoH66450n5uiHiIYrBOAex8BQAEd+FbNS0usdDwB/fiCg2nZ
# 3V3yvlYi2RQvH5uW6U6GbjD+eK4HtJ7cTu3DwClPGewYNJKyvEeN5ENX9w4q2Xfs
# hAsRDkIVmKCfXhzAOU11acisFKTtbmVzUu0xluZ5+9gV8569JM8qdq2yY5O4ddnZ
# 9xC+exQdntWc6+DFBQO0LuIcc45jd5JeoYIRXDCCEVgGCisGAQQBgjcDAwExghFI
# MIIRRAYJKoZIhvcNAQcCoIIRNTCCETECAQMxDTALBglghkgBZQMEAgEwcQYLKoZI
# hvcNAQkQAQSgYgRgMF4CAQEGBmeBDAEEAjAxMA0GCWCGSAFlAwQCAQUABCCimIGz
# 33TAzGjVEUHcsH7m6XJk1cuz6PUKXHq2ZGI8FgIII9BNPaiBBWUYDzIwMjcwMTAy
# MDU1OTA1WjADAgEBoIINBTCCBhkwggQBoAMCAQICEH+nfTJ4vPKFqubyhlDsrHIw
# DQYJKoZIhvcNAQELBQAwdjELMAkGA1UEBhMCR1IxNzA1BgNVBAoMLkhlbGxlbmlj
# IEFjYWRlbWljIGFuZCBSZXNlYXJjaCBJbnN0aXR1dGlvbnMgQ0ExLjAsBgNVBAMM
# JUhBUklDQSBUaW1lLXN0YW1waW5nIENlcnRpZmljYXRlcyBSU0EwHhcNMjYxMTEx
# MTE0MDQzWhcNMzYwNTEwMTEyNzU0WjBNMQswCQYDVQQGEwJHUjEPMA0GA1UECgwG
# SEFSSUNBMS0wKwYDVQQDDCRIQVJJQ0EgVGltZS1TdGFtcGluZyBVbml0IDIwMjYg
# UlNBIDIwggGiMA0GCSqGSIb3DQEBAQUAA4IBjwAwggGKAoIBgQC8hdtJqwdHmtmz
# 32SefCO+WkputtFqJwMZdc0L5zeMn27mgNVgeLidb4eBY3QQLvNjPIR+Z2x7dd5w
# JfkdJTZ19MkJTxNmZVas97bA9GvHhRwgFrYY6m034qREZt9gRU6kdst5BSCThTY/
# xhE0Iuh3cWhks98TI56q/7nwd+Q+hxKFeSy7WbG9jHDWpsKE+WIJfmyNY+y/45ZN
# nN5StqXYGkm5D1XwmGchIxVBJeB01qWK+8kdxq0xkrpJO1ZmjYJdORiDSCicRqVw
# dHiMUdupQN/fOLHasfxao4GXpQ71+l1pzWNC1GxzypBZER3tC6XUh+qQ7Dh5gjPD
# jLeCbd8iqm2VOhEalP97QbD8zhysPM0826kMb+eY1octyhEcZfNtIdYzTghk3FhW
# PW/GrM322KKqXVg6XhgJhgIq0N0NMIO9C4Sdj+aPN3pnkKW+bbi3zagf2PMBfnra
# yPtOFIRh0qXYkfiDhFAt1E8AedMnmoSAfy9CQeAexQwsCymQcpsCAwEAAaOCAUow
# ggFGMB8GA1UdIwQYMBaAFF2V/geeu/wXywgl/aN3t3YZrYISMEYGCCsGAQUFBwEB
# BDowODA2BggrBgEFBQcwAoYqaHR0cDovL2NydC5oYXJpY2EuZ3IvSEFSSUNBLVRT
# QS1TdWItUjEuY2VyMFcGA1UdIARQME4wCAYGZ4EMAQQCMEIGDCsGAQQBgc8RAQEG
# AzAyMDAGCCsGAQUFBwIBFiRodHRwczovL3JlcG8uaGFyaWNhLmdyL2RvY3VtZW50
# cy9DUFMwFgYDVR0lAQH/BAwwCgYIKwYBBQUHAwgwOwYDVR0fBDQwMjAwoC6gLIYq
# aHR0cDovL2NybC5oYXJpY2EuZ3IvSEFSSUNBLVRTQS1TdWItUjEuY3JsMB0GA1Ud
# DgQWBBRLsoQkmg9XUCCD9J/TaP80qaSLcTAOBgNVHQ8BAf8EBAMCB4AwDQYJKoZI
# hvcNAQELBQADggIBABn2icD8Vfp7DIR+oDxeQNyRh4qyBCYkwALXQQuDZij908el
# 4tF00WUaraAabwh6Olhc91gLlBtBW4jpiW9umue3KkPCEMmcRxDJ1FnVXxvYN3XE
# hhbARATdcwZ9ncRXYXf7Y7yB13HvImf0XQ/7kN6fKvPivCbRzkqhWpGXKkeCpIVa
# 2hWMwMCVLMTl04Tduv+IGKKi8gZZqt4KszWdG2Lf/qqlC/L4HHth6H3LnZERyDpr
# zyG+6C6kqdeEHcDRZ4fmpCTSPPihbf4x3qB4ZP6eYoco3/OZXM96PuCa6YmsnBmJ
# lR0j81DJagxQZBfDefnwfGpQdjgeDx3yPeiMt7T62XRd+oKBBXV8xhBXTXYAep5M
# OONXV5SmTlED9XUzH1CS/w9YDVE5stSYbolWvI02U2JEikTGZfdBOA5H5uKEq7o/
# vSlP7ldOKMgN3vkRsjbEy0AFzC5LAM6hi8tWoVFgyvwTeNfynsZBlbltLEUgbEnt
# 6ekj/J5hannvDNUr90j52HOW2rThAQikIBs/g2Yw0QRnB5LiTZmcqfs72j89GqNX
# Z6IeYBB32JGajH/6WLF1cJa5i/gXt0QH8DvRtm2sEiLpu+d5nB9g51tTbZ3enIlJ
# bXgDojPOPNAWckV/lr1huYu0AF/x1YSzPhmnSrKr2Yes4CqNvlngph6U1xLpMIIG
# 5DCCBMygAwIBAgIQSzmpO/63ZRkOww2gji0xLjANBgkqhkiG9w0BAQsFADB1MQsw
# CQYDVQQGEwJHUjE3MDUGA1UECgwuSGVsbGVuaWMgQWNhZGVtaWMgYW5kIFJlc2Vh
# cmNoIEluc3RpdHV0aW9ucyBDQTEtMCsGA1UEAwwkSEFSSUNBIENvZGUgU2lnbmlu
# ZyBSU0EgUm9vdCBDQSAyMDIxMB4XDTIxMDUxNDExMjc1NVoXDTM2MDUxMDExMjc1
# NFowdjELMAkGA1UEBhMCR1IxNzA1BgNVBAoMLkhlbGxlbmljIEFjYWRlbWljIGFu
# ZCBSZXNlYXJjaCBJbnN0aXR1dGlvbnMgQ0ExLjAsBgNVBAMMJUhBUklDQSBUaW1l
# LXN0YW1waW5nIENlcnRpZmljYXRlcyBSU0EwggIiMA0GCSqGSIb3DQEBAQUAA4IC
# DwAwggIKAoICAQCKz/XBOrlXYfZ8JSpxQxfb+ZawuTkZj/45aK7Zs4Dq++AGV/Yj
# mIv72GXEsN1/GHVqnkzihfGlHCKKn6ZSEkdQ154gYPne4dH7NtDqGrbb87sHjOZ8
# Yh//HK8d0NrPu93CNbaUPUySJNwlRZonGzdGcPlMQDFgm5WGxDfI2dGAjGE83xqK
# 8WW7o9WvQavyBlOwMY0Rp/0popy4dIKOgYXCgZ0oljSvEBq6asfsq1kfS/XBmhtZ
# LoEB7ApwItLC5cHABdMwTGwKvH84B3zAZ+yVBspaIQutkokDic17o84rOToAyRdF
# 7sirjW4io4GXGjFkrP31Z/oQB/W+foW7QvDvXY6yCMxLJGmi0GEk8GeqVqM4/aZa
# V8JR5NKhQyi+2L62wRqode+ANlWEBMDnKOwUF7AjKZrw6bFwBmB3pV0Dxu7H7wNG
# 5jm3i9v9lFRdmuZJ2vimmrfiv1HJjxQWpGcwVVQt0dmd+1ybqY2/XV5mcjXwM+gR
# gaq0UXmgyGGgh+VvUB3ICakIUl8u6UorrhsRsIHe3we93DeHBdDyUxcxcFz5liPS
# qtPcJrc5timcz0dl5LohXCBqgW8XYupJeIt48wnS8hdm+ETrTsvrnTvFDojRNBXk
# niRkQQxlVf6TwI8IRyw2HcHAddVMXmtba8y8qe3Ew3j8fWgiYwfEyXSb/QIDAQAB
# o4IBbTCCAWkwEgYDVR0TAQH/BAgwBgEB/wIBADAfBgNVHSMEGDAWgBS0ZBZI6Pxa
# SzMpieuZQLkgtPZhGjBcBggrBgEFBQcBAQRQME4wTAYIKwYBBQUHMAKGQGh0dHA6
# Ly9yZXBvLmhhcmljYS5nci9jZXJ0cy9IQVJJQ0EtQ29kZVNpZ25pbmctUm9vdC0y
# MDIxLVJTQS5jZXIwRAYDVR0gBD0wOzA5BgRVHSAAMDEwLwYIKwYBBQUHAgEWI2h0
# dHA6Ly9yZXBvLmhhcmljYS5nci9kb2N1bWVudHMvQ1BTMBMGA1UdJQQMMAoGCCsG
# AQUFBwMIMEoGA1UdHwRDMEEwP6A9oDuGOWh0dHA6Ly9jcmwuaGFyaWNhLmdyL0hB
# UklDQS1Db2RlU2lnbmluZy1Sb290LTIwMjEtUlNBLmNybDAdBgNVHQ4EFgQUXZX+
# B567/BfLCCX9o3e3dhmtghIwDgYDVR0PAQH/BAQDAgGGMA0GCSqGSIb3DQEBCwUA
# A4ICAQCDQGQzlyyJ4XaNkdtl7pE2Pq4mw18kLuScMv3YZ2/mehQf2/iCvebREVYM
# sWmuU3LGQHXX4dlZve2dtkS3mxzgit4SRfbBoTBZuVs6XRUwkZzZbpW3FoV0diJU
# jvfeBoQkMYJMKsZqa4cootdpYnDTjhnDAZJHw94sm9eVGYW7BjaZ+9yjrrL71kQW
# mTGzPdBXXeF0o1IwRu/X5xcqpgWXW77VaIqDztmW17lOcajiQASr6/OJWFGTfLG+
# sxXADUK4qhmf9V9XyEooblMKrjKPMXgH4afRgNJd4mVpLHk2pb9Z9Y3pfzNxfszx
# EWlSg+N0fx5CkEoY6CbA4IBVzrpI+6LvsOQgu+eaCv5RsfMiaDF9f9+DBEeJQWno
# GurLIbuRSSxPl2FknnqblhOYRr1AfKS5FVdsQ/WaceyiEcX6rYU5op3s5YqaJb6s
# 4INI7AExkoJSTchXP5cpQC7ZSh1j5JR3p4CzfKC0t3gAUuBs6hIGLZ8f5M5mpSYU
# I4XcPbsdozhe0hDzBBNG17r8C6q4AurDn9C0FRsD6zbDdfv+K4uUm6SNdGpRzYE9
# 0jNR/aAT37+sGkumiq8LKFCdsJigOz4nciw5Kn223VBjmaKhGftPMISh+4cTN5GF
# s9dLevw7zBKrqXqITL6+6uvN1OjqDRomDUixQZdtjZtUj0yqHjGCA58wggObAgEB
# MIGKMHYxCzAJBgNVBAYTAkdSMTcwNQYDVQQKDC5IZWxsZW5pYyBBY2FkZW1pYyBh
# bmQgUmVzZWFyY2ggSW5zdGl0dXRpb25zIENBMS4wLAYDVQQDDCVIQVJJQ0EgVGlt
# ZS1zdGFtcGluZyBDZXJ0aWZpY2F0ZXMgUlNBAhB/p30yeLzyharm8oZQ7KxyMAsG
# CWCGSAFlAwQCAaCCAWcwGgYJKoZIhvcNAQkDMQ0GCyqGSIb3DQEJEAEEMBwGCSqG
# SIb3DQEJBTEPFw0yNzAxMDIwNTU5MDVaMCsGCSqGSIb3DQEJNDEeMBwwCwYJYIZI
# AWUDBAIBoQ0GCSqGSIb3DQEBCwUAMC8GCSqGSIb3DQEJBDEiBCDR8+/ns0bygkX8
# p8PpkrTUfd3lgqCC15ZksGrkkD4FmTCBzAYLKoZIhvcNAQkQAi8xgbwwgbkwgbYw
# gbMEIJGaUpz2Th4l64tA5uL2tMuy1MiiWz9SIy0WkmhnieGTMIGOMHqkeDB2MQsw
# CQYDVQQGEwJHUjE3MDUGA1UECgwuSGVsbGVuaWMgQWNhZGVtaWMgYW5kIFJlc2Vh
# cmNoIEluc3RpdHV0aW9ucyBDQTEuMCwGA1UEAwwlSEFSSUNBIFRpbWUtc3RhbXBp
# bmcgQ2VydGlmaWNhdGVzIFJTQQIQf6d9Mni88oWq5vKGUOyscjANBgkqhkiG9w0B
# AQsFAASCAYBhkTXZna+ItVsdi9hPp3X0k+/kiSixWN7omWyGIW/uO3WqK1/gUJJk
# 1gd2tDgkFV9XAPNsCozcNsgXRxdw+BT6hXmOeOJcZE+URB3+uZOIyvfm9NyIbin2
# Eg/5fQNNfKWM/OSOW4C5fDHywU0hlR+MwOnYAHrnM7Kif8caGH73yuU0bWWO/2X/
# 7x3zkBKH73BPNZsOOZfvfIrmnwQVhDdYcZQ7MD6/9X/bkSdtjWxaGZMvLXIkBG19
# 7+uenFUO1HoR23C+njQM+wDQiN5gpR5oQKU6TV+9jCG5sAyl/rtvn6vuaBbb3i+K
# ixnm8xEjxCm4rikI+g1RcSiC0Cgil4e3br4EYAASgfareYliAKh0jugRHizInbkE
# lgNgkoExnWKMPPVp5wy4pvIrK9ZzhtHrChQntdcvqW3OC7j11EP8joYNtoISuhlS
# um5cgKgun0IQ1zrgypnNgMciSae8tFgqUAysVYP3UQ7VHZhks5Xc7brzvmdFyqNL
# 2fZU8Y1RQOQ=
# SIG # End signature block
