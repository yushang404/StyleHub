#Requires -Version 5.1
<#
.SYNOPSIS
    StyleHub V1.2 场景样式库验收脚本（离线、PowerShell 5.1、可重复）。

.DESCRIPTION
    针对已安装（或暂存注册）的 StyleHub V1.2 验证：
      A1 样式库切换（任务窗格原生下拉）
      A2 分类筛选（原生下拉 CB_SETCURSEL + CBN_SELCHANGE，卡片与列表同步刷新）
      A3 单击横向卡片应用到当前选区
      A4 单步撤销
      A5 空样式库兼容
    临时库写入 %APPDATA%\StyleHub\libraries.json，结束后按备份恢复。

.NOTES
    不修改 Normal.dotm、MathType、Zotero，不降低宏安全级别。
    必须使用 powershell.exe（5.1）运行：PS7 无法加载 GAC 中的 Word Interop。
#>
param(
    [string]$ReportPath = "",
    [string]$ScreenshotPath = ""
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Drawing

Add-Type -TypeDefinition @"
using System;
using System.Text;
using System.Collections.Generic;
using System.Runtime.InteropServices;
public static class StyleHubV12Native
{
    public delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumProc cb, IntPtr l);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr h, uint m, IntPtr w, StringBuilder l);
    [DllImport("user32.dll")] public static extern IntPtr GetParent(IntPtr h);
    [DllImport("user32.dll")] public static extern int GetDlgCtrlID(IntPtr h);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr a, int x, int y, int w, int hh, uint f);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern void mouse_event(uint f, uint dx, uint dy, uint d, UIntPtr e);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left; public int Top; public int Right; public int Bottom; }

    public const uint CB_GETCOUNT = 0x0146;
    public const uint CB_GETCURSEL = 0x0147;
    public const uint CB_GETLBTEXT = 0x0148;
    public const uint CB_SETCURSEL = 0x014E;
    public const uint WM_COMMAND = 0x0111;
    public const int CBN_SELCHANGE = 1;

    public static List<IntPtr> Combos(IntPtr parent)
    {
        var res = new List<IntPtr>();
        EnumChildWindows(parent, delegate(IntPtr h, IntPtr l)
        {
            var c = new StringBuilder(256);
            GetClassName(h, c, 256);
            if (c.ToString().Contains("COMBOBOX")) res.Add(h);
            return true;
        }, IntPtr.Zero);
        return res;
    }

    public static int Count(IntPtr h) { return (int)SendMessage(h, CB_GETCOUNT, IntPtr.Zero, IntPtr.Zero); }
    public static int Selected(IntPtr h) { return (int)SendMessage(h, CB_GETCURSEL, IntPtr.Zero, IntPtr.Zero); }

    public static string ItemText(IntPtr h, int i)
    {
        var buf = new StringBuilder(512);
        SendMessage(h, CB_GETLBTEXT, (IntPtr)i, buf);
        return buf.ToString();
    }

    public static void Select(IntPtr h, int index)
    {
        SendMessage(h, CB_SETCURSEL, (IntPtr)index, IntPtr.Zero);
        IntPtr parent = GetParent(h);
        int id = GetDlgCtrlID(h);
        IntPtr wparam = (IntPtr)((id & 0xFFFF) | (CBN_SELCHANGE << 16));
        SendMessage(parent, WM_COMMAND, wparam, h);
    }
}
"@

function Get-AllElements($root)
{
    return @($root.FindAll([System.Windows.Automation.TreeScope]::Descendants,
        [System.Windows.Automation.Condition]::TrueCondition))
}

function Click-Rect([double]$left, [double]$top, [double]$width, [double]$height)
{
    $x = [int]($left + $width / 2)
    $y = [int]($top + $height / 2)
    [StyleHubV12Native]::SetCursorPos($x, $y) | Out-Null
    Start-Sleep -Milliseconds 180
    [StyleHubV12Native]::mouse_event(0x0002, 0, 0, 0, [UIntPtr]::Zero)
    [StyleHubV12Native]::mouse_event(0x0004, 0, 0, 0, [UIntPtr]::Zero)
}

$lines = New-Object System.Collections.Generic.List[string]
$app = $null
$doc = $null
$libPath = Join-Path $env:APPDATA "StyleHub\libraries.json"
$cfgPath = Join-Path $env:APPDATA "StyleHub\config.json"
$backupLib = $libPath + ".v12accept.bak"
$backupCfg = $cfgPath + ".v12accept.bak"

try
{
    Copy-Item $libPath $backupLib -Force
    Copy-Item $cfgPath $backupCfg -Force

    $json = [IO.File]::ReadAllText($libPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $baseline = $json.Libraries | Where-Object { $_.Id -eq "lib_82a22a6fde9e" } | Select-Object -First 1
    if (-not $baseline) { throw "未找到默认样式库" }
    $sampleFormat = $baseline.Styles[0].Format

    $libId = "lib_v12accept_" + [Guid]::NewGuid().ToString("N").Substring(0, 6)
    $libName = "V12验收_" + [Guid]::NewGuid().ToString("N").Substring(0, 4)
    $lib = [pscustomobject]@{
        CreatedAt = "2026-11-30 04:00:00"; Description = "V1.2 验收临时库"; Id = $libId; Name = $libName
        Styles = @(
            [pscustomobject]@{ Category="标题"; CollectedAt="2026-11-30 04:00:00"; Format=$sampleFormat; Id="sty_a"; IsQuickStyle=$false; Kind=1; Name="V12章节标题"; SourceDocument="accept" },
            [pscustomobject]@{ Category="正文"; CollectedAt="2026-11-30 04:00:00"; Format=$sampleFormat; Id="sty_b"; IsQuickStyle=$true; Kind=1; Name="V12正文样式"; SourceDocument="accept" }
        )
        TemplateFileName = ($libId + ".dotx"); UpdatedAt = "2026-11-30 04:00:00"
    }
    $emptyId = "lib_v12empty_" + [Guid]::NewGuid().ToString("N").Substring(0, 6)
    $emptyName = "V12空库_" + [Guid]::NewGuid().ToString("N").Substring(0, 4)
    $empty = [pscustomobject]@{
        CreatedAt = "2026-11-30 04:00:00"; Description = "V1.2 空库"; Id = $emptyId; Name = $emptyName
        Styles = @(); TemplateFileName = ($emptyId + ".dotx"); UpdatedAt = "2026-11-30 04:00:00"
    }
    $tmpLib = $json.Libraries
    $json.Libraries = @($tmpLib) + $lib + $empty
    [IO.File]::WriteAllText($libPath, ($json | ConvertTo-Json -Depth 12), (New-Object Text.UTF8Encoding($false)))

    $cfg = [IO.File]::ReadAllText($cfgPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
    $cfg.ActiveLibraryId = "lib_82a22a6fde9e"
    [IO.File]::WriteAllText($cfgPath, ($cfg | ConvertTo-Json), (New-Object Text.UTF8Encoding($false)))

    # 为临时库生成真实 DOTX（验收夹具），否则应用样式时无模板可复制。
    $templatesDir = Join-Path $env:APPDATA "StyleHub\templates"
    $baseDotx = Join-Path $templatesDir "lib_82a22a6fde9e.dotx"
    $newDotx = Join-Path $templatesDir ($libId + ".dotx")
    $fixtureWord = $null
    $fixtureDoc = $null
    try
    {
        Copy-Item -LiteralPath $baseDotx -Destination $newDotx -Force
        $fixtureWord = New-Object -ComObject Word.Application
        $fixtureWord.Visible = $false
        $fixtureWord.DisplayAlerts = 0
        $fixtureDoc = $fixtureWord.Documents.Open($newDotx, $false, $false)

        $stBody = $fixtureDoc.Styles.Add("V12正文样式", 1)
        $stBody.Font.NameFarEast = "宋体"
        $stBody.Font.NameAscii = "Times New Roman"
        $stBody.Font.Size = 12
        $stBody.ParagraphFormat.FirstLineIndent = 21
        $stBody.ParagraphFormat.LineSpacingRule = 4
        $stBody.ParagraphFormat.LineSpacing = 18

        $stHead = $fixtureDoc.Styles.Add("V12章节标题", 1)
        $stHead.Font.NameFarEast = "黑体"
        $stHead.Font.NameAscii = "Times New Roman"
        $stHead.Font.Size = 16
        $stHead.Font.Bold = $true

        $fixtureDoc.Save()
        $lines.Add("FIXTURE_DOTX=" + [int](Test-Path $newDotx) + " " + $newDotx)
    }
    finally
    {
        if ($fixtureDoc) { try { $fixtureDoc.Close(0) } catch { } }
        if ($fixtureWord) { try { $fixtureWord.Quit(0) } catch { }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fixtureWord) }
        Start-Sleep -Milliseconds 800
    }
    $beforeIds = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
    $app = New-Object -ComObject Word.Application
    $app.Visible = $true
    $app.DisplayAlerts = 0
    $doc = $app.Documents.Add()
    $doc.Content.Text = "StyleHub V1.2 验收"
    $doc.Content.Select()
    Start-Sleep -Seconds 3

    $proc = Get-Process WINWORD -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowHandle -ne 0 -and ($beforeIds -notcontains $_.Id) } |
        Sort-Object StartTime -Descending | Select-Object -First 1
    if (-not $proc) { throw "未找到新启动的 Word 窗口" }

    [StyleHubV12Native]::SetWindowPos($proc.MainWindowHandle, [IntPtr]::Zero, -2555, 5, 1690, 1030, 0x0040) | Out-Null
    [StyleHubV12Native]::SetForegroundWindow($proc.MainWindowHandle) | Out-Null
    Start-Sleep -Milliseconds 1500

    $root = [System.Windows.Automation.AutomationElement]::FromHandle($proc.MainWindowHandle)

    foreach ($el in (Get-AllElements $root))
    {
        try
        {
            if ($el.Current.ControlType.ProgrammaticName -eq "ControlType.TabItem" -and $el.Current.Name -eq "样式中心")
            {
                $el.GetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern).Select()
                break
            }
        }
        catch { }
    }
    Start-Sleep -Milliseconds 1200

    $paneBtn = (Get-AllElements $root) | Where-Object {
        try { $_.Current.Name -eq "打开样式库" -and $_.Current.ControlType.ProgrammaticName -eq "ControlType.Button" } catch { $false }
    } | Select-Object -First 1
    $lines.Add("T1_TAB_AND_PANE_BTN=" + [int]($null -ne $paneBtn))
    if (-not $paneBtn) { throw "未找到[打开样式库]按钮" }
    $tp = $paneBtn.GetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern)
    if ($tp.Current.ToggleState -ne [System.Windows.Automation.ToggleState]::On) { $tp.Toggle() }
    Start-Sleep -Seconds 2

    $pane = $null
    foreach ($el in (Get-AllElements $root))
    {
        try
        {
            if ($el.Current.Name -eq "StyleHub 样式中心" -and $el.Current.ControlType.ProgrammaticName -match "Window|Custom")
            {
                $pane = $el; break
            }
        }
        catch { }
    }
    if (-not $pane) { throw "任务窗格未出现" }
    $paneHwnd = [IntPtr]$pane.Current.NativeWindowHandle
    $lines.Add("PANE_FOUND=1")

    $combos = [StyleHubV12Native]::Combos($paneHwnd)
    $lines.Add("COMBO_COUNT=" + $combos.Count)
    if ($combos.Count -lt 3) { throw "任务窗格下拉框数量不足" }
    $comboLib = $combos[0]; $comboCat = $combos[2]

    for ($i = 0; $i -lt $combos.Count; $i++)
    {
        $items = @()
        for ($k = 0; $k -lt [StyleHubV12Native]::Count($combos[$i]); $k++) { $items += [StyleHubV12Native]::ItemText($combos[$i], $k) }
        $lines.Add("COMBO$i=" + ($items -join "|") + " SEL=" + [StyleHubV12Native]::Selected($combos[$i]))
    }

    # A1 切换样式库
    $libTarget = -1
    for ($i = 0; $i -lt [StyleHubV12Native]::Count($comboLib); $i++) { if ([StyleHubV12Native]::ItemText($comboLib, $i) -eq $libName) { $libTarget = $i; break } }
    $lines.Add("A1_TARGET_INDEX=" + $libTarget)
    if ($libTarget -lt 0) { throw "下拉框中没有临时库" }
    [StyleHubV12Native]::Select($comboLib, $libTarget)
    Start-Sleep -Milliseconds 1500
    $lines.Add("A1_SELECTED=" + [StyleHubV12Native]::ItemText($comboLib, [StyleHubV12Native]::Selected($comboLib)))
    $paneText1 = @((Get-AllElements $pane) | ForEach-Object { try { $_.Current.Name } catch { } })
    $lines.Add("A1_STATUS=" + (@($paneText1 | Where-Object { $_ -like "当前样式库：*" }) -join " / "))
    $lines.Add("A1_OK=" + [int](@($paneText1 | Where-Object { $_ -like ("当前样式库：" + $libName + "*") }).Count -gt 0))

    # A2 分类筛选：选择“标题”
    $catTarget = -1
    for ($i = 0; $i -lt [StyleHubV12Native]::Count($comboCat); $i++) { if ([StyleHubV12Native]::ItemText($comboCat, $i) -eq "标题") { $catTarget = $i; break } }
    $lines.Add("A2_TARGET_INDEX=" + $catTarget)
    if ($catTarget -lt 0) { throw "分类下拉框中没有[标题]" }
    [StyleHubV12Native]::Select($comboCat, $catTarget)
    Start-Sleep -Milliseconds 1500
    $paneText2 = @((Get-AllElements $pane) | ForEach-Object { try { $_.Current.Name } catch { } })
    $lines.Add("A2_SELECTED=" + [StyleHubV12Native]::ItemText($comboCat, [StyleHubV12Native]::Selected($comboCat)))
    $lines.Add("A2_STATUS=" + (@($paneText2 | Where-Object { $_ -like "当前样式库：*" }) -join " / "))
    $lines.Add("A2_HEADING_CARD=" + [int](@($paneText2 | Where-Object { $_ -match "V12章节标题" }).Count -gt 0))
    $lines.Add("A2_BODY_CARD_HIDDEN=" + [int](@($paneText2 | Where-Object { $_ -match "V12正文样式" }).Count -eq 0))
    $lines.Add("A2_OK=" + [int](@($paneText2 | Where-Object { $_ -like "当前样式库：*（显示 1/2 个样式）" }).Count -gt 0))

    # 还原分类为“全部分类”
    [StyleHubV12Native]::Select($comboCat, 0)
    Start-Sleep -Milliseconds 1200

    # A3 单击卡片
    $before = $doc.Paragraphs.Item(1).Style.NameLocal
    $paneRect = $pane.Current.BoundingRectangle
    $cards = @()
    $cardEl = $null
    foreach ($el in (Get-AllElements $pane))
    {
        try
        {
            $n = $el.Current.Name; $r = $el.Current.BoundingRectangle
            if ($n -match "V12正文样式" -and $r.Width -gt 50 -and $r.Width -lt 220 -and ($r.Top - $paneRect.Top) -lt 130)
            {
                $cards += $r
                if (-not $cardEl) { $cardEl = $el }
            }
        }
        catch { }
    }
    $lines.Add("A3_CARD_COUNT=" + $cards.Count)
    $lines.Add("A3_BEFORE=" + $before)
    $invoked = $false
    if ($cardEl)
    {
        try
        {
            $cardEl.GetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern).Invoke()
            $invoked = $true
        }
        catch { $lines.Add("A3_INVOKE_FALLBACK=" + $_.Exception.Message) }
    }
    $lines.Add("A3_UIA_INVOKED=" + [int]$invoked)
    if (-not $invoked -and $cards.Count -gt 0)
    {
        [StyleHubV12Native]::SetForegroundWindow($proc.MainWindowHandle) | Out-Null
        Click-Rect $cards[0].Left $cards[0].Top $cards[0].Width $cards[0].Height
    }
    Start-Sleep -Milliseconds 1800
    $after = $doc.Paragraphs.Item(1).Style.NameLocal
    $lines.Add("A3_AFTER=" + $after)
    $lines.Add("A3_FONT=" + $doc.Paragraphs.Item(1).Range.Font.NameFarEast + "/" + $doc.Paragraphs.Item(1).Range.Font.Size)
    $lines.Add("A3_OK=" + [int]($after -eq "V12正文样式"))

    # A4 单步撤销
    $doc.Undo()
    Start-Sleep -Milliseconds 900
    $undoStyle = $doc.Paragraphs.Item(1).Style.NameLocal
    $lines.Add("A4_UNDO=" + $undoStyle)
    $lines.Add("A4_OK=" + [int]($undoStyle -eq $before))

    if ($ScreenshotPath)
    {
        $r = New-Object StyleHubV12Native+RECT
        [StyleHubV12Native]::GetWindowRect($proc.MainWindowHandle, [ref]$r) | Out-Null
        $w = $r.Right - $r.Left; $h = $r.Bottom - $r.Top
        $bmp = New-Object System.Drawing.Bitmap($w, $h)
        $g = [System.Drawing.Graphics]::FromImage($bmp)
        $g.CopyFromScreen($r.Left, $r.Top, 0, 0, (New-Object System.Drawing.Size($w, $h)))
        $g.Dispose()
        $shot = 1
        $bmp.Save($ScreenshotPath, [System.Drawing.Imaging.ImageFormat]::Png)
        $bmp.Dispose()
        $lines.Add("SCREENSHOT=" + [int]$shot + " " + $ScreenshotPath)
    }

    # A5 空样式库
    $emptyTarget = -1
    for ($i = 0; $i -lt [StyleHubV12Native]::Count($comboLib); $i++) { if ([StyleHubV12Native]::ItemText($comboLib, $i) -eq $emptyName) { $emptyTarget = $i; break } }
    $lines.Add("A5_TARGET_INDEX=" + $emptyTarget)
    if ($emptyTarget -ge 0)
    {
        [StyleHubV12Native]::Select($comboLib, $emptyTarget)
        Start-Sleep -Milliseconds 1500
        $paneText3 = @((Get-AllElements $pane) | ForEach-Object { try { $_.Current.Name } catch { } })
        $lines.Add("A5_SELECTED=" + [StyleHubV12Native]::ItemText($comboLib, [StyleHubV12Native]::Selected($comboLib)))
        $lines.Add("A5_STATUS=" + (@($paneText3 | Where-Object { $_ -like "当前样式库：*" }) -join " / "))
        $lines.Add("A5_EMPTY_PROMPT=" + [int](@($paneText3 | Where-Object { $_ -match "当前样式库为空|当前筛选下暂无样式" }).Count -gt 0))
        $lines.Add("A5_PLUGIN_ALIVE=" + [int](@($app.COMAddIns | Where-Object { $_.ProgID -like "*StyleHub*" -and $_.Connect }).Count -gt 0))
    }

    $logPath = Join-Path $env:APPDATA "StyleHub\logs\stylehub.log"
    if (Test-Path $logPath)
    {
        $lines.Add("LOG_TAIL:")
        foreach ($l in (Get-Content $logPath -Tail 6 -Encoding UTF8)) { $lines.Add($l) }
    }
}
catch
{
    $lines.Add("ERROR=" + $_.Exception.Message)
}
finally
{
    if ($doc) { try { $doc.Close(0) } catch { } }
    if ($app)
    {
        try { $app.Quit(0) } catch { }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    Start-Sleep -Milliseconds 1400

    if ($newDotx -and (Test-Path $newDotx)) { Remove-Item -LiteralPath $newDotx -Force -ErrorAction SilentlyContinue }
    $emptyDotx = Join-Path $env:APPDATA ("StyleHub\templates\" + $emptyId + ".dotx")
    if ($emptyDotx -and (Test-Path $emptyDotx)) { Remove-Item -LiteralPath $emptyDotx -Force -ErrorAction SilentlyContinue }
    if ($fixtureWord) { try { $fixtureWord.Quit(0) } catch { }; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($fixtureWord) }
    Start-Sleep -Milliseconds 800
    if (Test-Path $backupLib) { Move-Item -LiteralPath $backupLib -Destination $libPath -Force }
    if (Test-Path $backupCfg) { Move-Item -LiteralPath $backupCfg -Destination $cfgPath -Force }
    $lines.Add("DATA_RESTORED=" + [int]((Test-Path $libPath) -and (Test-Path $cfgPath)))

    Get-Process WINWORD -ErrorAction SilentlyContinue |
        Where-Object { $_.MainWindowHandle -eq 0 } |
        ForEach-Object {
            $c = Get-CimInstance Win32_Process -Filter ("ProcessId=" + $_.Id)
            if ($c.CommandLine -like "*/Automation -Embedding*") { Stop-Process -Id $_.Id -Force -ErrorAction SilentlyContinue }
        }
    Start-Sleep -Milliseconds 2000
    $lines.Add("WINWORD_COUNT=" + @(Get-Process WINWORD -ErrorAction SilentlyContinue).Count)
}

if ($ReportPath) { $lines | Set-Content -LiteralPath $ReportPath -Encoding UTF8 }
$lines | ForEach-Object { Write-Output $_ }
