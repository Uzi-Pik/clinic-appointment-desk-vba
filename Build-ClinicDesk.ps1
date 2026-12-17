[CmdletBinding()]
param([switch]$SkipTests, [string]$OutputPath)
$ErrorActionPreference = 'Stop'
if (-not $OutputPath) { $OutputPath = Join-Path $PSScriptRoot 'Clinic-Desk.xlsm' }
$OutputPath = [IO.Path]::GetFullPath($OutputPath)
if ([IO.Path]::GetExtension($OutputPath) -ine '.xlsm') { throw 'OutputPath must end in .xlsm.' }
if (Test-Path -LiteralPath $OutputPath) { throw "Output already exists: $OutputPath" }
if (-not (Test-Path -LiteralPath (Split-Path -Parent $OutputPath) -PathType Container)) { throw 'Create the output directory first.' }

function OleColor([string]$hex) {
    return [Convert]::ToInt32($hex.Substring(0,2),16) + 256*[Convert]::ToInt32($hex.Substring(2,2),16) + 65536*[Convert]::ToInt32($hex.Substring(4,2),16)
}

$excel = $seedBook = $workbook = $component = $designer = $control = $project = $null
$done = $false
$tmp = Join-Path (Split-Path -Parent $OutputPath) ('.clinic-' + [Guid]::NewGuid().ToString('N') + '.xlsm')
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3 # Do not run macros from the input workbook.
    $seed = Join-Path $PSScriptRoot 'Clinic-Desk-Preview.xlsx'
    $seedBook = $excel.Workbooks.Open($seed, 0, $true)
    # Copy all worksheets together into a new workbook owned by this Excel session.
    $seedBook.Worksheets.Copy()
    $workbook = $excel.ActiveWorkbook
    if ($workbook.Name -eq $seedBook.Name) { throw 'Excel did not create a working copy.' }
    $seedBook.Close($false)
    if ($workbook.Date1904) { throw 'The seed requires the 1900 date system.' }
    try { $project = $workbook.VBProject; $null = $project.VBComponents.Count }
    catch { throw 'Excel blocked access to this workbook VBA project. See the Trust Center instructions in README; no security settings were changed.' }
    [void]$project.VBComponents.Import((Join-Path $PSScriptRoot 'src\ClinicStore.bas'))
    if (-not $SkipTests) { [void]$project.VBComponents.Import((Join-Path $PSScriptRoot 'tests\ClinicChecks.bas')) }
    $component = $project.VBComponents.Add(3) # vbext_ct_MSForm
    $component.Name = 'frmDesk'
    $designer = $component.Designer
    $component.Properties.Item('Caption').Value = 'Clinic appointment desk'
    $component.Properties.Item('Width').Value = 794
    $component.Properties.Item('Height').Value = 570
    $component.Properties.Item('BackColor').Value = OleColor 'FFFFFF'
    $prog = @{Label='Forms.Label.1'; List='Forms.ListBox.1'; Text='Forms.TextBox.1'; Combo='Forms.ComboBox.1'; Button='Forms.CommandButton.1'}
    foreach ($item in (Import-Csv -LiteralPath (Join-Path $PSScriptRoot 'src\form-layout.csv'))) {
        $control = $designer.Controls.Add($prog[$item.Type], $item.Name, $true)
        $control.Left = [single]$item.Left
        $control.Top = [single]$item.Top
        $control.Width = [single]$item.Width
        $control.Height = [single]$item.Height
        $control.Font.Name = 'Calibri'
        $control.Font.Size = 11
        $control.ForeColor = OleColor '251F21'
        if ($item.Type -in @('Label','Button')) { $control.Caption = $item.Text }
        if ($item.Tab -ne '') { $control.TabIndex = [int]$item.Tab }
        if ($item.Type -eq 'Combo') { $control.Style = 2; $control.ListRows = 12 }
        if ($item.Type -eq 'List') {
            $control.IntegralHeight = $false
            $control.ColumnCount = @{lstSchedule=8;lstSlots=2;lstWait=5}[$item.Name]
            $control.Font.Size = 10
        }
        switch ($item.Role) {
            'title' { $control.Font.Size = 22; $control.Font.Bold = $true }
            'heading' { $control.Font.Size = 15; $control.Font.Bold = $true }
            'metadata' { $control.Font.Size = 10; $control.ForeColor = OleColor '585254' }
            'accent' { $control.ForeColor = OleColor '24645A'; $control.Font.Bold = $true; $control.WordWrap = $true }
            'band' { $control.BackStyle = 1; $control.BackColor = OleColor 'E8F2EE'; $control.ForeColor = OleColor '24645A'; $control.Font.Bold = $true; $control.Font.Size = 10 }
            'primary' { $control.BackColor = OleColor '24645A'; $control.ForeColor = OleColor 'FFFFFF'; $control.Font.Bold = $true }
            'secondary' { $control.BackColor = OleColor 'F4EFEC'; $control.Font.Size = 10 }
        }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($control)
        $control = $null
    }
    $module = $component.CodeModule
    $module.AddFromString([IO.File]::ReadAllText((Join-Path $PSScriptRoot 'src\frmDesk.code.txt')))
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($module)
    $module = $null
    if (-not $SkipTests) {
        # The checks run explicitly against this workbook before saving, then reset modified demo rows.
        # AutomationSecurity stays at ForceDisable for files opened by this process.
        $check = $excel.Run("'$($workbook.Name)'!RunClinicChecks")
        if ($check -ne 'PASS: clinic integration checks') { throw "Excel checks did not pass: $check" }
        Write-Output $check
        $project.VBComponents.Remove($project.VBComponents.Item('ClinicChecks'))
    }
    $workbook.SaveAs($tmp, 52) # xlOpenXMLWorkbookMacroEnabled
    $workbook.Close($false)
    Move-Item -LiteralPath $tmp -Destination $OutputPath
    $done = $true
    Write-Output "Built $OutputPath"
}
finally {
    if ($workbook) { try { $workbook.Close($false) } catch {} }
    if ($excel) { try { $excel.Quit() } catch {} }
    foreach ($obj in @($control,$designer,$component,$project,$workbook,$seedBook,$excel)) {
        if ($null -ne $obj -and [Runtime.InteropServices.Marshal]::IsComObject($obj)) {
            try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj) } catch {}
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if (-not $done -and (Test-Path -LiteralPath $tmp)) { Remove-Item -LiteralPath $tmp }
}
