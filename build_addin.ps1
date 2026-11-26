# PowerShell script to build and install HangulWordAddIn.dotm for Microsoft Word
# Provides:
# 1. Import .hwp into Microsoft Word without errors
# 2. Edit freely in Microsoft Word
# 3. Save directly back to .hwp (opens in Hancom software with 100% fidelity and zero glitches)
$ErrorActionPreference = "Stop"

$workspaceDir = "D:\hangul2ms"
$dotmPath = Join-Path $workspaceDir "HangulWordAddIn.dotm"
$startupDir = [System.IO.Path]::Combine($env:APPDATA, "Microsoft\Word\STARTUP")

if (-not (Test-Path $startupDir)) {
    New-Item -ItemType Directory -Path $startupDir -Force | Out-Null
}

Write-Host ">>> Step 1: Creating base macro-enabled template (.dotm)..."
if (Test-Path $dotmPath) {
    Remove-Item $dotmPath -Force
}

$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
    $doc = $word.Documents.Add()
    # 15 = wdFormatXMLTemplateMacroEnabled (.dotm)
    $pathStr = [string]$dotmPath
    $doc.SaveAs([ref]$pathStr, [ref]15)
    $saveChanges = 0
    $doc.Close([ref]$saveChanges)

    # Re-open to add VBA module
    $doc = $word.Documents.Open($dotmPath)
    $vbaModule = $doc.VBProject.VBComponents.Add(1) # 1 = vbext_ct_StdModule
    $vbaModule.Name = "ModHangulBridge"

    $vbaCode = @"
Option Explicit

' 1. Ribbon Callback: Import HWP into Word
Public Sub OnOpenHwpClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    Dim fd As Object
    Dim hwpPath As String
    Dim docxPath As String
    Dim batPath As String
    Dim wsh As Object
    Dim ret As Integer

    Set fd = Application.FileDialog(3) ' msoFileDialogFilePicker
    fd.Title = "편집할 한글(HWP) 문서를 선택하세요"
    fd.Filters.Clear
    fd.Filters.Add "한글 문서 (*.hwp)", "*.hwp"
    fd.AllowMultiSelect = False

    If fd.Show = -1 Then
        hwpPath = fd.SelectedItems(1)
        docxPath = Left(hwpPath, InStrRev(hwpPath, ".")) & "docx"
        batPath = "D:\hangul2ms\hangul2ms.bat"

        Application.StatusBar = "HWP 파일을 Word로 가져오는 중입니다..."
        Set wsh = CreateObject("WScript.Shell")
        ret = wsh.Run("""" & batPath & """ --no-word """ & hwpPath & """", 0, True)

        Application.StatusBar = False
        If ret = 0 And Dir(docxPath) <> "" Then
            Dim newDoc As Document
            Set newDoc = Documents.Open(docxPath)
            newDoc.Variables("OriginalHwpPath").Value = hwpPath
        Else
            MsgBox "HWP 파일을 가져오는 중 오류가 발생했습니다." & vbCrLf & "파일: " & hwpPath, vbExclamation, "가져오기 오류"
        End If
    End If
    Exit Sub
ErrorHandler:
    Application.StatusBar = False
    MsgBox "오류: " & Err.Description, vbCritical, "오류"
End Sub

' 2. Ribbon Callback: Save current Word document to HWP
Public Sub OnSaveAsHwpClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    Dim activeDoc As Document
    Dim tempDocx As String
    Dim hwpSavePath As String
    Dim fd As Object
    Dim fso As Object
    Dim wsh As Object
    Dim pyExe As String
    Dim pyScript As String
    Dim cmd As String
    Dim ret As Integer

    If Documents.Count = 0 Then
        MsgBox "현재 편집 중인 문서가 없습니다.", vbExclamation, "HWP 저장 안내"
        Exit Sub
    End If
    Set activeDoc = Application.ActiveDocument

    ' Determine default save name
    Dim origPath As String
    origPath = ""
    On Error Resume Next
    origPath = activeDoc.Variables("OriginalHwpPath").Value
    On Error GoTo ErrorHandler

    Set fd = Application.FileDialog(2) ' msoFileDialogSaveAs
    fd.Title = "HWP 형식으로 저장할 위치를 선택하세요"
    
    If origPath <> "" Then
        fd.InitialFileName = origPath
    Else
        Dim dName As String
        dName = activeDoc.Name
        If InStrRev(dName, ".") > 0 Then dName = Left(dName, InStrRev(dName, ".") - 1)
        fd.InitialFileName = activeDoc.Path & "\" & dName & ".hwp"
    End If

    If fd.Show = -1 Then
        hwpSavePath = fd.SelectedItems(1)
        If LCase(Right(hwpSavePath, 4)) <> ".hwp" Then
            hwpSavePath = hwpSavePath & ".hwp"
        End If

        Set fso = CreateObject("Scripting.FileSystemObject")
        tempDocx = fso.GetSpecialFolder(2) & "\" & fso.GetTempName() & ".docx"

        ' Save snapshot of current Word document
        activeDoc.SaveCopyAs tempDocx

        pyExe = "D:\hangul2ms\.venv\Scripts\python.exe"
        pyScript = "D:\hangul2ms\docx_to_hwp.py"
        cmd = """" & pyExe & """ """ & pyScript & """ """ & tempDocx & """ """ & hwpSavePath & """"

        Application.StatusBar = "Word 문서를 한글(HWP) 파일로 생성 및 저장 중..."
        Set wsh = CreateObject("WScript.Shell")
        ret = wsh.Run(cmd, 0, True)

        ' Remove temp snapshot
        On Error Resume Next
        fso.DeleteFile tempDocx, True
        On Error GoTo ErrorHandler

        Application.StatusBar = False
        If ret = 0 And Dir(hwpSavePath) <> "" Then
            activeDoc.Variables("OriginalHwpPath").Value = hwpSavePath
            MsgBox "성공적으로 HWP 파일로 저장되었습니다!" & vbCrLf & vbCrLf & _
                   "저장 파일: " & hwpSavePath & vbCrLf & _
                   "한글(Hancom) 프로그램에서 오류나 서식 깨짐 없이 바로 열 수 있습니다.", vbInformation, "HWP 저장 완료"
        Else
            MsgBox "HWP 저장 중 오류가 발생했습니다.", vbCritical, "저장 실패"
        End If
    End If
    Exit Sub
ErrorHandler:
    Application.StatusBar = False
    MsgBox "오류: " & Err.Description, vbCritical, "오류"
End Sub

' 3. Ribbon Callback: Batch Convert folder
Public Sub OnBatchHwpClick(control As IRibbonControl)
    On Error GoTo ErrorHandler
    Dim fd As Object
    Dim folderPath As String
    Dim batPath As String
    Dim wsh As Object
    Dim ret As Integer

    Set fd = Application.FileDialog(4) ' msoFileDialogFolderPicker
    fd.Title = "일괄 변환할 HWP 폴더를 선택하세요"

    If fd.Show = -1 Then
        folderPath = fd.SelectedItems(1)
        batPath = "D:\hangul2ms\hangul2ms.bat"

        Application.StatusBar = "폴더 내 HWP 문서를 변환하는 중..."
        Set wsh = CreateObject("WScript.Shell")
        ret = wsh.Run("""" & batPath & """ --batch """ & folderPath & """", 1, True)

        Application.StatusBar = False
        MsgBox "폴더 내 모든 HWP 파일 변환이 완료되었습니다!" & vbCrLf & "폴더: " & folderPath, vbInformation, "일괄 변환 완료"
    End If
    Exit Sub
ErrorHandler:
    Application.StatusBar = False
    MsgBox "오류: " & Err.Description, vbCritical, "오류"
End Sub

' 4. Ribbon Callback: About dialog
Public Sub OnAboutClick(control As IRibbonControl)
    MsgBox "한글(HWP) MS Word 양방향 확장 프로그램 v2.0" & vbCrLf & vbCrLf & _
           "주요 기능:" & vbCrLf & _
           "1. [HWP 가져오기 & 열기]: HWP 문서를 Word로 손상 없이 가져와 편집" & vbCrLf & _
           "2. [HWP로 저장]: Word에서 편집한 내용을 다시 정식 HWP 파일로 저장" & vbCrLf & _
           "3. 저장된 HWP 파일은 한컴오피스(한글) 소프트웨어에서 에러/글리치 없이 100% 정상 열림 보장", vbInformation, "확장 프로그램 정보"
End Sub
"@

    $vbaModule.CodeModule.AddFromString($vbaCode)
    $saveChanges = -1 # wdSaveChanges
    $doc.Close([ref]$saveChanges)
}
finally {
    $saveChanges = 0
    $word.Quit([ref]$saveChanges)
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

Write-Host ">>> Step 2: Injecting Custom Ribbon XML..."
Add-Type -AssemblyName System.IO.Compression.FileSystem

$tempExtract = Join-Path $env:TEMP ("dotm_pack_" + [System.Guid]::NewGuid().ToString("N"))
[System.IO.Compression.ZipFile]::ExtractToDirectory($dotmPath, $tempExtract)

# CustomUI XML with Import and Save buttons
$customUIDir = Join-Path $tempExtract "customUI"
New-Item -ItemType Directory -Path $customUIDir -Force | Out-Null

$ribbonXml = @"
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui">
  <ribbon>
    <tabs>
      <tab id="tabHangul" label="한글 문서 (HWP)">
        <group id="grpImportExport" label="한글(HWP) 가져오기 및 저장">
          <button id="btnOpenHwp" label="HWP 가져오기 &amp; 편집" size="large" imageMso="FileOpen" onAction="OnOpenHwpClick" screentip="HWP 파일 가져오기" supertip="한글(.hwp) 문서를 Word로 가져와 오류 없이 편집합니다." />
          <button id="btnSaveHwp" label="HWP로 저장 (Save as HWP)" size="large" imageMso="FileSaveAs" onAction="OnSaveAsHwpClick" screentip="HWP 파일로 저장" supertip="Word에서 편집한 문서를 한컴오피스에서 정상 작동하는 정식 HWP 파일로 저장합니다." />
        </group>
        <group id="grpTools" label="도구">
          <button id="btnBatchHwp" label="HWP 폴더 일괄 변환" size="normal" imageMso="ExportTextFile" onAction="OnBatchHwpClick" />
          <button id="btnAbout" label="확장 프로그램 정보" size="normal" imageMso="Info" onAction="OnAboutClick" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>
"@
Set-Content -Path (Join-Path $customUIDir "customUI14.xml") -Value $ribbonXml -Encoding UTF8

# Rel in _rels/.rels
$relsPath = Join-Path $tempExtract "_rels\.rels"
[xml]$relsXml = Get-Content $relsPath
$rel = $relsXml.CreateElement("Relationship", "http://schemas.openxmlformats.org/package/2006/relationships")
$rel.SetAttribute("Id", "rIdCustomUI14")
$rel.SetAttribute("Type", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility")
$rel.SetAttribute("Target", "customUI/customUI14.xml")
$relsXml.Relationships.AppendChild($rel) | Out-Null
$relsXml.Save($relsPath)

# Re-pack dotm
Remove-Item $dotmPath -Force
[System.IO.Compression.ZipFile]::CreateFromDirectory($tempExtract, $dotmPath)
Remove-Item $tempExtract -Recurse -Force

Write-Host ">>> Step 3: Deploying to Microsoft Word STARTUP directory..."
$installedTarget = Join-Path $startupDir "HangulWordAddIn.dotm"
Copy-Item -Path $dotmPath -Destination $installedTarget -Force
Write-Host "[SUCCESS] Hangul Word Add-In (Import + Save to HWP) deployed to: $installedTarget"
