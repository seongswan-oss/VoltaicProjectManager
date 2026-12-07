Imports System.Diagnostics
Imports System.IO

''' <summary>
''' 연결 프로그램(ZWCAD · ElectricalCalc · 설계적산) 경로 저장과 실행 (목업 "추가 기능 ④").
''' 경로는 진행 DB의 AppState 에 "ProgramPath.이름" 으로 저장한다.
''' </summary>
Public Module ProgramLauncher

    Private Function SettingKey(program As String) As String
        Return "ProgramPath." & program
    End Function

    Public Function GetPath(program As String) As String
        Try
            Return Repo.GetSetting(SettingKey(program))
        Catch ex As Exception
            AppLog.Write("GetProgramPath", ex)
            Return ""
        End Try
    End Function

    Public Sub SetPath(program As String, exePath As String)
        Repo.SetSetting(SettingKey(program), If(exePath, "").Trim())
    End Sub

    Public Function IsLinked(program As String) As Boolean
        Return Lists.LinkedPrograms.Contains(If(program, ""))
    End Function

    ''' <summary>파일 고르기 창의 형식 목록.</summary>
    Public Function FileFilter(program As String) As String
        Select Case program
            Case "ZWCAD" : Return "도면 (*.dwg;*.dxf)|*.dwg;*.dxf|모든 파일 (*.*)|*.*"
            Case Else : Return "모든 파일 (*.*)|*.*"
        End Select
    End Function

    ''' <summary>프로그램 실행 준비 확인. 문제가 있으면 안내 글자, 없으면 "".</summary>
    Public Function CheckReady(program As String) As String
        Dim exe = GetPath(program)
        If exe = "" Then Return $"{program} 경로가 없습니다. 도구 → 프로그램 경로 설정에서 지정하세요."
        If Not File.Exists(exe) Then Return $"{program} 실행 파일이 없습니다: {exe} (도구 → 프로그램 경로 설정)"
        Return ""
    End Function

    ''' <summary>프로그램만 실행 (작업 폴더 = 이 폴더). 실패하면 안내 글자.</summary>
    Public Function LaunchIn(program As String, folder As String) As String
        Dim problem = CheckReady(program)
        If problem <> "" Then Return problem
        Try
            Dim exe = GetPath(program)
            Dim workDir = If(Directory.Exists(folder), folder, Path.GetDirectoryName(exe))
            Process.Start(New ProcessStartInfo With {.FileName = exe, .WorkingDirectory = workDir, .UseShellExecute = False})
            Return ""
        Catch ex As Exception
            AppLog.Write("LaunchProgram", ex)
            Return $"{program}을(를) 실행하지 못했습니다: {ex.Message}"
        End Try
    End Function

    ''' <summary>프로그램으로 파일 열기 (파일 경로를 인수로 넘김). 실패하면 안내 글자.</summary>
    Public Function OpenWith(program As String, filePath As String) As String
        Dim problem = CheckReady(program)
        If problem <> "" Then Return problem
        Try
            Dim exe = GetPath(program)
            Dim psi As New ProcessStartInfo With {
                .FileName = exe,
                .WorkingDirectory = Path.GetDirectoryName(filePath),
                .UseShellExecute = False}
            psi.ArgumentList.Add(filePath)
            Process.Start(psi)
            Return ""
        Catch ex As Exception
            AppLog.Write("OpenWithProgram", ex)
            Return $"{program}(으)로 열지 못했습니다: {ex.Message}"
        End Try
    End Function

End Module
