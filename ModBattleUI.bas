Attribute VB_Name = "ModBattleUI"
'==============================================================================
' ModBattleUI - Excel 시트 기반 전투 UI
' 전투 화면 렌더링, 타겟 하이라이트, 스킬 선택 인터페이스
'==============================================================================
Option Explicit

' UI 상수
Private Const SHEET_NAME As String = "Battle"
Private Const ROW_TITLE As Integer = 1
Private Const ROW_ENEMY_LABEL As Integer = 3
Private Const ROW_ENEMY_NAME As Integer = 4
Private Const ROW_ENEMY_CLASS As Integer = 5
Private Const ROW_ENEMY_HP As Integer = 6
Private Const ROW_ENEMY_POS As Integer = 7
Private Const ROW_SEPARATOR As Integer = 9
Private Const ROW_HERO_LABEL As Integer = 11
Private Const ROW_HERO_NAME As Integer = 12
Private Const ROW_HERO_CLASS As Integer = 13
Private Const ROW_HERO_HP As Integer = 14
Private Const ROW_HERO_POS As Integer = 15
Private Const ROW_ACTION_LABEL As Integer = 17
Private Const ROW_SKILL_START As Integer = 18
Private Const ROW_TARGET_LABEL As Integer = 23
Private Const ROW_TARGET_START As Integer = 24
Private Const ROW_LOG_LABEL As Integer = 28
Private Const ROW_LOG_START As Integer = 29

' 적은 역순 배치 (위치4=왼쪽, 위치1=오른쪽 = 영웅 전열에 가까움)
Private Const COL_POS4 As Integer = 2   ' B열
Private Const COL_POS3 As Integer = 3   ' C열
Private Const COL_POS2 As Integer = 4   ' D열
Private Const COL_POS1 As Integer = 5   ' E열

' 영웅은 정방향 (위치1=왼쪽=전열, 위치4=오른쪽=후열)
Private Const COL_HERO1 As Integer = 2  ' B열
Private Const COL_HERO2 As Integer = 3  ' C열
Private Const COL_HERO3 As Integer = 4  ' D열
Private Const COL_HERO4 As Integer = 5  ' E열

'------------------------------------------------------------------------------
' InitBattleSheet: 전투 시트 초기화
'------------------------------------------------------------------------------
Public Sub InitBattleSheet()
    Dim ws As Object ' Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(SHEET_NAME)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Sheets.Add
        ws.Name = SHEET_NAME
    End If

    ws.Cells.Clear
    ws.Cells.Font.Name = "맑은 고딕"
    ws.Cells.Font.Size = 10

    ' 열 너비 설정
    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 14
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 14
    ws.Columns("G").ColumnWidth = 40

    ' 제목
    ws.Cells(ROW_TITLE, 1).Value = "=== DUNGEON BATTLE ==="
    ws.Cells(ROW_TITLE, 1).Font.Size = 14
    ws.Cells(ROW_TITLE, 1).Font.Bold = True

    ' 영역 라벨
    ws.Cells(ROW_ENEMY_LABEL, 1).Value = "[적 파티]"
    ws.Cells(ROW_ENEMY_LABEL, 1).Font.Bold = True
    ws.Cells(ROW_ENEMY_LABEL, 1).Font.Color = RGB(200, 50, 50)

    ws.Cells(ROW_HERO_LABEL, 1).Value = "[영웅 파티]"
    ws.Cells(ROW_HERO_LABEL, 1).Font.Bold = True
    ws.Cells(ROW_HERO_LABEL, 1).Font.Color = RGB(50, 100, 200)

    ws.Cells(ROW_SEPARATOR, 1).Value = "─────────────────────────────────────"

    ws.Cells(ROW_ACTION_LABEL, 1).Value = "[스킬 선택]"
    ws.Cells(ROW_ACTION_LABEL, 1).Font.Bold = True

    ws.Cells(ROW_TARGET_LABEL, 1).Value = "[대상 선택]"
    ws.Cells(ROW_TARGET_LABEL, 1).Font.Bold = True

    ws.Cells(ROW_LOG_LABEL, 1).Value = "[전투 로그]"
    ws.Cells(ROW_LOG_LABEL, 1).Font.Bold = True

    ' 위치 라벨
    ws.Cells(ROW_ENEMY_POS, 1).Value = "위치:"
    ws.Cells(ROW_HERO_POS, 1).Value = "위치:"
    ws.Cells(ROW_ENEMY_NAME, 1).Value = "이름:"
    ws.Cells(ROW_ENEMY_CLASS, 1).Value = "직업:"
    ws.Cells(ROW_ENEMY_HP, 1).Value = "HP:"
    ws.Cells(ROW_HERO_NAME, 1).Value = "이름:"
    ws.Cells(ROW_HERO_CLASS, 1).Value = "직업:"
    ws.Cells(ROW_HERO_HP, 1).Value = "HP:"
End Sub

'------------------------------------------------------------------------------
' RenderBattle: 전투 상태를 시트에 렌더링
'   - battle: 현재 전투 상태
'------------------------------------------------------------------------------
Public Sub RenderBattle(ByRef battle As BattleState)
    Dim ws As Object ' Worksheet
    Dim i As Integer
    Dim col As Integer

    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' --- 적 파티 렌더링 (역순: 위치4 왼쪽, 위치1 오른쪽) ---
    For i = 1 To 4
        ' 위치에 해당하는 열 (역순)
        Select Case i
            Case 1: col = COL_POS1   ' E열
            Case 2: col = COL_POS2   ' D열
            Case 3: col = COL_POS3   ' C열
            Case 4: col = COL_POS4   ' B열
        End Select

        ws.Cells(ROW_ENEMY_POS, col).Value = "Pos " & i

        Dim eIdx As Integer
        eIdx = GetCharAtPosition(battle, TEAM_ENEMY, i)

        If eIdx > 0 Then
            ws.Cells(ROW_ENEMY_NAME, col).Value = battle.Enemies(eIdx).CharName
            ws.Cells(ROW_ENEMY_CLASS, col).Value = battle.Enemies(eIdx).ClassName
            ws.Cells(ROW_ENEMY_HP, col).Value = battle.Enemies(eIdx).CurrentHP & "/" & battle.Enemies(eIdx).MaxHP

            ' HP 색상
            Dim hpRatio As Double
            hpRatio = battle.Enemies(eIdx).CurrentHP / battle.Enemies(eIdx).MaxHP
            If hpRatio > 0.5 Then
                ws.Cells(ROW_ENEMY_HP, col).Font.Color = RGB(50, 150, 50)
            ElseIf hpRatio > 0.25 Then
                ws.Cells(ROW_ENEMY_HP, col).Font.Color = RGB(200, 150, 0)
            Else
                ws.Cells(ROW_ENEMY_HP, col).Font.Color = RGB(200, 50, 50)
            End If
        Else
            ws.Cells(ROW_ENEMY_NAME, col).Value = "---"
            ws.Cells(ROW_ENEMY_CLASS, col).Value = ""
            ws.Cells(ROW_ENEMY_HP, col).Value = ""
        End If
    Next i

    ' --- 영웅 파티 렌더링 (정방향: 위치1 왼쪽=전열) ---
    For i = 1 To 4
        Select Case i
            Case 1: col = COL_HERO1  ' B열
            Case 2: col = COL_HERO2  ' C열
            Case 3: col = COL_HERO3  ' D열
            Case 4: col = COL_HERO4  ' E열
        End Select

        ws.Cells(ROW_HERO_POS, col).Value = "Pos " & i

        Dim hIdx As Integer
        hIdx = GetCharAtPosition(battle, TEAM_HERO, i)

        If hIdx > 0 Then
            ws.Cells(ROW_HERO_NAME, col).Value = battle.Heroes(hIdx).CharName
            ws.Cells(ROW_HERO_CLASS, col).Value = battle.Heroes(hIdx).ClassName
            ws.Cells(ROW_HERO_HP, col).Value = battle.Heroes(hIdx).CurrentHP & "/" & battle.Heroes(hIdx).MaxHP

            Dim hpR As Double
            hpR = battle.Heroes(hIdx).CurrentHP / battle.Heroes(hIdx).MaxHP
            If hpR > 0.5 Then
                ws.Cells(ROW_HERO_HP, col).Font.Color = RGB(50, 150, 50)
            ElseIf hpR > 0.25 Then
                ws.Cells(ROW_HERO_HP, col).Font.Color = RGB(200, 150, 0)
            Else
                ws.Cells(ROW_HERO_HP, col).Font.Color = RGB(200, 50, 50)
            End If
        Else
            ws.Cells(ROW_HERO_NAME, col).Value = "---"
            ws.Cells(ROW_HERO_CLASS, col).Value = ""
            ws.Cells(ROW_HERO_HP, col).Value = ""
        End If
    Next i
End Sub

'------------------------------------------------------------------------------
' RenderSkillMenu: 현재 행동 캐릭터의 스킬 메뉴 표시
'   - battle: 전투 상태
'   - caster: 현재 행동 캐릭터
'------------------------------------------------------------------------------
Public Sub RenderSkillMenu(ByRef battle As BattleState, ByRef caster As Character)
    Dim ws As Object ' Worksheet
    Dim i As Integer

    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' 기존 스킬 메뉴 지우기
    For i = 0 To 4
        ws.Cells(ROW_SKILL_START + i, 1).Value = ""
        ws.Cells(ROW_SKILL_START + i, 2).Value = ""
        ws.Cells(ROW_SKILL_START + i, 3).Value = ""
        ws.Cells(ROW_SKILL_START + i, 4).Value = ""
        ws.Cells(ROW_SKILL_START + i, 5).Value = ""
        ws.Cells(ROW_SKILL_START + i, 1).Font.Color = RGB(0, 0, 0)
    Next i

    ws.Cells(ROW_ACTION_LABEL, 2).Value = caster.CharName & "의 차례"
    ws.Cells(ROW_ACTION_LABEL, 2).Font.Bold = True
    ws.Cells(ROW_ACTION_LABEL, 2).Font.Color = RGB(50, 100, 200)

    For i = 1 To caster.SkillCount
        Dim canUse As Boolean
        canUse = CanLaunchSkill(caster, caster.Skills(i))

        ws.Cells(ROW_SKILL_START + i - 1, 1).Value = i & "."
        ws.Cells(ROW_SKILL_START + i - 1, 2).Value = caster.Skills(i).SkillName
        ws.Cells(ROW_SKILL_START + i - 1, 3).Value = FormatTargetInfo(caster.Skills(i))

        If canUse Then
            ws.Cells(ROW_SKILL_START + i - 1, 2).Font.Color = RGB(0, 0, 0)
            ws.Cells(ROW_SKILL_START + i - 1, 2).Font.Bold = True
        Else
            ws.Cells(ROW_SKILL_START + i - 1, 2).Font.Color = RGB(150, 150, 150)
            ws.Cells(ROW_SKILL_START + i - 1, 2).Font.Bold = False
        End If
    Next i
End Sub

'------------------------------------------------------------------------------
' HighlightTargets: 선택 가능한 대상을 하이라이트
'   - battle: 전투 상태
'   - caster: 시전자
'   - sk: 선택한 스킬
'------------------------------------------------------------------------------
Public Sub HighlightTargets(ByRef battle As BattleState, _
                             ByRef caster As Character, _
                             ByRef sk As Skill)
    Dim ws As Object ' Worksheet
    Dim validTargets As TargetResult
    Dim i As Integer
    Dim col As Integer
    Dim pos As Integer

    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' 기존 하이라이트 제거
    Call ClearHighlights

    validTargets = GetValidTargets(battle, caster, sk)

    If Not validTargets.IsValid Then
        ws.Cells(ROW_TARGET_LABEL, 2).Value = validTargets.ErrorMessage
        ws.Cells(ROW_TARGET_LABEL, 2).Font.Color = RGB(200, 50, 50)
        Exit Sub
    End If

    ws.Cells(ROW_TARGET_LABEL, 2).Value = "대상을 선택하세요 (" & validTargets.TargetCount & "명 선택 가능)"
    ws.Cells(ROW_TARGET_LABEL, 2).Font.Color = RGB(50, 150, 50)

    ' 유효 대상 하이라이트 (노란 배경)
    For i = 1 To validTargets.TargetCount
        Dim tIdx As Integer
        tIdx = validTargets.TargetIndices(i)

        Select Case sk.Targeting.TargetKind
            Case TARGET_SINGLE_ENEMY, TARGET_MULTI_ENEMY, TARGET_ALL_ENEMIES
                If caster.Team = TEAM_HERO Then
                    pos = battle.Enemies(tIdx).Position
                    ' 적은 역순 배치
                    Select Case pos
                        Case 1: col = COL_POS1
                        Case 2: col = COL_POS2
                        Case 3: col = COL_POS3
                        Case 4: col = COL_POS4
                    End Select
                    ' 하이라이트 (배경색)
                    ws.Cells(ROW_ENEMY_NAME, col).Interior.Color = RGB(255, 255, 150)
                    ws.Cells(ROW_ENEMY_CLASS, col).Interior.Color = RGB(255, 255, 150)
                    ws.Cells(ROW_ENEMY_HP, col).Interior.Color = RGB(255, 255, 150)
                    ' 대상 선택 영역에 표시
                    ws.Cells(ROW_TARGET_START + i - 1, 1).Value = i & "."
                    ws.Cells(ROW_TARGET_START + i - 1, 2).Value = battle.Enemies(tIdx).CharName
                    ws.Cells(ROW_TARGET_START + i - 1, 3).Value = "(Pos " & pos & ")"
                Else
                    pos = battle.Heroes(tIdx).Position
                    Select Case pos
                        Case 1: col = COL_HERO1
                        Case 2: col = COL_HERO2
                        Case 3: col = COL_HERO3
                        Case 4: col = COL_HERO4
                    End Select
                    ws.Cells(ROW_HERO_NAME, col).Interior.Color = RGB(255, 255, 150)
                    ws.Cells(ROW_HERO_CLASS, col).Interior.Color = RGB(255, 255, 150)
                    ws.Cells(ROW_HERO_HP, col).Interior.Color = RGB(255, 255, 150)
                    ws.Cells(ROW_TARGET_START + i - 1, 1).Value = i & "."
                    ws.Cells(ROW_TARGET_START + i - 1, 2).Value = battle.Heroes(tIdx).CharName
                    ws.Cells(ROW_TARGET_START + i - 1, 3).Value = "(Pos " & pos & ")"
                End If

            Case TARGET_SINGLE_ALLY, TARGET_ALL_ALLIES, TARGET_SELF, TARGET_SELF_AND_ALLY
                If caster.Team = TEAM_HERO Then
                    pos = battle.Heroes(tIdx).Position
                    Select Case pos
                        Case 1: col = COL_HERO1
                        Case 2: col = COL_HERO2
                        Case 3: col = COL_HERO3
                        Case 4: col = COL_HERO4
                    End Select
                    ws.Cells(ROW_HERO_NAME, col).Interior.Color = RGB(150, 255, 150)
                    ws.Cells(ROW_HERO_CLASS, col).Interior.Color = RGB(150, 255, 150)
                    ws.Cells(ROW_HERO_HP, col).Interior.Color = RGB(150, 255, 150)
                    ws.Cells(ROW_TARGET_START + i - 1, 1).Value = i & "."
                    ws.Cells(ROW_TARGET_START + i - 1, 2).Value = battle.Heroes(tIdx).CharName
                    ws.Cells(ROW_TARGET_START + i - 1, 3).Value = "(Pos " & pos & ")"
                Else
                    pos = battle.Enemies(tIdx).Position
                    Select Case pos
                        Case 1: col = COL_POS1
                        Case 2: col = COL_POS2
                        Case 3: col = COL_POS3
                        Case 4: col = COL_POS4
                    End Select
                    ws.Cells(ROW_ENEMY_NAME, col).Interior.Color = RGB(150, 255, 150)
                    ws.Cells(ROW_ENEMY_CLASS, col).Interior.Color = RGB(150, 255, 150)
                    ws.Cells(ROW_ENEMY_HP, col).Interior.Color = RGB(150, 255, 150)
                    ws.Cells(ROW_TARGET_START + i - 1, 1).Value = i & "."
                    ws.Cells(ROW_TARGET_START + i - 1, 2).Value = battle.Enemies(tIdx).CharName
                    ws.Cells(ROW_TARGET_START + i - 1, 3).Value = "(Pos " & pos & ")"
                End If
        End Select
    Next i
End Sub

'------------------------------------------------------------------------------
' ClearHighlights: 모든 하이라이트 제거
'------------------------------------------------------------------------------
Public Sub ClearHighlights()
    Dim ws As Object ' Worksheet
    Dim col As Integer
    Dim i As Integer

    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' 적 영역 배경색 제거
    For col = COL_POS4 To COL_POS1
        ws.Cells(ROW_ENEMY_NAME, col).Interior.ColorIndex = xlNone
        ws.Cells(ROW_ENEMY_CLASS, col).Interior.ColorIndex = xlNone
        ws.Cells(ROW_ENEMY_HP, col).Interior.ColorIndex = xlNone
    Next col

    ' 영웅 영역 배경색 제거
    For col = COL_HERO1 To COL_HERO4
        ws.Cells(ROW_HERO_NAME, col).Interior.ColorIndex = xlNone
        ws.Cells(ROW_HERO_CLASS, col).Interior.ColorIndex = xlNone
        ws.Cells(ROW_HERO_HP, col).Interior.ColorIndex = xlNone
    Next col

    ' 대상 선택 영역 지우기
    For i = 0 To 3
        ws.Cells(ROW_TARGET_START + i, 1).Value = ""
        ws.Cells(ROW_TARGET_START + i, 2).Value = ""
        ws.Cells(ROW_TARGET_START + i, 3).Value = ""
    Next i
    ws.Cells(ROW_TARGET_LABEL, 2).Value = ""
End Sub

'------------------------------------------------------------------------------
' AddBattleLog: 전투 로그에 메시지 추가
'   - message: 로그 메시지
'------------------------------------------------------------------------------
Public Sub AddBattleLog(ByVal message As String)
    Dim ws As Object ' Worksheet
    Dim i As Integer

    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' 기존 로그를 한 줄씩 아래로 밀기 (최대 5줄)
    For i = 4 To 1 Step -1
        ws.Cells(ROW_LOG_START + i, 1).Value = ws.Cells(ROW_LOG_START + i - 1, 1).Value
    Next i

    ' 새 로그를 맨 위에 추가
    ws.Cells(ROW_LOG_START, 1).Value = "> " & message
    ws.Cells(ROW_LOG_START, 1).Font.Color = RGB(80, 80, 80)
End Sub
