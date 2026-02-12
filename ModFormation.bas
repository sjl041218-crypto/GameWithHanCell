Attribute VB_Name = "ModFormation"
'==============================================================================
' ModFormation - 전투 대형/위치 관리
' 캐릭터 위치 이동, 대형 재배치, 빈 위치 정리
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' SwapPositions: 같은 팀 내 두 캐릭터의 위치를 교환
'   - battle: 전투 상태
'   - team: 팀 구분
'   - index1, index2: 교환할 두 캐릭터의 인덱스
'------------------------------------------------------------------------------
Public Sub SwapPositions(ByRef battle As BattleState, _
                          ByVal team As TeamSide, _
                          ByVal index1 As Integer, _
                          ByVal index2 As Integer)
    Dim tempPos As Integer

    If team = TEAM_HERO Then
        If index1 < 1 Or index1 > battle.HeroCount Then Exit Sub
        If index2 < 1 Or index2 > battle.HeroCount Then Exit Sub
        tempPos = battle.Heroes(index1).Position
        battle.Heroes(index1).Position = battle.Heroes(index2).Position
        battle.Heroes(index2).Position = tempPos
    Else
        If index1 < 1 Or index1 > battle.EnemyCount Then Exit Sub
        If index2 < 1 Or index2 > battle.EnemyCount Then Exit Sub
        tempPos = battle.Enemies(index1).Position
        battle.Enemies(index1).Position = battle.Enemies(index2).Position
        battle.Enemies(index2).Position = tempPos
    End If
End Sub

'------------------------------------------------------------------------------
' MoveForward: 캐릭터를 전열 방향으로 1칸 이동 (위치 번호 감소)
'   위치 1이면 더 이동 불가
'   - battle: 전투 상태
'   - team: 팀
'   - charIndex: 이동할 캐릭터 인덱스
'   반환: True = 이동 성공
'------------------------------------------------------------------------------
Public Function MoveForward(ByRef battle As BattleState, _
                             ByVal team As TeamSide, _
                             ByVal charIndex As Integer) As Boolean
    Dim currentPos As Integer
    Dim targetPos As Integer
    Dim i As Integer
    Dim blocked As Boolean

    MoveForward = False

    If team = TEAM_HERO Then
        If charIndex < 1 Or charIndex > battle.HeroCount Then Exit Function
        currentPos = battle.Heroes(charIndex).Position
    Else
        If charIndex < 1 Or charIndex > battle.EnemyCount Then Exit Function
        currentPos = battle.Enemies(charIndex).Position
    End If

    targetPos = currentPos - 1
    If targetPos < 1 Then Exit Function

    ' 목표 위치에 다른 캐릭터가 있는지 확인
    blocked = False
    If team = TEAM_HERO Then
        For i = 1 To battle.HeroCount
            If i <> charIndex And battle.Heroes(i).Position = targetPos _
               And battle.Heroes(i).State = STATE_ALIVE Then
                ' 앞에 있는 캐릭터와 위치 교환
                SwapPositions battle, team, charIndex, i
                MoveForward = True
                Exit Function
            End If
        Next i
        battle.Heroes(charIndex).Position = targetPos
    Else
        For i = 1 To battle.EnemyCount
            If i <> charIndex And battle.Enemies(i).Position = targetPos _
               And battle.Enemies(i).State = STATE_ALIVE Then
                SwapPositions battle, team, charIndex, i
                MoveForward = True
                Exit Function
            End If
        Next i
        battle.Enemies(charIndex).Position = targetPos
    End If

    MoveForward = True
End Function

'------------------------------------------------------------------------------
' MoveBackward: 캐릭터를 후열 방향으로 1칸 이동 (위치 번호 증가)
'   - battle: 전투 상태
'   - team: 팀
'   - charIndex: 이동할 캐릭터 인덱스
'   반환: True = 이동 성공
'------------------------------------------------------------------------------
Public Function MoveBackward(ByRef battle As BattleState, _
                              ByVal team As TeamSide, _
                              ByVal charIndex As Integer) As Boolean
    Dim currentPos As Integer
    Dim targetPos As Integer
    Dim maxPos As Integer
    Dim i As Integer

    MoveBackward = False

    If team = TEAM_HERO Then
        If charIndex < 1 Or charIndex > battle.HeroCount Then Exit Function
        currentPos = battle.Heroes(charIndex).Position
        maxPos = battle.HeroCount
    Else
        If charIndex < 1 Or charIndex > battle.EnemyCount Then Exit Function
        currentPos = battle.Enemies(charIndex).Position
        maxPos = battle.EnemyCount
    End If

    targetPos = currentPos + 1
    If targetPos > maxPos Then Exit Function

    ' 목표 위치에 다른 캐릭터가 있으면 교환
    If team = TEAM_HERO Then
        For i = 1 To battle.HeroCount
            If i <> charIndex And battle.Heroes(i).Position = targetPos _
               And battle.Heroes(i).State = STATE_ALIVE Then
                SwapPositions battle, team, charIndex, i
                MoveBackward = True
                Exit Function
            End If
        Next i
        battle.Heroes(charIndex).Position = targetPos
    Else
        For i = 1 To battle.EnemyCount
            If i <> charIndex And battle.Enemies(i).Position = targetPos _
               And battle.Enemies(i).State = STATE_ALIVE Then
                SwapPositions battle, team, charIndex, i
                MoveBackward = True
                Exit Function
            End If
        Next i
        battle.Enemies(charIndex).Position = targetPos
    End If

    MoveBackward = True
End Function

'------------------------------------------------------------------------------
' CompactFormation: 죽은 캐릭터로 인한 빈 위치를 정리 (전열 방향으로 당김)
'   다키스트 던전에서 적이 죽으면 나머지가 앞으로 이동하는 것과 동일
'   - battle: 전투 상태
'   - team: 정리할 팀
'------------------------------------------------------------------------------
Public Sub CompactFormation(ByRef battle As BattleState, ByVal team As TeamSide)
    Dim i As Integer
    Dim j As Integer
    Dim nextPos As Integer

    nextPos = 1

    If team = TEAM_HERO Then
        ' 위치순으로 살아있는 캐릭터 재배치
        ' 먼저 위치 기준 정렬 (버블 정렬)
        Dim sortedIdx(1 To 4) As Integer
        Dim sortedPos(1 To 4) As Integer
        Dim aliveCount As Integer
        Dim tempI As Integer, tempP As Integer

        aliveCount = 0
        For i = 1 To battle.HeroCount
            If battle.Heroes(i).State = STATE_ALIVE Then
                aliveCount = aliveCount + 1
                sortedIdx(aliveCount) = i
                sortedPos(aliveCount) = battle.Heroes(i).Position
            End If
        Next i

        ' 위치순 정렬
        For i = 1 To aliveCount - 1
            For j = 1 To aliveCount - i
                If sortedPos(j) > sortedPos(j + 1) Then
                    tempI = sortedIdx(j): sortedIdx(j) = sortedIdx(j + 1): sortedIdx(j + 1) = tempI
                    tempP = sortedPos(j): sortedPos(j) = sortedPos(j + 1): sortedPos(j + 1) = tempP
                End If
            Next j
        Next i

        ' 1부터 재배치
        For i = 1 To aliveCount
            battle.Heroes(sortedIdx(i)).Position = i
        Next i
    Else
        ' 적도 동일 로직
        Dim eSortedIdx(1 To 4) As Integer
        Dim eSortedPos(1 To 4) As Integer
        Dim eAliveCount As Integer

        eAliveCount = 0
        For i = 1 To battle.EnemyCount
            If battle.Enemies(i).State = STATE_ALIVE Then
                eAliveCount = eAliveCount + 1
                eSortedIdx(eAliveCount) = i
                eSortedPos(eAliveCount) = battle.Enemies(i).Position
            End If
        Next i

        For i = 1 To eAliveCount - 1
            For j = 1 To eAliveCount - i
                If eSortedPos(j) > eSortedPos(j + 1) Then
                    tempI = eSortedIdx(j): eSortedIdx(j) = eSortedIdx(j + 1): eSortedIdx(j + 1) = tempI
                    tempP = eSortedPos(j): eSortedPos(j) = eSortedPos(j + 1): eSortedPos(j + 1) = tempP
                End If
            Next j
        Next i

        For i = 1 To eAliveCount
            battle.Enemies(eSortedIdx(i)).Position = i
        Next i
    End If
End Sub

'------------------------------------------------------------------------------
' GetCharAtPosition: 특정 위치에 있는 캐릭터의 인덱스 반환
'   - battle: 전투 상태
'   - team: 팀
'   - pos: 위치 번호
'   반환: 캐릭터 인덱스 (없으면 0)
'------------------------------------------------------------------------------
Public Function GetCharAtPosition(ByRef battle As BattleState, _
                                   ByVal team As TeamSide, _
                                   ByVal pos As Integer) As Integer
    Dim i As Integer

    GetCharAtPosition = 0

    If team = TEAM_HERO Then
        For i = 1 To battle.HeroCount
            If battle.Heroes(i).Position = pos And battle.Heroes(i).State = STATE_ALIVE Then
                GetCharAtPosition = i
                Exit Function
            End If
        Next i
    Else
        For i = 1 To battle.EnemyCount
            If battle.Enemies(i).Position = pos And battle.Enemies(i).State = STATE_ALIVE Then
                GetCharAtPosition = i
                Exit Function
            End If
        Next i
    End If
End Function

'------------------------------------------------------------------------------
' IsPositionFrontRow: 위치가 전열인지 확인 (1~2)
'------------------------------------------------------------------------------
Public Function IsPositionFrontRow(ByVal pos As Integer) As Boolean
    IsPositionFrontRow = (pos >= 1 And pos <= 2)
End Function

'------------------------------------------------------------------------------
' IsPositionBackRow: 위치가 후열인지 확인 (3~4)
'------------------------------------------------------------------------------
Public Function IsPositionBackRow(ByVal pos As Integer) As Boolean
    IsPositionBackRow = (pos >= 3 And pos <= 4)
End Function
