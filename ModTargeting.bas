Attribute VB_Name = "ModTargeting"
'==============================================================================
' ModTargeting - 타겟팅 시스템 엔진
' 스킬 사용 가능 여부 판정, 유효 대상 계산, 타겟 선택 처리
'==============================================================================
Option Explicit

'------------------------------------------------------------------------------
' CanLaunchSkill: 현재 위치에서 스킬을 시전할 수 있는지 확인
'   - caster: 시전자 캐릭터
'   - sk: 사용할 스킬
'   반환: True = 시전 가능
'------------------------------------------------------------------------------
Public Function CanLaunchSkill(ByRef caster As Character, ByRef sk As Skill) As Boolean
    ' 죽었거나 기절 상태면 사용 불가
    If caster.State <> STATE_ALIVE Then
        CanLaunchSkill = False
        Exit Function
    End If

    ' 쿨다운 체크
    If sk.CooldownCurrent > 0 Then
        CanLaunchSkill = False
        Exit Function
    End If

    ' 현재 위치에서 시전 가능한지 확인
    If caster.Position >= 1 And caster.Position <= 4 Then
        CanLaunchSkill = sk.Targeting.LaunchPositions(caster.Position)
    Else
        CanLaunchSkill = False
    End If
End Function

'------------------------------------------------------------------------------
' GetValidTargets: 스킬로 선택 가능한 모든 유효 대상 목록 반환
'   - battle: 현재 전투 상태
'   - caster: 시전자
'   - sk: 사용할 스킬
'   반환: TargetResult (유효 대상 인덱스 목록)
'------------------------------------------------------------------------------
Public Function GetValidTargets(ByRef battle As BattleState, _
                                 ByRef caster As Character, _
                                 ByRef sk As Skill) As TargetResult
    Dim result As TargetResult
    Dim i As Integer
    Dim count As Integer

    result.IsValid = False
    result.TargetCount = 0
    count = 0

    ' 시전 가능 여부 먼저 확인
    If Not CanLaunchSkill(caster, sk) Then
        result.ErrorMessage = caster.CharName & "은(는) 현재 위치(" & caster.Position & ")에서 " & sk.SkillName & "을(를) 사용할 수 없습니다."
        GetValidTargets = result
        Exit Function
    End If

    Select Case sk.Targeting.TargetKind

        Case TARGET_SINGLE_ENEMY, TARGET_MULTI_ENEMY, TARGET_ALL_ENEMIES
            ' 적 파티에서 유효 대상 탐색
            Dim enemyParty() As Character
            Dim enemyCount As Integer

            If caster.Team = TEAM_HERO Then
                enemyCount = battle.EnemyCount
                For i = 1 To enemyCount
                    If battle.Enemies(i).State = STATE_ALIVE Then
                        If sk.Targeting.TargetPositions(battle.Enemies(i).Position) Then
                            count = count + 1
                            result.TargetIndices(count) = i
                        End If
                    End If
                Next i
            Else
                enemyCount = battle.HeroCount
                For i = 1 To enemyCount
                    If battle.Heroes(i).State = STATE_ALIVE Then
                        If sk.Targeting.TargetPositions(battle.Heroes(i).Position) Then
                            count = count + 1
                            result.TargetIndices(count) = i
                        End If
                    End If
                Next i
            End If

        Case TARGET_SINGLE_ALLY, TARGET_ALL_ALLIES
            ' 아군 파티에서 유효 대상 탐색 (자신 제외)
            If caster.Team = TEAM_HERO Then
                For i = 1 To battle.HeroCount
                    If battle.Heroes(i).State = STATE_ALIVE Then
                        If battle.Heroes(i).CharName <> caster.CharName Then
                            If sk.Targeting.TargetPositions(battle.Heroes(i).Position) Then
                                count = count + 1
                                result.TargetIndices(count) = i
                            End If
                        End If
                    End If
                Next i
            Else
                For i = 1 To battle.EnemyCount
                    If battle.Enemies(i).State = STATE_ALIVE Then
                        If battle.Enemies(i).CharName <> caster.CharName Then
                            If sk.Targeting.TargetPositions(battle.Enemies(i).Position) Then
                                count = count + 1
                                result.TargetIndices(count) = i
                            End If
                        End If
                    End If
                Next i
            End If

        Case TARGET_SELF
            ' 자기 자신만
            count = 1
            If caster.Team = TEAM_HERO Then
                For i = 1 To battle.HeroCount
                    If battle.Heroes(i).CharName = caster.CharName Then
                        result.TargetIndices(1) = i
                        Exit For
                    End If
                Next i
            Else
                For i = 1 To battle.EnemyCount
                    If battle.Enemies(i).CharName = caster.CharName Then
                        result.TargetIndices(1) = i
                        Exit For
                    End If
                Next i
            End If

        Case TARGET_SELF_AND_ALLY
            ' 자신 포함 아군
            If caster.Team = TEAM_HERO Then
                For i = 1 To battle.HeroCount
                    If battle.Heroes(i).State = STATE_ALIVE Then
                        If sk.Targeting.TargetPositions(battle.Heroes(i).Position) Then
                            count = count + 1
                            result.TargetIndices(count) = i
                        End If
                    End If
                Next i
            Else
                For i = 1 To battle.EnemyCount
                    If battle.Enemies(i).State = STATE_ALIVE Then
                        If sk.Targeting.TargetPositions(battle.Enemies(i).Position) Then
                            count = count + 1
                            result.TargetIndices(count) = i
                        End If
                    End If
                Next i
            End If

    End Select

    result.TargetCount = count

    If count > 0 Then
        result.IsValid = True
    Else
        result.ErrorMessage = sk.SkillName & "의 유효한 대상이 없습니다."
    End If

    GetValidTargets = result
End Function

'------------------------------------------------------------------------------
' ValidateSingleTarget: 단일 대상 선택이 유효한지 검증
'   - battle: 전투 상태
'   - caster: 시전자
'   - sk: 스킬
'   - targetIndex: 선택한 대상 인덱스
'   반환: True = 유효한 선택
'------------------------------------------------------------------------------
Public Function ValidateSingleTarget(ByRef battle As BattleState, _
                                      ByRef caster As Character, _
                                      ByRef sk As Skill, _
                                      ByVal targetIndex As Integer) As Boolean
    Dim validTargets As TargetResult
    Dim i As Integer

    validTargets = GetValidTargets(battle, caster, sk)

    If Not validTargets.IsValid Then
        ValidateSingleTarget = False
        Exit Function
    End If

    ' 선택한 대상이 유효 목록에 있는지 확인
    For i = 1 To validTargets.TargetCount
        If validTargets.TargetIndices(i) = targetIndex Then
            ValidateSingleTarget = True
            Exit Function
        End If
    Next i

    ValidateSingleTarget = False
End Function

'------------------------------------------------------------------------------
' ResolveTargets: 스킬의 최종 대상 목록을 결정
'   단일 대상 스킬: 선택한 1명
'   다중 대상 스킬: 선택 대상 + 인접 위치
'   전체 대상 스킬: 모든 유효 대상
'   - battle: 전투 상태
'   - caster: 시전자
'   - sk: 스킬
'   - selectedTarget: 플레이어가 선택한 대상 인덱스
'   반환: TargetResult (최종 대상 목록)
'------------------------------------------------------------------------------
Public Function ResolveTargets(ByRef battle As BattleState, _
                                ByRef caster As Character, _
                                ByRef sk As Skill, _
                                ByVal selectedTarget As Integer) As TargetResult
    Dim result As TargetResult
    Dim validTargets As TargetResult
    Dim i As Integer
    Dim count As Integer

    result.IsValid = False
    result.TargetCount = 0
    count = 0

    ' 기본 유효성 검사
    If Not CanLaunchSkill(caster, sk) Then
        result.ErrorMessage = "스킬을 사용할 수 없는 상태입니다."
        ResolveTargets = result
        Exit Function
    End If

    Select Case sk.Targeting.TargetKind

        Case TARGET_SINGLE_ENEMY
            ' 단일 적 대상
            If ValidateSingleTarget(battle, caster, sk, selectedTarget) Then
                count = 1
                result.TargetIndices(1) = selectedTarget
                result.IsValid = True
            Else
                result.ErrorMessage = "선택한 대상을 공격할 수 없습니다."
            End If

        Case TARGET_MULTI_ENEMY
            ' 다중 적 대상: 선택한 대상의 위치를 기준으로 인접 대상 포함
            If ValidateSingleTarget(battle, caster, sk, selectedTarget) Then
                Dim basePos As Integer
                Dim targetChar As Character

                ' 선택한 대상의 위치 파악
                If caster.Team = TEAM_HERO Then
                    basePos = battle.Enemies(selectedTarget).Position
                Else
                    basePos = battle.Heroes(selectedTarget).Position
                End If

                ' 선택한 대상의 위치를 중심으로 MaxTargets 수만큼 대상 수집
                ' (선택 대상 포함, 인접한 위치의 살아있는 대상 추가)
                validTargets = GetValidTargets(battle, caster, sk)

                ' 위치 거리순으로 정렬하여 가까운 대상부터 추가
                Dim distances(1 To 4) As Integer
                Dim indices(1 To 4) As Integer
                Dim tempDist As Integer
                Dim tempIdx As Integer
                Dim j As Integer

                For i = 1 To validTargets.TargetCount
                    indices(i) = validTargets.TargetIndices(i)
                    If caster.Team = TEAM_HERO Then
                        distances(i) = Abs(battle.Enemies(indices(i)).Position - basePos)
                    Else
                        distances(i) = Abs(battle.Heroes(indices(i)).Position - basePos)
                    End If
                Next i

                ' 간단한 버블 정렬 (거리순)
                For i = 1 To validTargets.TargetCount - 1
                    For j = 1 To validTargets.TargetCount - i
                        If distances(j) > distances(j + 1) Then
                            tempDist = distances(j)
                            distances(j) = distances(j + 1)
                            distances(j + 1) = tempDist
                            tempIdx = indices(j)
                            indices(j) = indices(j + 1)
                            indices(j + 1) = tempIdx
                        End If
                    Next j
                Next i

                ' MaxTargets 수만큼 가까운 대상 선택
                Dim maxT As Integer
                maxT = sk.Targeting.MaxTargets
                If maxT > validTargets.TargetCount Then maxT = validTargets.TargetCount

                For i = 1 To maxT
                    count = count + 1
                    result.TargetIndices(count) = indices(i)
                Next i

                result.IsValid = True
            Else
                result.ErrorMessage = "선택한 대상을 공격할 수 없습니다."
            End If

        Case TARGET_ALL_ENEMIES
            ' 적 전체
            validTargets = GetValidTargets(battle, caster, sk)
            count = validTargets.TargetCount
            For i = 1 To count
                result.TargetIndices(i) = validTargets.TargetIndices(i)
            Next i
            result.IsValid = (count > 0)
            If Not result.IsValid Then result.ErrorMessage = "유효한 대상이 없습니다."

        Case TARGET_SINGLE_ALLY
            ' 아군 단일
            If ValidateSingleTarget(battle, caster, sk, selectedTarget) Then
                count = 1
                result.TargetIndices(1) = selectedTarget
                result.IsValid = True
            Else
                result.ErrorMessage = "선택한 아군을 대상으로 할 수 없습니다."
            End If

        Case TARGET_ALL_ALLIES
            ' 아군 전체
            validTargets = GetValidTargets(battle, caster, sk)
            count = validTargets.TargetCount
            For i = 1 To count
                result.TargetIndices(i) = validTargets.TargetIndices(i)
            Next i
            result.IsValid = (count > 0)
            If Not result.IsValid Then result.ErrorMessage = "유효한 아군이 없습니다."

        Case TARGET_SELF
            ' 자기 자신
            count = 1
            If caster.Team = TEAM_HERO Then
                For i = 1 To battle.HeroCount
                    If battle.Heroes(i).CharName = caster.CharName Then
                        result.TargetIndices(1) = i
                        Exit For
                    End If
                Next i
            Else
                For i = 1 To battle.EnemyCount
                    If battle.Enemies(i).CharName = caster.CharName Then
                        result.TargetIndices(1) = i
                        Exit For
                    End If
                Next i
            End If
            result.IsValid = True

        Case TARGET_SELF_AND_ALLY
            ' 자신 포함 아군 단일
            If ValidateSingleTarget(battle, caster, sk, selectedTarget) Then
                count = 1
                result.TargetIndices(1) = selectedTarget
                result.IsValid = True
            Else
                result.ErrorMessage = "선택한 대상에게 사용할 수 없습니다."
            End If

    End Select

    result.TargetCount = count
    ResolveTargets = result
End Function

'------------------------------------------------------------------------------
' GetUsableSkills: 캐릭터가 현재 위치에서 사용 가능한 스킬 목록 반환
'   - caster: 확인할 캐릭터
'   반환: 사용 가능한 스킬 인덱스의 배열 (콤마 구분 문자열)
'------------------------------------------------------------------------------
Public Function GetUsableSkills(ByRef caster As Character) As String
    Dim result As String
    Dim i As Integer

    result = ""

    For i = 1 To caster.SkillCount
        If CanLaunchSkill(caster, caster.Skills(i)) Then
            If result <> "" Then result = result & ","
            result = result & CStr(i)
        End If
    Next i

    GetUsableSkills = result
End Function

'------------------------------------------------------------------------------
' FormatTargetInfo: 타겟팅 정보를 읽기 쉬운 문자열로 변환 (디버그/UI용)
'   - sk: 스킬
'   반환: "시전위치: [O][X][X][X] | 대상위치: [X][X][O][O]" 형태
'------------------------------------------------------------------------------
Public Function FormatTargetInfo(ByRef sk As Skill) As String
    Dim launch As String
    Dim target As String
    Dim i As Integer

    launch = "시전위치: "
    target = "대상위치: "

    For i = 1 To 4
        If sk.Targeting.LaunchPositions(i) Then
            launch = launch & "[O]"
        Else
            launch = launch & "[X]"
        End If

        If sk.Targeting.TargetPositions(i) Then
            target = target & "[O]"
        Else
            target = target & "[X]"
        End If
    Next i

    FormatTargetInfo = launch & " | " & target
End Function
