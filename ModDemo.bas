Attribute VB_Name = "ModDemo"
'==============================================================================
' ModDemo - 샘플 데이터 및 데모 실행
' 다키스트 던전 스타일 캐릭터/스킬 생성 및 타겟팅 데모
'==============================================================================
Option Explicit

'--- 헬퍼: 타겟팅 규칙 생성 ---

'------------------------------------------------------------------------------
' MakeTargetingRule: 타겟팅 규칙을 간편하게 생성
'   - launchStr: 시전 위치 ("1234" 중 가능한 위치, 예: "12" = 1,2번 위치)
'   - targetStr: 대상 위치 ("1234" 중 가능한 위치)
'   - tKind: 타겟 유형
'   - maxT: 최대 대상 수
'------------------------------------------------------------------------------
Public Function MakeTargetingRule(ByVal launchStr As String, _
                                   ByVal targetStr As String, _
                                   ByVal tKind As TargetType, _
                                   Optional ByVal maxT As Integer = 1) As TargetingRule
    Dim rule As TargetingRule
    Dim i As Integer

    For i = 1 To 4
        rule.LaunchPositions(i) = (InStr(launchStr, CStr(i)) > 0)
        rule.TargetPositions(i) = (InStr(targetStr, CStr(i)) > 0)
    Next i

    rule.TargetKind = tKind
    rule.MaxTargets = maxT

    MakeTargetingRule = rule
End Function

'------------------------------------------------------------------------------
' MakeSkill: 스킬을 간편하게 생성
'------------------------------------------------------------------------------
Public Function MakeSkill(ByVal sName As String, _
                           ByVal sDesc As String, _
                           ByVal launchStr As String, _
                           ByVal targetStr As String, _
                           ByVal tKind As TargetType, _
                           ByVal effectType As SkillEffectType, _
                           ByVal power As Integer, _
                           Optional ByVal maxT As Integer = 1, _
                           Optional ByVal acc As Integer = 85, _
                           Optional ByVal crit As Integer = 5) As Skill
    Dim sk As Skill

    sk.SkillName = sName
    sk.Description = sDesc
    sk.Targeting = MakeTargetingRule(launchStr, targetStr, tKind, maxT)
    sk.EffectType = effectType
    sk.BasePower = power
    sk.AccuracyMod = acc
    sk.CritMod = crit
    sk.CooldownMax = 0
    sk.CooldownCurrent = 0

    MakeSkill = sk
End Function

'------------------------------------------------------------------------------
' CreateSampleHeroes: 다키스트 던전 스타일 영웅 4명 생성
'------------------------------------------------------------------------------
Public Sub CreateSampleHeroes(ByRef battle As BattleState)

    ' --- 영웅 1: 십자군 (Crusader) - 전열 딜러/탱커 ---
    With battle.Heroes(1)
        .CharName = "레이나르"
        .ClassName = "십자군"
        .Team = TEAM_HERO
        .Position = 1
        .State = STATE_ALIVE
        .MaxHP = 33
        .CurrentHP = 33
        .Attack = 12
        .Defense = 5
        .Speed = 1
        .Accuracy = 85
        .Dodge = 5
        .CritChance = 5
        .SkillCount = 4

        ' 스킬1: 강타 - 전열에서 적 전열 공격
        .Skills(1) = MakeSkill("강타", "강력한 일격", "12", "12", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 8)
        ' 스킬2: 열정 - 전열에서 적 1~3위치 공격
        .Skills(2) = MakeSkill("열정", "신앙의 힘으로 내려치기", "12", "123", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 6, , 95)
        ' 스킬3: 고무 - 전열에서 아군 버프 (자신 포함)
        .Skills(3) = MakeSkill("고무", "아군 사기 진작", "1234", "1234", TARGET_SELF_AND_ALLY, EFFECT_BUFF, 3)
        ' 스킬4: 성스러운 창 - 3~4위치에서 적 1~2위치 공격 (후열에서만 사용)
        .Skills(4) = MakeSkill("성스러운 창", "긴 사거리 돌진 공격", "34", "12", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 7)
    End With

    ' --- 영웅 2: 역병의사 (Plague Doctor) - 후열 디버퍼/힐러 ---
    With battle.Heroes(2)
        .CharName = "파라셀수스"
        .ClassName = "역병의사"
        .Team = TEAM_HERO
        .Position = 2
        .State = STATE_ALIVE
        .MaxHP = 22
        .CurrentHP = 22
        .Attack = 7
        .Defense = 2
        .Speed = 5
        .Accuracy = 95
        .Dodge = 10
        .CritChance = 3
        .SkillCount = 4

        ' 스킬1: 역병 투척 - 후열에서 적 3~4위치 공격
        .Skills(1) = MakeSkill("역병 투척", "독 플라스크를 던짐", "34", "34", TARGET_MULTI_ENEMY, EFFECT_DAMAGE, 5, 2)
        ' 스킬2: 절개 - 전열에서 적 전열 공격
        .Skills(2) = MakeSkill("절개", "메스로 베기", "12", "12", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 4)
        ' 스킬3: 전투 치료 - 후열에서 아군 단일 회복
        .Skills(3) = MakeSkill("전투 치료", "응급 치료", "34", "1234", TARGET_SINGLE_ALLY, EFFECT_HEAL, 5)
        ' 스킬4: 기절 플라스크 - 3~4위치에서 적 3~4위치 기절
        .Skills(4) = MakeSkill("기절 플라스크", "기절 가스 투척", "34", "34", TARGET_SINGLE_ENEMY, EFFECT_DEBUFF, 0, , 95)
    End With

    ' --- 영웅 3: 도적 (Highwayman) - 유연한 포지션 딜러 ---
    With battle.Heroes(3)
        .CharName = "디스마스"
        .ClassName = "노상강도"
        .Team = TEAM_HERO
        .Position = 3
        .State = STATE_ALIVE
        .MaxHP = 25
        .CurrentHP = 25
        .Attack = 10
        .Defense = 3
        .Speed = 5
        .Accuracy = 90
        .Dodge = 15
        .CritChance = 8
        .SkillCount = 4

        ' 스킬1: 사격 - 2~4위치에서 적 2~4위치 공격
        .Skills(1) = MakeSkill("사격", "권총 사격", "234", "234", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 7)
        ' 스킬2: 베기 - 1~3위치에서 적 전열 공격
        .Skills(2) = MakeSkill("베기", "단검으로 베기", "123", "12", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 6, , 90, 10)
        ' 스킬3: 포도탄 - 2~3위치에서 적 전체 공격
        .Skills(3) = MakeSkill("포도탄", "산탄 사격", "23", "1234", TARGET_ALL_ENEMIES, EFFECT_DAMAGE, 3)
        ' 스킬4: 전진 - 3~4위치에서 앞으로 이동하며 공격
        .Skills(4) = MakeSkill("전진 베기", "돌진하며 베기", "34", "12", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 5)
    End With

    ' --- 영웅 4: 신비술사 (Vestal) - 후열 힐러 ---
    With battle.Heroes(4)
        .CharName = "줄리아"
        .ClassName = "수녀원장"
        .Team = TEAM_HERO
        .Position = 4
        .State = STATE_ALIVE
        .MaxHP = 24
        .CurrentHP = 24
        .Attack = 6
        .Defense = 2
        .Speed = 4
        .Accuracy = 90
        .Dodge = 5
        .CritChance = 2
        .SkillCount = 4

        ' 스킬1: 심판 - 3~4위치에서 적 단일 공격
        .Skills(1) = MakeSkill("심판", "신성한 빛 공격", "34", "1234", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 5, , 90)
        ' 스킬2: 눈부신 빛 - 3~4위치에서 적 전열 2명 공격
        .Skills(2) = MakeSkill("눈부신 빛", "눈부신 섬광", "34", "12", TARGET_MULTI_ENEMY, EFFECT_DAMAGE, 4, 2)
        ' 스킬3: 신성한 은총 - 3~4위치에서 아군 단일 회복
        .Skills(3) = MakeSkill("신성한 은총", "치유의 빛", "34", "1234", TARGET_SINGLE_ALLY, EFFECT_HEAL, 8)
        ' 스킬4: 신성한 위안 - 3~4위치에서 아군 전체 회복
        .Skills(4) = MakeSkill("신성한 위안", "전체 치유 기도", "34", "1234", TARGET_ALL_ALLIES, EFFECT_HEAL, 3)
    End With

    battle.HeroCount = 4
End Sub

'------------------------------------------------------------------------------
' CreateSampleEnemies: 적 파티 생성
'------------------------------------------------------------------------------
Public Sub CreateSampleEnemies(ByRef battle As BattleState)

    ' --- 적 1: 도적 전사 ---
    With battle.Enemies(1)
        .CharName = "도적 칼잡이"
        .ClassName = "도적"
        .Team = TEAM_ENEMY
        .Position = 1
        .State = STATE_ALIVE
        .MaxHP = 18
        .CurrentHP = 18
        .Attack = 8
        .Defense = 2
        .Speed = 3
        .Accuracy = 80
        .Dodge = 10
        .CritChance = 5
        .SkillCount = 2
        .Skills(1) = MakeSkill("난도질", "거친 칼질", "12", "12", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 6)
        .Skills(2) = MakeSkill("밀치기", "앞으로 밀침", "1", "1", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 4)
    End With

    ' --- 적 2: 도적 방패병 ---
    With battle.Enemies(2)
        .CharName = "도적 방패병"
        .ClassName = "방패병"
        .Team = TEAM_ENEMY
        .Position = 2
        .State = STATE_ALIVE
        .MaxHP = 22
        .CurrentHP = 22
        .Attack = 5
        .Defense = 6
        .Speed = 2
        .Accuracy = 75
        .Dodge = 0
        .CritChance = 2
        .SkillCount = 2
        .Skills(1) = MakeSkill("방패 강타", "방패로 때리기", "12", "1", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 5)
        .Skills(2) = MakeSkill("수비 태세", "방어력 상승", "1234", "1234", TARGET_SELF, EFFECT_BUFF, 3)
    End With

    ' --- 적 3: 뼈다귀 궁수 ---
    With battle.Enemies(3)
        .CharName = "뼈다귀 궁수"
        .ClassName = "해골"
        .Team = TEAM_ENEMY
        .Position = 3
        .State = STATE_ALIVE
        .MaxHP = 12
        .CurrentHP = 12
        .Attack = 6
        .Defense = 1
        .Speed = 6
        .Accuracy = 85
        .Dodge = 15
        .CritChance = 8
        .SkillCount = 2
        .Skills(1) = MakeSkill("뼈 화살", "후열에서 쏘기", "34", "1234", TARGET_SINGLE_ENEMY, EFFECT_DAMAGE, 5)
        .Skills(2) = MakeSkill("독 화살", "독 바른 화살", "34", "34", TARGET_SINGLE_ENEMY, EFFECT_DEBUFF, 3)
    End With

    ' --- 적 4: 사교도 ---
    With battle.Enemies(4)
        .CharName = "사교도"
        .ClassName = "이단"
        .Team = TEAM_ENEMY
        .Position = 4
        .State = STATE_ALIVE
        .MaxHP = 15
        .CurrentHP = 15
        .Attack = 4
        .Defense = 1
        .Speed = 7
        .Accuracy = 90
        .Dodge = 5
        .CritChance = 3
        .SkillCount = 2
        .Skills(1) = MakeSkill("저주", "어둠의 저주", "34", "1234", TARGET_SINGLE_ENEMY, EFFECT_STRESS, 4)
        .Skills(2) = MakeSkill("어둠 치유", "아군 회복", "34", "1234", TARGET_SINGLE_ALLY, EFFECT_HEAL, 6)
    End With

    battle.EnemyCount = 4
End Sub

'==============================================================================
' RunTargetingDemo: 타겟팅 시스템 데모 (InputBox 기반 인터랙션)
' Excel에서 직접 실행할 수 있는 메인 진입점
'==============================================================================
Public Sub RunTargetingDemo()
    Dim battle As BattleState
    Dim selectedSkill As Integer
    Dim selectedTarget As Integer
    Dim result As TargetResult
    Dim usableSkills As String
    Dim heroIdx As Integer
    Dim i As Integer
    Dim msg As String

    ' 전투 초기화
    CreateSampleHeroes battle
    CreateSampleEnemies battle
    battle.CurrentTurn = 1

    ' UI 초기화
    InitBattleSheet
    RenderBattle battle

    ' 각 영웅의 턴 시뮬레이션
    For heroIdx = 1 To battle.HeroCount
        If battle.Heroes(heroIdx).State <> STATE_ALIVE Then GoTo NextHero

        battle.ActiveCharTeam = TEAM_HERO
        battle.ActiveCharIndex = heroIdx

        ' 스킬 메뉴 표시
        RenderSkillMenu battle, battle.Heroes(heroIdx)

        ' 사용 가능 스킬 확인
        usableSkills = GetUsableSkills(battle.Heroes(heroIdx))

        If usableSkills = "" Then
            AddBattleLog battle.Heroes(heroIdx).CharName & "은(는) 사용할 수 있는 스킬이 없습니다!"
            GoTo NextHero
        End If

        ' 스킬 선택 (InputBox)
        msg = battle.Heroes(heroIdx).CharName & " (" & battle.Heroes(heroIdx).ClassName & ")" & vbCrLf
        msg = msg & "위치: " & battle.Heroes(heroIdx).Position & vbCrLf & vbCrLf
        msg = msg & "사용 가능한 스킬:" & vbCrLf

        For i = 1 To battle.Heroes(heroIdx).SkillCount
            If CanLaunchSkill(battle.Heroes(heroIdx), battle.Heroes(heroIdx).Skills(i)) Then
                msg = msg & "  " & i & ". " & battle.Heroes(heroIdx).Skills(i).SkillName
                msg = msg & " [" & FormatTargetInfo(battle.Heroes(heroIdx).Skills(i)) & "]" & vbCrLf
            Else
                msg = msg & "  " & i & ". " & battle.Heroes(heroIdx).Skills(i).SkillName & " (사용 불가)" & vbCrLf
            End If
        Next i

        msg = msg & vbCrLf & "스킬 번호를 입력하세요 (1~" & battle.Heroes(heroIdx).SkillCount & "):"

SkillSelect:
        Dim skillInput As String
        skillInput = InputBox(msg, "스킬 선택 - " & battle.Heroes(heroIdx).CharName)

        If skillInput = "" Then GoTo NextHero  ' 취소

        selectedSkill = Val(skillInput)
        If selectedSkill < 1 Or selectedSkill > battle.Heroes(heroIdx).SkillCount Then
            MsgBox "올바른 스킬 번호를 입력해주세요.", vbExclamation
            GoTo SkillSelect
        End If

        If Not CanLaunchSkill(battle.Heroes(heroIdx), battle.Heroes(heroIdx).Skills(selectedSkill)) Then
            MsgBox "현재 위치에서 사용할 수 없는 스킬입니다.", vbExclamation
            GoTo SkillSelect
        End If

        ' 선택한 스킬의 유효 대상 하이라이트
        HighlightTargets battle, battle.Heroes(heroIdx), battle.Heroes(heroIdx).Skills(selectedSkill)

        ' 대상 선택
        Dim validTargets As TargetResult
        validTargets = GetValidTargets(battle, battle.Heroes(heroIdx), battle.Heroes(heroIdx).Skills(selectedSkill))

        If Not validTargets.IsValid Then
            MsgBox validTargets.ErrorMessage, vbExclamation
            GoTo SkillSelect
        End If

        ' 전체 대상 / 자기 자신 스킬은 자동 선택
        Dim sk As Skill
        sk = battle.Heroes(heroIdx).Skills(selectedSkill)

        If sk.Targeting.TargetKind = TARGET_ALL_ENEMIES Or _
           sk.Targeting.TargetKind = TARGET_ALL_ALLIES Or _
           sk.Targeting.TargetKind = TARGET_SELF Then
            ' 자동 대상 결정
            result = ResolveTargets(battle, battle.Heroes(heroIdx), sk, validTargets.TargetIndices(1))
        Else
            ' 대상 선택 InputBox
            Dim targetMsg As String
            targetMsg = sk.SkillName & " - 대상 선택:" & vbCrLf & vbCrLf

            For i = 1 To validTargets.TargetCount
                Dim tIdx As Integer
                tIdx = validTargets.TargetIndices(i)
                Select Case sk.Targeting.TargetKind
                    Case TARGET_SINGLE_ENEMY, TARGET_MULTI_ENEMY
                        targetMsg = targetMsg & "  " & i & ". " & battle.Enemies(tIdx).CharName
                        targetMsg = targetMsg & " (위치" & battle.Enemies(tIdx).Position & ", HP:" & battle.Enemies(tIdx).CurrentHP & "/" & battle.Enemies(tIdx).MaxHP & ")" & vbCrLf
                    Case TARGET_SINGLE_ALLY, TARGET_SELF_AND_ALLY
                        targetMsg = targetMsg & "  " & i & ". " & battle.Heroes(tIdx).CharName
                        targetMsg = targetMsg & " (위치" & battle.Heroes(tIdx).Position & ", HP:" & battle.Heroes(tIdx).CurrentHP & "/" & battle.Heroes(tIdx).MaxHP & ")" & vbCrLf
                End Select
            Next i

            targetMsg = targetMsg & vbCrLf & "대상 번호를 입력하세요:"

TargetSelect:
            Dim targetInput As String
            targetInput = InputBox(targetMsg, "대상 선택")

            If targetInput = "" Then GoTo SkillSelect ' 취소 -> 스킬 재선택

            selectedTarget = Val(targetInput)
            If selectedTarget < 1 Or selectedTarget > validTargets.TargetCount Then
                MsgBox "올바른 대상 번호를 입력해주세요.", vbExclamation
                GoTo TargetSelect
            End If

            ' 실제 인덱스로 변환
            result = ResolveTargets(battle, battle.Heroes(heroIdx), sk, validTargets.TargetIndices(selectedTarget))
        End If

        ' 결과 처리 (데모: 간단한 데미지/힐 적용)
        If result.IsValid Then
            Dim logMsg As String
            logMsg = battle.Heroes(heroIdx).CharName & "이(가) " & sk.SkillName & " 사용! -> "

            For i = 1 To result.TargetCount
                Dim rIdx As Integer
                rIdx = result.TargetIndices(i)

                Select Case sk.EffectType
                    Case EFFECT_DAMAGE
                        ' 간단 데미지 계산
                        Dim dmg As Integer
                        dmg = battle.Heroes(heroIdx).Attack + sk.BasePower
                        If sk.Targeting.TargetKind = TARGET_SINGLE_ENEMY Or _
                           sk.Targeting.TargetKind = TARGET_MULTI_ENEMY Then
                            If battle.Heroes(heroIdx).Team = TEAM_HERO Then
                                dmg = dmg - battle.Enemies(rIdx).Defense
                                If dmg < 1 Then dmg = 1
                                battle.Enemies(rIdx).CurrentHP = battle.Enemies(rIdx).CurrentHP - dmg
                                If battle.Enemies(rIdx).CurrentHP <= 0 Then
                                    battle.Enemies(rIdx).CurrentHP = 0
                                    battle.Enemies(rIdx).State = STATE_DEAD
                                    logMsg = logMsg & battle.Enemies(rIdx).CharName & "에게 " & dmg & " 피해! [사망] "
                                Else
                                    logMsg = logMsg & battle.Enemies(rIdx).CharName & "에게 " & dmg & " 피해! "
                                End If
                            End If
                        ElseIf sk.Targeting.TargetKind = TARGET_ALL_ENEMIES Then
                            If battle.Heroes(heroIdx).Team = TEAM_HERO Then
                                dmg = dmg - battle.Enemies(rIdx).Defense
                                If dmg < 1 Then dmg = 1
                                battle.Enemies(rIdx).CurrentHP = battle.Enemies(rIdx).CurrentHP - dmg
                                If battle.Enemies(rIdx).CurrentHP <= 0 Then
                                    battle.Enemies(rIdx).CurrentHP = 0
                                    battle.Enemies(rIdx).State = STATE_DEAD
                                    logMsg = logMsg & battle.Enemies(rIdx).CharName & "에게 " & dmg & " 피해! [사망] "
                                Else
                                    logMsg = logMsg & battle.Enemies(rIdx).CharName & "에게 " & dmg & " 피해! "
                                End If
                            End If
                        End If

                    Case EFFECT_HEAL
                        Dim healAmt As Integer
                        healAmt = sk.BasePower
                        If battle.Heroes(heroIdx).Team = TEAM_HERO Then
                            battle.Heroes(rIdx).CurrentHP = battle.Heroes(rIdx).CurrentHP + healAmt
                            If battle.Heroes(rIdx).CurrentHP > battle.Heroes(rIdx).MaxHP Then
                                battle.Heroes(rIdx).CurrentHP = battle.Heroes(rIdx).MaxHP
                            End If
                            logMsg = logMsg & battle.Heroes(rIdx).CharName & " " & healAmt & " 회복! "
                        End If

                    Case EFFECT_BUFF
                        logMsg = logMsg & "버프 적용! "

                    Case EFFECT_DEBUFF
                        logMsg = logMsg & "디버프 적용! "

                    Case EFFECT_STRESS
                        logMsg = logMsg & "스트레스 부여! "
                End Select
            Next i

            AddBattleLog logMsg

            ' 사망 후 대형 정리
            CompactFormation battle, TEAM_ENEMY

            ' UI 갱신
            ClearHighlights
            RenderBattle battle
        End If

NextHero:
    Next heroIdx

    ' 턴 종료 메시지
    AddBattleLog "=== 턴 " & battle.CurrentTurn & " 종료 ==="
    MsgBox "영웅 파티의 턴이 종료되었습니다!" & vbCrLf & "Battle 시트에서 결과를 확인하세요.", vbInformation, "턴 종료"
End Sub
