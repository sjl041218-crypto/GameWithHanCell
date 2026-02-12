Attribute VB_Name = "ModTypes"
'==============================================================================
' ModTypes - 핵심 데이터 타입 정의
' 다키스트 던전 스타일 타겟팅 시스템의 기본 구조체들
'==============================================================================
Option Explicit

'--- 열거형 (Enums) ---

' 타겟 유형
Public Enum TargetType
    TARGET_SINGLE_ENEMY = 1     ' 적 단일 대상
    TARGET_MULTI_ENEMY = 2      ' 적 다중 대상 (연속 위치)
    TARGET_ALL_ENEMIES = 3      ' 적 전체
    TARGET_SINGLE_ALLY = 4      ' 아군 단일 대상
    TARGET_ALL_ALLIES = 5       ' 아군 전체
    TARGET_SELF = 6             ' 자기 자신
    TARGET_SELF_AND_ALLY = 7    ' 자신 + 아군 단일
End Enum

' 캐릭터 팀 구분
Public Enum TeamSide
    TEAM_HERO = 1               ' 영웅 파티
    TEAM_ENEMY = 2              ' 적 파티
End Enum

' 캐릭터 상태
Public Enum CharState
    STATE_ALIVE = 1
    STATE_DEAD = 0
    STATE_STUNNED = 2           ' 기절 (행동 불가)
End Enum

' 스킬 효과 유형
Public Enum SkillEffectType
    EFFECT_DAMAGE = 1           ' 피해
    EFFECT_HEAL = 2             ' 회복
    EFFECT_BUFF = 3             ' 버프
    EFFECT_DEBUFF = 4           ' 디버프
    EFFECT_MOVE = 5             ' 위치 이동
    EFFECT_STRESS = 6           ' 스트레스
End Enum

'--- 구조체 (Types) ---

' 타겟팅 규칙: 스킬 사용 조건과 대상 범위 정의
Public Type TargetingRule
    LaunchPositions(1 To 4) As Boolean  ' 시전 가능한 위치 (True=가능)
    TargetPositions(1 To 4) As Boolean  ' 대상 가능한 위치 (True=가능)
    TargetKind As TargetType             ' 타겟 유형
    MaxTargets As Integer                ' 최대 대상 수 (다중 대상 시)
End Type

' 스킬 정의
Public Type Skill
    SkillName As String          ' 스킬 이름
    Description As String        ' 설명
    Targeting As TargetingRule   ' 타겟팅 규칙
    EffectType As SkillEffectType ' 효과 유형
    BasePower As Integer         ' 기본 위력
    AccuracyMod As Integer       ' 명중 보정 (%)
    CritMod As Integer           ' 치명타 보정 (%)
    CooldownMax As Integer       ' 쿨다운 턴 수
    CooldownCurrent As Integer   ' 현재 남은 쿨다운
End Type

' 캐릭터 정의
Public Type Character
    CharName As String           ' 이름
    ClassName As String          ' 직업명
    Team As TeamSide             ' 소속 팀
    Position As Integer          ' 현재 위치 (1~4, 1=전열)
    State As CharState           ' 상태

    MaxHP As Integer             ' 최대 HP
    CurrentHP As Integer         ' 현재 HP
    Attack As Integer            ' 공격력
    Defense As Integer           ' 방어력
    Speed As Integer             ' 속도 (턴 순서)
    Accuracy As Integer          ' 기본 명중률 (%)
    Dodge As Integer             ' 회피율 (%)
    CritChance As Integer        ' 치명타 확률 (%)

    Skills(1 To 4) As Skill      ' 보유 스킬 (최대 4개)
    SkillCount As Integer        ' 실제 스킬 수
End Type

' 타겟 선택 결과
Public Type TargetResult
    IsValid As Boolean                   ' 유효한 타겟인가
    TargetIndices(1 To 4) As Integer     ' 대상 인덱스 목록
    TargetCount As Integer               ' 실제 대상 수
    ErrorMessage As String               ' 무효시 에러 메시지
End Type

' 전투 상태
Public Type BattleState
    Heroes(1 To 4) As Character          ' 영웅 파티 (최대 4명)
    Enemies(1 To 4) As Character         ' 적 파티 (최대 4명)
    HeroCount As Integer                 ' 실제 영웅 수
    EnemyCount As Integer                ' 실제 적 수
    CurrentTurn As Integer               ' 현재 턴 번호
    ActiveCharTeam As TeamSide           ' 현재 행동중인 캐릭터 팀
    ActiveCharIndex As Integer           ' 현재 행동중인 캐릭터 인덱스
End Type
