Attribute VB_Name = "modDayNight"
Option Explicit

' Global Time Variables
Public GameHour As Integer
Public GameMinute As Integer

' Internal State
Private LastTick As Long

' Color Phases (ARGB - XRGB actually since Alpha is 255)
' VB6 Hex literals for negative numbers (high bit set) can be tricky.
' &HFFFFFFFF is -1.
Private Const COLOR_DAY As Long = -1 ' White (FFFFFFFF)
Private Const COLOR_NIGHT As Long = &HFF202050 ' Dark Blueish
Private Const COLOR_DAWN As Long = &HFFCC8866 ' Orange/Reddish
Private Const COLOR_DUSK As Long = &HFF884488 ' Purpleish

Public Sub InitDayNight()
    GameHour = 12
    GameMinute = 0
    LastTick = GetTickCount()
End Sub

Public Sub UpdateDayNight()
    Dim CurrentTick As Long
    CurrentTick = GetTickCount()

    ' Update Time (Every 100ms = 1 game minute)
    If CurrentTick - LastTick > 100 Then
        GameMinute = GameMinute + 1
        If GameMinute >= 60 Then
            GameMinute = 0
            GameHour = GameHour + 1
            If GameHour >= 24 Then GameHour = 0
        End If
        LastTick = CurrentTick
    End If

    ' Calculate Lighting based on time
    ' 06:00 - 08:00 : Dawn (Night -> Day)
    ' 08:00 - 18:00 : Day
    ' 18:00 - 20:00 : Dusk (Day -> Night)
    ' 20:00 - 06:00 : Night

    Dim Factor As Single

    If GameHour >= 6 And GameHour < 8 Then
        ' Dawn
        Factor = ((GameHour - 6) * 60 + GameMinute) / 120.0
        base_light = InterpolateColor(COLOR_NIGHT, COLOR_DAY, Factor)

    ElseIf GameHour >= 8 And GameHour < 18 Then
        ' Day
        base_light = COLOR_DAY

    ElseIf GameHour >= 18 And GameHour < 20 Then
        ' Dusk
        Factor = ((GameHour - 18) * 60 + GameMinute) / 120.0
        base_light = InterpolateColor(COLOR_DAY, COLOR_NIGHT, Factor)

    Else
        ' Night
        base_light = COLOR_NIGHT
    End If

End Sub

Public Function GetGameTime() As String
    Dim h As String
    Dim m As String
    h = Trim(Str(GameHour))
    If Len(h) = 1 Then h = "0" & h
    m = Trim(Str(GameMinute))
    If Len(m) = 1 Then m = "0" & m
    GetGameTime = h & ":" & m
End Function

Private Function InterpolateColor(ByVal C1 As Long, ByVal C2 As Long, ByVal Factor As Single) As Long
    Dim R1 As Long, G1 As Long, B1 As Long
    Dim R2 As Long, G2 As Long, B2 As Long
    Dim R As Long, G As Long, B As Long

    ' Extract Components C1
    B1 = (C1 And &HFF&)
    G1 = (C1 And &HFF00&) / &H100&
    R1 = (C1 And &HFF0000) / &H10000

    ' Extract Components C2
    B2 = (C2 And &HFF&)
    G2 = (C2 And &HFF00&) / &H100&
    R2 = (C2 And &HFF0000) / &H10000

    ' Interpolate
    R = R1 + (R2 - R1) * Factor
    G = G1 + (G2 - G1) * Factor
    B = B1 + (B2 - B1) * Factor

    ' Recombine (Result = FF RR GG BB)
    ' Note: &HFF000000 is -16777216 in decimal long.
    ' We construct it safely.

    InterpolateColor = &HFF000000 Or (R * &H10000) Or (G * &H100) Or B

End Function
