Attribute VB_Name = "Module1"
Option Explicit

' ================= 常量 =================
Public Const MAX_TEACH_SUBJECTS As Integer = 10
Public Const MAX_TEACH_CLASSES As Integer = 10
Public Const MAX_PER_DAY As Integer = 20
Public Const DAYS_PER_WEEK As Integer = 7
Public Const MAX_SLOTS As Integer = 140
Public Const MAX_SUBJECTS As Integer = 200
Public Const DEFAULT_SLOT_PENALTY As Long = 10
Public Const PREFERRED_SLOT_PENALTY As Long = 0
Public Const AVOID_SLOT_PENALTY As Long = 30
Public Const SLOT_COST_DEFAULT As Long = 0
Public Const SLOT_COST_PREFERRED As Long = 1
Public Const SLOT_COST_AVOIDED As Long = 2
Public Const SLOT_COST_EXPLICIT As Long = 3
Public Const DEFAULT_SCHEDULE_CLASS_ID As Long = 1
Public Const SOLVER_MODEL_VERSION As Long = 2
Public Const MAX_ASSIGNMENTS As Long = MAX_SUBJECTS * MAX_SLOTS
Public Const SOLVER_ERROR_BUFFER_SIZE As Long = 512

' ================= 类型 =================
Public Type Class
    name As String * 32
    room As String * 32
End Type

Public Type Subject
    subjectId As Long
    name As String * 32
    teacher As String * 32
    className As String * 32
    remarkText As String * 512
    teacherId As Long
    classId As Long
    roomId As Long
    amount As Integer
    baseMaxPerDay As Integer
    maxPerDay As Integer
    validCnt As Integer
    baseValidTime(0 To MAX_SLOTS - 1) As Integer
    baseSlotPenalty(0 To MAX_SLOTS - 1) As Long
    validTime(0 To MAX_SLOTS - 1) As Integer
    slotPenalty(0 To MAX_SLOTS - 1) As Long
    slotCostMode(0 To MAX_SLOTS - 1) As Long
    slotRequired(0 To MAX_SLOTS - 1) As Integer
    preferConsecutive As Integer
    slots(0 To MAX_SLOTS - 1) As Integer
End Type

' This UDT intentionally contains only 32-bit numbers and fixed-size arrays.
' It is the only course record that will cross the VB6/C++ DLL boundary.
Public Type SolverCourse
    courseId As Long
    teacherId As Long
    classId As Long
    roomId As Long
    weeklyLessonCount As Long
    maxLessonsPerDay As Long
    preferConsecutive As Long
    slotAllowed(0 To MAX_SLOTS - 1) As Long
    slotPenalty(0 To MAX_SLOTS - 1) As Long
    slotCostMode(0 To MAX_SLOTS - 1) As Long
    slotRequired(0 To MAX_SLOTS - 1) As Long
End Type

' SolverProblemHeader gives C++ the exact slot layout. Resource ID 0 means
' "not constrained in this model"; only IDs greater than 0 consume a resource.
Public Type SolverProblemHeader
    modelVersion As Long
    courseCount As Long
    daysPerWeek As Long
    lessonsPerDay As Long
    activeSlotCount As Long
    randomSeed As Long
End Type

Public Type SolverAssignment
    courseId As Long
    slotIndex As Long
    cost As Long
End Type

Public Type Teacher
    name As String * 32
    teachSubjectName(0 To MAX_TEACH_SUBJECTS - 1) As String * 32
    teachClassName(0 To MAX_TEACH_CLASSES - 1) As String * 32
    busyTime(0 To MAX_SLOTS - 1) As Integer
End Type

' ================= 全局变量 =================
Public subjectCount As Integer
Public inputPath As String, outputPath As String
Public classes() As Class
Public teachers() As Teacher
Public subjects() As Subject     '1-base，固定容量 MAX_SUBJECTS，实际数量为 subjectCount
Public num_of_classes As Integer
Public dailyLessonCountConfirmed As Boolean
Public saturdayHasLessons As Boolean
Public sundayHasLessons As Boolean
Public dailyLessonCounts(0 To DAYS_PER_WEEK - 1) As Integer
Public globalSlotForbidden(0 To MAX_SLOTS - 1) As Integer
Public nextSubjectId As Long
Public solverCourses(0 To MAX_SUBJECTS - 1) As SolverCourse
Public solverCourseCount As Long
Public solverHeader As SolverProblemHeader
Public solverAssignments(0 To MAX_ASSIGNMENTS - 1) As SolverAssignment
Public solverAssignmentCount As Long
Public solverLastStatus As Long
Public solverHasResult As Boolean
Public solverRandomSeed As Long
Private solverErrorBuffer(0 To SOLVER_ERROR_BUFFER_SIZE - 1) As Byte

' Verified x86 stdcall export name. All arguments are fixed-width numeric data.
Public Declare Function SolveSchedule Lib "schedule_solver.dll" Alias "_solve_schedule@32" ( _
    ByRef header As SolverProblemHeader, _
    ByRef courses As SolverCourse, _
    ByVal courseCount As Long, _
    ByRef assignments As SolverAssignment, _
    ByVal assignmentCapacity As Long, _
    ByRef assignmentCount As Long, _
    ByRef errorMessage As Byte, _
    ByVal errorMessageCapacity As Long) As Long

' ================= 函数 =================
' 初始化一个空的科目；字符串置空，时间段均设为可用，slots 的 -1 表示未分配。
Public Sub InitSubject(ByRef s As Subject)
    Dim i As Integer

    s.name = ""
    s.subjectId = 0
    s.teacher = ""
    s.className = ""
    s.remarkText = ""
    s.teacherId = 0
    s.classId = 0
    s.roomId = 0
    s.amount = 0
    s.baseMaxPerDay = 1
    s.maxPerDay = 1
    s.preferConsecutive = 0
    s.validCnt = MAX_SLOTS
    For i = 0 To MAX_SLOTS - 1
        s.baseValidTime(i) = 1
        s.baseSlotPenalty(i) = DEFAULT_SLOT_PENALTY
        s.validTime(i) = 1
        s.slotPenalty(i) = DEFAULT_SLOT_PENALTY
        s.slotCostMode(i) = SLOT_COST_DEFAULT
        s.slotRequired(i) = 0
        s.slots(i) = -1
    Next i
End Sub

' 初始化科目数组（程序启动时调用一次）。
Public Sub InitSubjectArray()
    ReDim subjects(0 To MAX_SUBJECTS) As Subject
    subjectCount = 0
    nextSubjectId = 0
End Sub

' The physical grid uses the largest daily lesson count.  Individual days may
' contain fewer lessons, and globalSlotForbidden marks timetable-wide closures.
Public Sub InitializeScheduleCalendar(ByVal defaultLessonCount As Integer)
    Dim dayIndex As Integer
    Dim slotIndex As Integer

    If defaultLessonCount < 1 Or defaultLessonCount > MAX_PER_DAY Then defaultLessonCount = 6
    num_of_classes = defaultLessonCount
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        If dayIndex < 5 Then
            dailyLessonCounts(dayIndex) = defaultLessonCount
        Else
            dailyLessonCounts(dayIndex) = 0
        End If
    Next dayIndex
    saturdayHasLessons = False
    sundayHasLessons = False
    For slotIndex = 0 To MAX_SLOTS - 1
        globalSlotForbidden(slotIndex) = 0
    Next slotIndex
End Sub

Public Sub CopySubject(ByRef destination As Subject, ByRef source As Subject)
    Dim i As Integer

    destination.subjectId = source.subjectId
    destination.name = source.name
    destination.teacher = source.teacher
    destination.className = source.className
    destination.remarkText = source.remarkText
    destination.teacherId = source.teacherId
    destination.classId = source.classId
    destination.roomId = source.roomId
    destination.amount = source.amount
    destination.baseMaxPerDay = source.baseMaxPerDay
    destination.maxPerDay = source.maxPerDay
    destination.preferConsecutive = source.preferConsecutive
    destination.validCnt = source.validCnt
    For i = 0 To MAX_SLOTS - 1
        destination.baseValidTime(i) = source.baseValidTime(i)
        destination.baseSlotPenalty(i) = source.baseSlotPenalty(i)
        destination.validTime(i) = source.validTime(i)
        destination.slotPenalty(i) = source.slotPenalty(i)
        destination.slotCostMode(i) = source.slotCostMode(i)
        destination.slotRequired(i) = source.slotRequired(i)
        destination.slots(i) = source.slots(i)
    Next i
End Sub

' 向 subjects 数组追加一个科目，元素下标为 subjectCount + 1。
' 使用固定数组和显式复制，避免对含固定长度字符串的 UDT 直接赋值。
Public Function SubjectArrayAdd(ByRef s As Subject) As Boolean
    If subjectCount >= MAX_SUBJECTS Then Exit Function
    If s.subjectId = 0 Then
        nextSubjectId = nextSubjectId + 1
        s.subjectId = nextSubjectId
    End If
    subjectCount = subjectCount + 1
    CopySubject subjects(subjectCount), s
    InvalidateScheduleResult
    SubjectArrayAdd = True
End Function

' 删除下标为 idx 的科目（1-base），后续元素前移。
Public Function SubjectArrayDelete(ByVal idx As Integer) As Boolean
    Dim i As Integer
    Dim tmp As Subject
    If idx < 1 Or idx > subjectCount Then Exit Function
    For i = idx To subjectCount - 1
        CopySubject tmp, subjects(i + 1)
        CopySubject subjects(i), tmp
    Next i
    InitSubject subjects(subjectCount)
    subjectCount = subjectCount - 1
    InvalidateScheduleResult
    SubjectArrayDelete = True
End Function

' 课程、规则或日程发生变化后，旧课表不再可导出。
Public Sub InvalidateScheduleResult()
    solverHasResult = False
    solverAssignmentCount = 0
    solverLastStatus = 0
End Sub

' 只有用户确认每天课节数且至少创建了一门课程，才能开始排课。
Public Sub UpdateMainActionState()
    UserForm.Command2.Enabled = dailyLessonCountConfirmed
    UserForm.Command4.Enabled = (dailyLessonCountConfirmed And subjectCount > 0)
    UserForm.Command5.Enabled = solverHasResult
End Sub

Public Function TryParsePositiveInteger(ByVal textValue As String, ByRef parsedValue As Integer) As Boolean
    Dim normalizedValue As String
    Dim i As Integer
    Dim numericValue As Long

    normalizedValue = Trim$(textValue)
    Do While Len(normalizedValue) > 1 And Left$(normalizedValue, 1) = "0"
        normalizedValue = Mid$(normalizedValue, 2)
    Loop

    If Len(normalizedValue) = 0 Then Exit Function
    For i = 1 To Len(normalizedValue)
        If Mid$(normalizedValue, i, 1) < "0" Or Mid$(normalizedValue, i, 1) > "9" Then Exit Function
    Next i

    If Len(normalizedValue) > 5 Then Exit Function
    numericValue = CLng(normalizedValue)
    If numericValue < 1 Or numericValue > 32767 Then Exit Function

    parsedValue = CInt(numericValue)
    TryParsePositiveInteger = True
End Function

Public Function TryParseNonNegativeInteger(ByVal textValue As String, ByRef parsedValue As Integer) As Boolean
    Dim normalizedValue As String

    normalizedValue = Trim$(textValue)
    If normalizedValue = "0" Then
        parsedValue = 0
        TryParseNonNegativeInteger = True
        Exit Function
    End If
    TryParseNonNegativeInteger = TryParsePositiveInteger(normalizedValue, parsedValue)
End Function

Private Sub ResetSubjectRules(ByRef s As Subject)
    Dim slotIndex As Integer

    s.maxPerDay = s.baseMaxPerDay
    s.preferConsecutive = 0
    s.validCnt = 0
    For slotIndex = 0 To MAX_SLOTS - 1
        s.validTime(slotIndex) = s.baseValidTime(slotIndex)
        s.slotPenalty(slotIndex) = s.baseSlotPenalty(slotIndex)
        s.slotCostMode(slotIndex) = SLOT_COST_DEFAULT
        s.slotRequired(slotIndex) = 0
        If s.validTime(slotIndex) <> 0 Then s.validCnt = s.validCnt + 1
    Next slotIndex
End Sub

Private Sub UpdateValidSlotCount(ByRef s As Subject)
    Dim slotIndex As Integer

    s.validCnt = 0
    For slotIndex = 0 To MAX_SLOTS - 1
        If s.validTime(slotIndex) <> 0 Then s.validCnt = s.validCnt + 1
    Next slotIndex
End Sub

Private Function TryParseDayNumber(ByVal valueText As String, ByRef dayIndex As Integer) As Boolean
    valueText = Replace$(Trim$(valueText), "星期", "周")
    Select Case valueText
        Case "1", "周一": dayIndex = 0
        Case "2", "周二": dayIndex = 1
        Case "3", "周三": dayIndex = 2
        Case "4", "周四": dayIndex = 3
        Case "5", "周五": dayIndex = 4
        Case "6", "周六": dayIndex = 5
        Case "7", "周日", "周天": dayIndex = 6
        Case Else: Exit Function
    End Select
    TryParseDayNumber = True
End Function

Private Function ParseDayList(ByVal valueText As String, ByRef selectedDays() As Integer, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim dayIndex As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "星期列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        If Not TryParseDayNumber(CStr(item), dayIndex) Then
            errorMessage = "星期应写为周一到周日，或数字 1 到 7。"
            Exit Function
        End If
        selectedDays(dayIndex) = 1
    Next item
    ParseDayList = True
End Function

Private Function ParseLessonList(ByVal valueText As String, ByVal lessonsPerDay As Integer, ByRef selectedLessons() As Integer, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim lessonNumber As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "课节列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        If Not TryParsePositiveInteger(Trim$(CStr(item)), lessonNumber) Or lessonNumber > lessonsPerDay Then
            errorMessage = "课节应为 1 到 " & CStr(lessonsPerDay) & " 的整数。"
            Exit Function
        End If
        selectedLessons(lessonNumber - 1) = 1
    Next item
    ParseLessonList = True
End Function

Private Function TryParseDayLesson(ByVal valueText As String, ByVal lessonsPerDay As Integer, ByRef slotIndex As Integer, ByRef errorMessage As String) As Boolean
    Dim separatorPosition As Integer
    Dim dayIndex As Integer
    Dim lessonNumber As Integer

    valueText = Trim$(valueText)
    separatorPosition = InStr(valueText, "-")
    If separatorPosition <= 1 Or InStr(separatorPosition + 1, valueText, "-") > 0 Then
        errorMessage = "指定时段格式应为 周一-1，例如 周三-4。"
        Exit Function
    End If
    If Not TryParseDayNumber(Left$(valueText, separatorPosition - 1), dayIndex) Then
        errorMessage = "指定时段中的星期无效。"
        Exit Function
    End If
    If Not TryParsePositiveInteger(Mid$(valueText, separatorPosition + 1), lessonNumber) Or lessonNumber > lessonsPerDay Then
        errorMessage = "指定时段中的课节应为 1 到 " & CStr(lessonsPerDay) & "。"
        Exit Function
    End If
    slotIndex = dayIndex * lessonsPerDay + lessonNumber - 1
    TryParseDayLesson = True
End Function

Private Function SetSlotCostMode(ByRef s As Subject, ByVal slotIndex As Integer, ByVal costMode As Long, ByVal penaltyValue As Long, ByRef errorMessage As String) As Boolean
    If s.slotCostMode(slotIndex) <> SLOT_COST_DEFAULT And s.slotCostMode(slotIndex) <> costMode Then
        errorMessage = "同一时段不能同时设置优先、避免和指定惩罚。"
        Exit Function
    End If
    s.slotCostMode(slotIndex) = costMode
    s.slotPenalty(slotIndex) = penaltyValue
    SetSlotCostMode = True
End Function

Private Function ApplyDayAvailability(ByRef s As Subject, ByVal valueText As String, ByVal keepSelected As Boolean, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim selectedDays(0 To DAYS_PER_WEEK - 1) As Integer
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer

    If Not ParseDayList(valueText, selectedDays(), errorMessage) Then Exit Function
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        For lessonIndex = 0 To lessonsPerDay - 1
            slotIndex = dayIndex * lessonsPerDay + lessonIndex
            If (keepSelected And selectedDays(dayIndex) = 0) Or (Not keepSelected And selectedDays(dayIndex) <> 0) Then s.validTime(slotIndex) = 0
        Next lessonIndex
    Next dayIndex
    ApplyDayAvailability = True
End Function

Private Function ApplyLessonAvailability(ByRef s As Subject, ByVal valueText As String, ByVal keepSelected As Boolean, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim selectedLessons(0 To MAX_PER_DAY - 1) As Integer
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer

    If Not ParseLessonList(valueText, lessonsPerDay, selectedLessons(), errorMessage) Then Exit Function
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        For lessonIndex = 0 To lessonsPerDay - 1
            slotIndex = dayIndex * lessonsPerDay + lessonIndex
            If (keepSelected And selectedLessons(lessonIndex) = 0) Or (Not keepSelected And selectedLessons(lessonIndex) <> 0) Then s.validTime(slotIndex) = 0
        Next lessonIndex
    Next dayIndex
    ApplyLessonAvailability = True
End Function

Private Function ApplyPairAvailability(ByRef s As Subject, ByVal valueText As String, ByVal keepSelected As Boolean, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim selectedSlots(0 To MAX_SLOTS - 1) As Integer
    Dim values As Variant
    Dim item As Variant
    Dim slotIndex As Integer
    Dim activeSlotCount As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "指定时段列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        If Not TryParseDayLesson(CStr(item), lessonsPerDay, slotIndex, errorMessage) Then Exit Function
        selectedSlots(slotIndex) = 1
    Next item
    activeSlotCount = DAYS_PER_WEEK * lessonsPerDay
    For slotIndex = 0 To activeSlotCount - 1
        If (keepSelected And selectedSlots(slotIndex) = 0) Or (Not keepSelected And selectedSlots(slotIndex) <> 0) Then s.validTime(slotIndex) = 0
    Next slotIndex
    ApplyPairAvailability = True
End Function

Private Function ApplyDayCost(ByRef s As Subject, ByVal valueText As String, ByVal costMode As Long, ByVal penaltyValue As Long, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim selectedDays(0 To DAYS_PER_WEEK - 1) As Integer
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer

    If Not ParseDayList(valueText, selectedDays(), errorMessage) Then Exit Function
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        If selectedDays(dayIndex) <> 0 Then
            For lessonIndex = 0 To lessonsPerDay - 1
                slotIndex = dayIndex * lessonsPerDay + lessonIndex
                If Not SetSlotCostMode(s, slotIndex, costMode, penaltyValue, errorMessage) Then Exit Function
            Next lessonIndex
        End If
    Next dayIndex
    ApplyDayCost = True
End Function

Private Function ApplyLessonCost(ByRef s As Subject, ByVal valueText As String, ByVal costMode As Long, ByVal penaltyValue As Long, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim selectedLessons(0 To MAX_PER_DAY - 1) As Integer
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer

    If Not ParseLessonList(valueText, lessonsPerDay, selectedLessons(), errorMessage) Then Exit Function
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        For lessonIndex = 0 To lessonsPerDay - 1
            If selectedLessons(lessonIndex) <> 0 Then
                slotIndex = dayIndex * lessonsPerDay + lessonIndex
                If Not SetSlotCostMode(s, slotIndex, costMode, penaltyValue, errorMessage) Then Exit Function
            End If
        Next lessonIndex
    Next dayIndex
    ApplyLessonCost = True
End Function

Private Function ApplyPairCost(ByRef s As Subject, ByVal valueText As String, ByVal costMode As Long, ByVal penaltyValue As Long, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim slotIndex As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "指定时段列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        If Not TryParseDayLesson(CStr(item), lessonsPerDay, slotIndex, errorMessage) Then Exit Function
        If Not SetSlotCostMode(s, slotIndex, costMode, penaltyValue, errorMessage) Then Exit Function
    Next item
    ApplyPairCost = True
End Function

Private Function ApplyFixedPairList(ByRef s As Subject, ByVal valueText As String, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim slotIndex As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "固定时段列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        If Not TryParseDayLesson(CStr(item), lessonsPerDay, slotIndex, errorMessage) Then Exit Function
        s.slotRequired(slotIndex) = 1
    Next item
    ApplyFixedPairList = True
End Function

Private Function ApplyPairPenalty(ByRef s As Subject, ByVal valueText As String, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim pairText As String
    Dim separatorPosition As Integer
    Dim slotIndex As Integer
    Dim penaltyValue As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "指定惩罚列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        pairText = Trim$(CStr(item))
        separatorPosition = InStr(pairText, ":")
        If separatorPosition <= 1 Or InStr(separatorPosition + 1, pairText, ":") > 0 Then
            errorMessage = "指定惩罚格式应为 周一-1:15。"
            Exit Function
        End If
        If Not TryParseDayLesson(Left$(pairText, separatorPosition - 1), lessonsPerDay, slotIndex, errorMessage) Then Exit Function
        If Not TryParseNonNegativeInteger(Mid$(pairText, separatorPosition + 1), penaltyValue) Then
            errorMessage = "指定惩罚的费用必须是非负整数。"
            Exit Function
        End If
        If Not SetSlotCostMode(s, slotIndex, SLOT_COST_EXPLICIT, CLng(penaltyValue), errorMessage) Then Exit Function
    Next item
    ApplyPairPenalty = True
End Function

Private Function ApplyLegacySlotList(ByRef s As Subject, ByVal valueText As String, ByVal costMode As Long, ByVal penaltyValue As Long, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim slotNumber As Integer
    Dim slotIndex As Integer

    If Len(Trim$(valueText)) = 0 Then
        errorMessage = "旧版时间段编号列表不能为空。"
        Exit Function
    End If
    values = Split(valueText, ",")
    For Each item In values
        If Not TryParsePositiveInteger(Trim$(CStr(item)), slotNumber) Or slotNumber > MAX_SLOTS Then
            errorMessage = "旧版时间段编号应为 1 到 " & CStr(MAX_SLOTS) & "。"
            Exit Function
        End If
        slotIndex = slotNumber - 1
        If costMode = -1 Then
            s.validTime(slotIndex) = 0
        ElseIf Not SetSlotCostMode(s, slotIndex, costMode, penaltyValue, errorMessage) Then
            Exit Function
        End If
    Next item
    ApplyLegacySlotList = True
End Function

Private Function ApplyLegacyPenaltyList(ByRef s As Subject, ByVal valueText As String, ByRef errorMessage As String) As Boolean
    Dim values As Variant
    Dim item As Variant
    Dim pairText As String
    Dim separatorPosition As Integer
    Dim slotNumber As Integer
    Dim penaltyValue As Integer

    values = Split(valueText, ",")
    For Each item In values
        pairText = Trim$(CStr(item))
        separatorPosition = InStr(pairText, ":")
        If separatorPosition <= 1 Then
            errorMessage = "旧版惩罚格式应为 时间段编号:费用。"
            Exit Function
        End If
        If Not TryParsePositiveInteger(Left$(pairText, separatorPosition - 1), slotNumber) Or slotNumber > MAX_SLOTS Then
            errorMessage = "旧版惩罚中的时间段编号无效。"
            Exit Function
        End If
        If Not TryParseNonNegativeInteger(Mid$(pairText, separatorPosition + 1), penaltyValue) Then
            errorMessage = "旧版惩罚中的费用必须是非负整数。"
            Exit Function
        End If
        If Not SetSlotCostMode(s, slotNumber - 1, SLOT_COST_EXPLICIT, CLng(penaltyValue), errorMessage) Then Exit Function
    Next item
    ApplyLegacyPenaltyList = True
End Function

Private Function ValidateSubjectRuleState(ByRef s As Subject, ByVal activeSlotCount As Integer, ByVal lessonsPerDay As Integer, ByRef errorMessage As String) As Boolean
    Dim slotIndex As Integer
    Dim dayIndex As Integer
    Dim fixedCount As Integer
    Dim fixedCountPerDay(0 To DAYS_PER_WEEK - 1) As Integer

    For slotIndex = 0 To activeSlotCount - 1
        If s.slotRequired(slotIndex) <> 0 Then
            fixedCount = fixedCount + 1
            dayIndex = slotIndex \ lessonsPerDay
            fixedCountPerDay(dayIndex) = fixedCountPerDay(dayIndex) + 1
            If Not IsScheduleSlotEnabled(slotIndex) Then
                errorMessage = "固定时段位于不存在或全局禁排的时间段。"
                Exit Function
            End If
            If s.validTime(slotIndex) = 0 Then
                errorMessage = "固定时段不能同时被禁排或排除在允许范围之外。"
                Exit Function
            End If
        End If
    Next slotIndex
    If fixedCount > s.amount Then
        errorMessage = "固定时段数量不能超过该课程的每周课时。"
        Exit Function
    End If
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        If fixedCountPerDay(dayIndex) > s.maxPerDay Then
            errorMessage = "同一天的固定时段数量不能超过每天最多课时。"
            Exit Function
        End If
    Next dayIndex
    ValidateSubjectRuleState = True
End Function

Public Function ApplyRemarkRules(ByRef s As Subject, ByVal ruleText As String, ByRef errorMessage As String) As Boolean
    Dim candidate As Subject
    Dim rules As Variant
    Dim ruleItem As Variant
    Dim entryText As String
    Dim equalPosition As Integer
    Dim ruleName As String
    Dim ruleValue As String
    Dim lessonsPerDay As Integer
    Dim activeSlotCount As Integer

    ruleText = Trim$(ruleText)
    ruleText = Replace(ruleText, "；", ";")
    ruleText = Replace(ruleText, "，", ",")
    ruleText = Replace(ruleText, "：", ":")
    ruleText = Replace(ruleText, "。", "")
    If Len(ruleText) > 512 Then
        errorMessage = "备注规则不能超过 512 个字符。"
        Exit Function
    End If

    CopySubject candidate, s
    ResetSubjectRules candidate
    If Len(ruleText) = 0 Then
        candidate.remarkText = ""
        CopySubject s, candidate
        ApplyRemarkRules = True
        Exit Function
    End If
    lessonsPerDay = num_of_classes
    activeSlotCount = GetActiveSlotCount()
    If lessonsPerDay < 1 Or activeSlotCount = 0 Then
        errorMessage = "请先在日程设置中确认每天课节数，再设置排课规则。"
        Exit Function
    End If

    rules = Split(ruleText, ";")
    For Each ruleItem In rules
        entryText = Trim$(CStr(ruleItem))
        equalPosition = InStr(entryText, "=")
        If equalPosition <= 1 Then
            errorMessage = "规则格式应为 名称=值，并使用分号分隔。"
            Exit Function
        End If
        ruleName = LCase$(Trim$(Left$(entryText, equalPosition - 1)))
        ruleValue = Trim$(Mid$(entryText, equalPosition + 1))
        Select Case ruleName
            Case "禁排星期": If Not ApplyDayAvailability(candidate, ruleValue, False, lessonsPerDay, errorMessage) Then Exit Function
            Case "禁排课节", "禁排第几节": If Not ApplyLessonAvailability(candidate, ruleValue, False, lessonsPerDay, errorMessage) Then Exit Function
            Case "禁排时段", "禁排指定时段": If Not ApplyPairAvailability(candidate, ruleValue, False, lessonsPerDay, errorMessage) Then Exit Function
            Case "允许星期": If Not ApplyDayAvailability(candidate, ruleValue, True, lessonsPerDay, errorMessage) Then Exit Function
            Case "允许课节", "允许第几节": If Not ApplyLessonAvailability(candidate, ruleValue, True, lessonsPerDay, errorMessage) Then Exit Function
            Case "允许时段", "允许指定时段": If Not ApplyPairAvailability(candidate, ruleValue, True, lessonsPerDay, errorMessage) Then Exit Function
            Case "固定时段": If Not ApplyFixedPairList(candidate, ruleValue, lessonsPerDay, errorMessage) Then Exit Function
            Case "优先星期": If Not ApplyDayCost(candidate, ruleValue, SLOT_COST_PREFERRED, PREFERRED_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
            Case "优先课节", "优先第几节": If Not ApplyLessonCost(candidate, ruleValue, SLOT_COST_PREFERRED, PREFERRED_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
            Case "优先时段", "优先指定时段": If Not ApplyPairCost(candidate, ruleValue, SLOT_COST_PREFERRED, PREFERRED_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
            Case "避免星期": If Not ApplyDayCost(candidate, ruleValue, SLOT_COST_AVOIDED, AVOID_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
            Case "避免课节", "避免第几节": If Not ApplyLessonCost(candidate, ruleValue, SLOT_COST_AVOIDED, AVOID_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
            Case "避免时段", "避免指定时段": If Not ApplyPairCost(candidate, ruleValue, SLOT_COST_AVOIDED, AVOID_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
            Case "指定惩罚": If Not ApplyPairPenalty(candidate, ruleValue, lessonsPerDay, errorMessage) Then Exit Function
            Case "偏好连堂"
                Select Case LCase$(ruleValue)
                    Case "是", "1", "true", "开启": candidate.preferConsecutive = 1
                    Case "否", "0", "false", "关闭": candidate.preferConsecutive = 0
                    Case Else
                        errorMessage = "偏好连堂只能填写 是 或 否。"
                        Exit Function
                End Select
            Case "禁排", "forbid"
                If InStr(ruleValue, "-") > 0 Then
                    If Not ApplyPairAvailability(candidate, ruleValue, False, lessonsPerDay, errorMessage) Then Exit Function
                ElseIf Not ApplyLegacySlotList(candidate, ruleValue, -1, 0, errorMessage) Then
                    Exit Function
                End If
            Case "优先", "prefer"
                If InStr(ruleValue, "-") > 0 Then
                    If Not ApplyPairCost(candidate, ruleValue, SLOT_COST_PREFERRED, PREFERRED_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
                ElseIf Not ApplyLegacySlotList(candidate, ruleValue, SLOT_COST_PREFERRED, PREFERRED_SLOT_PENALTY, errorMessage) Then
                    Exit Function
                End If
            Case "避免", "avoid"
                If InStr(ruleValue, "-") > 0 Then
                    If Not ApplyPairCost(candidate, ruleValue, SLOT_COST_AVOIDED, AVOID_SLOT_PENALTY, lessonsPerDay, errorMessage) Then Exit Function
                ElseIf Not ApplyLegacySlotList(candidate, ruleValue, SLOT_COST_AVOIDED, AVOID_SLOT_PENALTY, errorMessage) Then
                    Exit Function
                End If
            Case "惩罚", "penalty"
                If InStr(ruleValue, "-") > 0 Then
                    If Not ApplyPairPenalty(candidate, ruleValue, lessonsPerDay, errorMessage) Then Exit Function
                ElseIf Not ApplyLegacyPenaltyList(candidate, ruleValue, errorMessage) Then
                    Exit Function
                End If
            Case Else
                errorMessage = "不支持的规则：" & ruleName
                Exit Function
        End Select
    Next ruleItem

    If Not ValidateSubjectRuleState(candidate, activeSlotCount, lessonsPerDay, errorMessage) Then Exit Function
    candidate.remarkText = ruleText
    UpdateValidSlotCount candidate
    CopySubject s, candidate
    ApplyRemarkRules = True
End Function

Private Function GetActiveSlotCount() As Integer
    If num_of_classes < 1 Or num_of_classes > MAX_PER_DAY Then Exit Function
    GetActiveSlotCount = DAYS_PER_WEEK * num_of_classes
End Function

Private Function IsScheduleDayEnabled(ByVal dayIndex As Integer) As Boolean
    If dayIndex < 0 Or dayIndex >= DAYS_PER_WEEK Then Exit Function
    IsScheduleDayEnabled = (dailyLessonCounts(dayIndex) > 0)
End Function

Private Function IsScheduleSlotExisting(ByVal slotIndex As Integer) As Boolean
    Dim dayIndex As Integer
    Dim lessonIndex As Integer

    If num_of_classes < 1 Or slotIndex < 0 Or slotIndex >= DAYS_PER_WEEK * num_of_classes Then Exit Function
    dayIndex = slotIndex \ num_of_classes
    lessonIndex = slotIndex Mod num_of_classes
    If lessonIndex >= dailyLessonCounts(dayIndex) Then Exit Function
    IsScheduleSlotExisting = True
End Function

Private Function IsScheduleSlotEnabled(ByVal slotIndex As Integer) As Boolean
    If Not IsScheduleSlotExisting(slotIndex) Then Exit Function
    IsScheduleSlotEnabled = (globalSlotForbidden(slotIndex) = 0)
End Function

Private Function GetScheduleUnavailableCellText(ByVal dayIndex As Integer, ByVal lessonIndex As Integer) As String
    If dayIndex < 0 Or dayIndex >= DAYS_PER_WEEK Or lessonIndex < 0 Or lessonIndex >= num_of_classes Then Exit Function
    If lessonIndex >= dailyLessonCounts(dayIndex) Then
        GetScheduleUnavailableCellText = "无此课节"
    Else
        GetScheduleUnavailableCellText = "全局停课"
    End If
End Function

Private Function GetScheduleDayHeader(ByVal dayIndex As Integer) As String
    GetScheduleDayHeader = "星期" & Mid$("一二三四五六日", dayIndex + 1, 1)
    If IsScheduleDayEnabled(dayIndex) Then
        GetScheduleDayHeader = GetScheduleDayHeader & "（" & CStr(dailyLessonCounts(dayIndex)) & "节）"
    Else
        GetScheduleDayHeader = GetScheduleDayHeader & "（停课）"
    End If
End Function

Public Function ApplyGlobalForbiddenSlots(ByVal valueText As String, ByRef errorMessage As String) As Boolean
    Dim candidate(0 To MAX_SLOTS - 1) As Integer
    Dim values As Variant
    Dim item As Variant
    Dim slotIndex As Integer
    Dim index As Integer

    errorMessage = ""
    valueText = Trim$(valueText)
    valueText = Replace$(valueText, "，", ",")
    If Len(valueText) > 0 Then
        values = Split(valueText, ",")
        For Each item In values
            If Not TryParseDayLesson(Trim$(CStr(item)), num_of_classes, slotIndex, errorMessage) Then Exit Function
            If Not IsScheduleSlotExisting(slotIndex) Then
                errorMessage = "全局禁排时段必须是实际存在的课节，例如 周三-4。"
                Exit Function
            End If
            candidate(slotIndex) = 1
        Next item
    End If
    For index = 0 To MAX_SLOTS - 1
        globalSlotForbidden(index) = candidate(index)
    Next index
    ApplyGlobalForbiddenSlots = True
End Function

Public Function GetGlobalForbiddenSlotsText() As String
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer
    Dim itemText As String
    Dim resultText As String

    If num_of_classes < 1 Then Exit Function
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        For lessonIndex = 0 To num_of_classes - 1
            slotIndex = dayIndex * num_of_classes + lessonIndex
            If globalSlotForbidden(slotIndex) <> 0 Then
                itemText = "周" & Mid$("一二三四五六日", dayIndex + 1, 1) & "-" & CStr(lessonIndex + 1)
                If Len(resultText) > 0 Then resultText = resultText & ","
                resultText = resultText & itemText
            End If
        Next lessonIndex
    Next dayIndex
    GetGlobalForbiddenSlotsText = resultText
End Function

Private Function GetCourseWeeklyCapacity(ByRef s As Subject, ByVal activeLessonsPerDay As Integer) As Integer
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer
    Dim allowedToday As Integer

    For dayIndex = 0 To DAYS_PER_WEEK - 1
        If IsScheduleDayEnabled(dayIndex) Then
            allowedToday = 0
            For lessonIndex = 0 To activeLessonsPerDay - 1
                slotIndex = dayIndex * activeLessonsPerDay + lessonIndex
                If IsScheduleSlotEnabled(slotIndex) And s.validTime(slotIndex) <> 0 Then allowedToday = allowedToday + 1
            Next lessonIndex
            If allowedToday > s.maxPerDay Then allowedToday = s.maxPerDay
            GetCourseWeeklyCapacity = GetCourseWeeklyCapacity + allowedToday
        End If
    Next dayIndex
End Function

Public Function BuildSolverCourseBuffer(ByRef errorMessage As String) As Boolean
    Dim courseIndex As Integer
    Dim slotIndex As Integer
    Dim dayIndex As Integer
    Dim activeSlotCount As Integer
    Dim weeklyCapacity As Integer
    Dim totalRequestedLessons As Long
    Dim enabledSlotCount As Long
    Dim fixedSlotOwner(0 To MAX_SLOTS - 1) As Long

    errorMessage = ""
    activeSlotCount = GetActiveSlotCount()
    If activeSlotCount = 0 Then
        errorMessage = "请先设置每天课节数，范围为 1 到 " & CStr(MAX_PER_DAY) & "。"
        Exit Function
    End If

    For slotIndex = 0 To activeSlotCount - 1
        If IsScheduleSlotEnabled(slotIndex) Then enabledSlotCount = enabledSlotCount + 1
    Next slotIndex

    ' Validate every course before changing the last complete DLL buffer.
    For courseIndex = 1 To subjectCount
        If subjects(courseIndex).subjectId <= 0 Then
            errorMessage = "课程 " & Trim$(subjects(courseIndex).name) & " 缺少稳定课程 ID。"
            Exit Function
        End If
        If subjects(courseIndex).amount <= 0 Then
            errorMessage = "课程 " & Trim$(subjects(courseIndex).name) & " 的课时数量必须大于 0。"
            Exit Function
        End If
        If subjects(courseIndex).maxPerDay < 1 Or subjects(courseIndex).maxPerDay > num_of_classes Then
            errorMessage = "课程 " & Trim$(subjects(courseIndex).name) & " 的每天最多设置无效。"
            Exit Function
        End If
        weeklyCapacity = GetCourseWeeklyCapacity(subjects(courseIndex), num_of_classes)
        If weeklyCapacity < subjects(courseIndex).amount Then
            errorMessage = "课程 " & Trim$(subjects(courseIndex).name) & " 在当前可用时间段和每天最多限制下，最多只能安排 " & CStr(weeklyCapacity) & " 节。"
            Exit Function
        End If
        totalRequestedLessons = totalRequestedLessons + CLng(subjects(courseIndex).amount)
        For slotIndex = 0 To activeSlotCount - 1
            If subjects(courseIndex).slotRequired(slotIndex) <> 0 Then
                If Not IsScheduleSlotEnabled(slotIndex) Then
                    errorMessage = "课程 " & Trim$(subjects(courseIndex).name) & " 的固定时段位于不存在或全局禁排的时间段。"
                    Exit Function
                End If
                If subjects(courseIndex).validTime(slotIndex) = 0 Then
                    errorMessage = "课程 " & Trim$(subjects(courseIndex).name) & " 的固定时段已被禁排。"
                    Exit Function
                End If
                If fixedSlotOwner(slotIndex) <> 0 Then
                    errorMessage = "固定时段冲突：课程 " & Trim$(subjects(courseIndex).name) & " 与课程 " & Trim$(subjects(fixedSlotOwner(slotIndex)).name) & " 占用了同一时段。"
                    Exit Function
                End If
                fixedSlotOwner(slotIndex) = courseIndex
            End If
        Next slotIndex
    Next courseIndex
    If totalRequestedLessons > enabledSlotCount Then
        errorMessage = "所有课程的周课时总数为 " & CStr(totalRequestedLessons) & "，超过单一课表可用的 " & CStr(enabledSlotCount) & " 个时间段。"
        Exit Function
    End If

    solverHeader.modelVersion = SOLVER_MODEL_VERSION
    solverHeader.courseCount = CLng(subjectCount)
    solverHeader.daysPerWeek = DAYS_PER_WEEK
    solverHeader.lessonsPerDay = CLng(num_of_classes)
    solverHeader.activeSlotCount = CLng(activeSlotCount)
    Randomize Timer
    solverRandomSeed = CLng(Rnd * 2147480000#)
    solverHeader.randomSeed = solverRandomSeed
    solverCourseCount = CLng(subjectCount)

    For courseIndex = 1 To subjectCount
        solverCourses(courseIndex - 1).courseId = subjects(courseIndex).subjectId
        ' This version produces one timetable for one class.  Every course
        ' therefore consumes the same class-time resource and cannot overlap.
        solverCourses(courseIndex - 1).teacherId = 0
        solverCourses(courseIndex - 1).classId = DEFAULT_SCHEDULE_CLASS_ID
        solverCourses(courseIndex - 1).roomId = 0
        solverCourses(courseIndex - 1).weeklyLessonCount = CLng(subjects(courseIndex).amount)
        solverCourses(courseIndex - 1).maxLessonsPerDay = CLng(subjects(courseIndex).maxPerDay)
        solverCourses(courseIndex - 1).preferConsecutive = CLng(subjects(courseIndex).preferConsecutive)
        For slotIndex = 0 To MAX_SLOTS - 1
            If slotIndex < activeSlotCount And IsScheduleSlotEnabled(slotIndex) Then
                solverCourses(courseIndex - 1).slotAllowed(slotIndex) = CLng(subjects(courseIndex).validTime(slotIndex))
                solverCourses(courseIndex - 1).slotPenalty(slotIndex) = subjects(courseIndex).slotPenalty(slotIndex)
                solverCourses(courseIndex - 1).slotCostMode(slotIndex) = subjects(courseIndex).slotCostMode(slotIndex)
                solverCourses(courseIndex - 1).slotRequired(slotIndex) = CLng(subjects(courseIndex).slotRequired(slotIndex))
            Else
                solverCourses(courseIndex - 1).slotAllowed(slotIndex) = 0
                solverCourses(courseIndex - 1).slotPenalty(slotIndex) = 0
                solverCourses(courseIndex - 1).slotCostMode(slotIndex) = SLOT_COST_DEFAULT
                solverCourses(courseIndex - 1).slotRequired(slotIndex) = 0
            End If
        Next slotIndex
    Next courseIndex
    BuildSolverCourseBuffer = True
End Function

Private Function ReadDllErrorMessage() As String
    Dim byteIndex As Long
    Dim resultText As String

    For byteIndex = 0 To SOLVER_ERROR_BUFFER_SIZE - 1
        If solverErrorBuffer(byteIndex) = 0 Then Exit For
        resultText = resultText & Chr$(solverErrorBuffer(byteIndex))
    Next byteIndex
    ReadDllErrorMessage = resultText
End Function

Private Function GetSubjectIndexById(ByVal courseId As Long) As Integer
    Dim subjectIndex As Integer

    For subjectIndex = 1 To subjectCount
        If subjects(subjectIndex).subjectId = courseId Then
            GetSubjectIndexById = subjectIndex
            Exit Function
        End If
    Next subjectIndex
End Function

Private Sub ApplySolverAssignmentsToSubjects()
    Dim subjectIndex As Integer
    Dim slotIndex As Integer
    Dim assignmentIndex As Long

    For subjectIndex = 1 To subjectCount
        For slotIndex = 0 To MAX_SLOTS - 1
            subjects(subjectIndex).slots(slotIndex) = -1
        Next slotIndex
    Next subjectIndex

    For assignmentIndex = 0 To solverAssignmentCount - 1
        subjectIndex = GetSubjectIndexById(solverAssignments(assignmentIndex).courseId)
        slotIndex = solverAssignments(assignmentIndex).slotIndex
        If subjectIndex > 0 And slotIndex >= 0 And slotIndex < MAX_SLOTS Then
            subjects(subjectIndex).slots(slotIndex) = 1
        End If
    Next assignmentIndex
End Sub

Public Function RunScheduleSolver(ByRef errorMessage As String) As Boolean
    Dim byteIndex As Long
    Dim solverStatus As Long

    errorMessage = ""
    If Not BuildSolverCourseBuffer(errorMessage) Then Exit Function

    For byteIndex = 0 To SOLVER_ERROR_BUFFER_SIZE - 1
        solverErrorBuffer(byteIndex) = 0
    Next byteIndex
    solverAssignmentCount = 0
    On Error GoTo DllCallFailed
    solverStatus = SolveSchedule(solverHeader, solverCourses(0), solverCourseCount, _
                                 solverAssignments(0), MAX_ASSIGNMENTS, solverAssignmentCount, _
                                 solverErrorBuffer(0), SOLVER_ERROR_BUFFER_SIZE)
    On Error GoTo 0
    If solverStatus < 0 Then
        errorMessage = ReadDllErrorMessage()
        If Len(errorMessage) = 0 Then errorMessage = "DLL call failed."
        Exit Function
    End If

    solverLastStatus = solverStatus
    solverHasResult = True
    ApplySolverAssignmentsToSubjects
    errorMessage = ReadDllErrorMessage()
    If solverStatus = 1 And Len(errorMessage) = 0 Then errorMessage = "Partial schedule generated."
    RunScheduleSolver = True
    Exit Function

DllCallFailed:
    solverAssignmentCount = 0
    solverHasResult = False
    errorMessage = "无法加载或调用 schedule_solver.dll（错误 " & CStr(Err.Number) & "）：" & Err.Description
End Function

Private Function EscapeCsvValue(ByVal valueText As String) As String
    Dim firstCharacter As String
    Dim firstPosition As Integer

    ' Excel 会把这些前缀解释为公式；前置单引号可强制作为文本打开。
    firstPosition = 1
    Do While firstPosition <= Len(valueText) And _
             (Mid$(valueText, firstPosition, 1) = " " Or Mid$(valueText, firstPosition, 1) = vbTab)
        firstPosition = firstPosition + 1
    Loop
    If firstPosition <= Len(valueText) Then
        firstCharacter = Mid$(valueText, firstPosition, 1)
        If firstCharacter = "=" Or firstCharacter = "+" Or firstCharacter = "-" Or firstCharacter = "@" Then
            valueText = "'" & valueText
        End If
    End If
    EscapeCsvValue = Chr$(34) & Replace$(valueText, Chr$(34), Chr$(34) & Chr$(34)) & Chr$(34)
End Function

' 导出当前已完成的单一班级课表。CSV 使用系统 ANSI/GBK 编码，Excel 可直接按中文打开。
Public Function ExportScheduleCsv(ByVal filePath As String, ByRef errorMessage As String) As Boolean
    Dim fileNumber As Integer
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer
    Dim assignmentIndex As Long
    Dim courseIndex As Integer
    Dim coursesInSlot As Integer
    Dim cellText As String
    Dim rowText As String

    errorMessage = ""
    filePath = Trim$(filePath)
    If Not solverHasResult Then
        errorMessage = "请先成功完成排课，再输出表格。"
        Exit Function
    End If
    If num_of_classes < 1 Then
        errorMessage = "当前日程没有可输出的课节。"
        Exit Function
    End If
    If Len(filePath) = 0 Then
        errorMessage = "请指定输出文件路径。"
        Exit Function
    End If

    On Error GoTo ExportFailed
    fileNumber = FreeFile
    Open filePath For Output As #fileNumber

    rowText = EscapeCsvValue("节次")
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        rowText = rowText & "," & EscapeCsvValue(GetScheduleDayHeader(dayIndex))
    Next dayIndex
    Print #fileNumber, rowText

    For lessonIndex = 0 To num_of_classes - 1
        rowText = EscapeCsvValue("第" & CStr(lessonIndex + 1) & "节课")
        For dayIndex = 0 To DAYS_PER_WEEK - 1
            slotIndex = dayIndex * num_of_classes + lessonIndex
            cellText = ""
            coursesInSlot = 0
            If Not IsScheduleSlotEnabled(slotIndex) Then
                cellText = GetScheduleUnavailableCellText(dayIndex, lessonIndex)
            Else
                For assignmentIndex = 0 To solverAssignmentCount - 1
                    If solverAssignments(assignmentIndex).slotIndex = slotIndex Then
                        courseIndex = GetSubjectIndexById(solverAssignments(assignmentIndex).courseId)
                        If courseIndex > 0 Then
                            coursesInSlot = coursesInSlot + 1
                            If coursesInSlot = 1 Then cellText = Trim$(subjects(courseIndex).name)
                        End If
                    End If
                Next assignmentIndex
                If coursesInSlot = 0 Then
                    cellText = "-"
                ElseIf coursesInSlot > 1 Then
                    cellText = "【排课冲突】"
                End If
            End If
            rowText = rowText & "," & EscapeCsvValue(cellText)
        Next dayIndex
        Print #fileNumber, rowText
    Next lessonIndex

    Close #fileNumber
    ExportScheduleCsv = True
    Exit Function

ExportFailed:
    errorMessage = "无法输出 CSV 表格（错误 " & CStr(Err.Number) & "）：“" & Err.Description & "”。"
    On Error Resume Next
    If fileNumber <> 0 Then Close #fileNumber
End Function

Public Sub RenderSolverScheduleDisplay()
    Const ROW_HEADER_WIDTH As Integer = 10
    Const DAY_CELL_WIDTH As Integer = 24
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim slotIndex As Integer
    Dim assignmentIndex As Long
    Dim courseIndex As Integer
    Dim headerText As String
    Dim displayText As String
    Dim cellText As String
    Dim separatorLine As String
    Dim coursesInSlot As Integer

    headerText = FormatSubjectCell("节次", ROW_HEADER_WIDTH, False)
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        headerText = headerText & " | " & FormatSubjectCell(GetScheduleDayHeader(dayIndex), DAY_CELL_WIDTH, False)
    Next dayIndex
    separatorLine = String$(ROW_HEADER_WIDTH + DAYS_PER_WEEK * DAY_CELL_WIDTH + DAYS_PER_WEEK * 3, "-")
    displayText = headerText & vbCrLf & separatorLine
    For lessonIndex = 0 To num_of_classes - 1
        displayText = displayText & vbCrLf & FormatSubjectCell("第" & CStr(lessonIndex + 1) & "节课", ROW_HEADER_WIDTH, False)
        For dayIndex = 0 To DAYS_PER_WEEK - 1
            slotIndex = dayIndex * num_of_classes + lessonIndex
            cellText = ""
            coursesInSlot = 0
            If Not IsScheduleSlotEnabled(slotIndex) Then
                cellText = GetScheduleUnavailableCellText(dayIndex, lessonIndex)
            Else
                For assignmentIndex = 0 To solverAssignmentCount - 1
                    If solverAssignments(assignmentIndex).slotIndex = slotIndex Then
                        courseIndex = GetSubjectIndexById(solverAssignments(assignmentIndex).courseId)
                        If courseIndex > 0 Then
                            coursesInSlot = coursesInSlot + 1
                            If coursesInSlot = 1 Then cellText = Trim$(subjects(courseIndex).name)
                        End If
                    End If
                Next assignmentIndex
                If coursesInSlot = 0 Then
                    cellText = "-"
                ElseIf coursesInSlot > 1 Then
                    cellText = "【排课冲突】"
                End If
            End If
            displayText = displayText & " | " & FormatSubjectCell(cellText, DAY_CELL_WIDTH, False)
        Next dayIndex
    Next lessonIndex
    ScheduleForm.Schedule.Text = displayText
End Sub

Private Function GetDisplayCharacterWidth(ByVal characterText As String) As Integer
    Dim characterCode As Integer

    characterCode = AscW(characterText)
    If characterCode < 0 Or characterCode > 255 Then
        GetDisplayCharacterWidth = 2
    Else
        GetDisplayCharacterWidth = 1
    End If
End Function

Private Function FormatSubjectCell(ByVal valueText As String, ByVal cellWidth As Integer, ByVal alignRight As Boolean) As String
    Dim sourceText As String
    Dim resultText As String
    Dim characterText As String
    Dim characterIndex As Integer
    Dim usedWidth As Integer
    Dim characterWidth As Integer
    Dim paddingWidth As Integer

    sourceText = Trim$(valueText)
    For characterIndex = 1 To Len(sourceText)
        characterText = Mid$(sourceText, characterIndex, 1)
        characterWidth = GetDisplayCharacterWidth(characterText)
        If usedWidth + characterWidth > cellWidth Then Exit For
        resultText = resultText & characterText
        usedWidth = usedWidth + characterWidth
    Next characterIndex

    paddingWidth = cellWidth - usedWidth
    If alignRight Then
        FormatSubjectCell = String$(paddingWidth, " ") & resultText
    Else
        FormatSubjectCell = resultText & String$(paddingWidth, " ")
    End If
End Function

Public Sub RefreshSubjectGrid()
    Const INDEX_WIDTH As Integer = 4
    Const NAME_WIDTH As Integer = 20
    Const WEEKLY_HOURS_WIDTH As Integer = 10
    Const DAILY_LIMIT_WIDTH As Integer = 10
    Const CONSECUTIVE_WIDTH As Integer = 10
    Const REMARK_WIDTH As Integer = 30
    Dim i As Integer
    Dim displayText As String
    Dim separatorLine As String
    Dim consecutiveText As String

    displayText = FormatSubjectCell("序号", INDEX_WIDTH, False) & " | " & _
                  FormatSubjectCell("课程名称", NAME_WIDTH, False) & " | " & _
                  FormatSubjectCell("每周课时", WEEKLY_HOURS_WIDTH, True) & " | " & _
                  FormatSubjectCell("每天最多", DAILY_LIMIT_WIDTH, True) & " | " & _
                  FormatSubjectCell("连堂偏好", CONSECUTIVE_WIDTH, False) & " | " & _
                  FormatSubjectCell("备注规则", REMARK_WIDTH, False)
    separatorLine = String$(INDEX_WIDTH + NAME_WIDTH + WEEKLY_HOURS_WIDTH + DAILY_LIMIT_WIDTH + CONSECUTIVE_WIDTH + REMARK_WIDTH + 15, "-")
    displayText = displayText & vbCrLf & separatorLine
    For i = 1 To subjectCount
        If subjects(i).preferConsecutive <> 0 Then
            consecutiveText = "尽量连堂"
        Else
            consecutiveText = "不要求"
        End If
        displayText = displayText & vbCrLf & _
                      FormatSubjectCell(CStr(i), INDEX_WIDTH, True) & " | " & _
                      FormatSubjectCell(subjects(i).name, NAME_WIDTH, False) & " | " & _
                      FormatSubjectCell(CStr(subjects(i).amount), WEEKLY_HOURS_WIDTH, True) & " | " & _
                      FormatSubjectCell(CStr(subjects(i).maxPerDay), DAILY_LIMIT_WIDTH, True) & " | " & _
                      FormatSubjectCell(consecutiveText, CONSECUTIVE_WIDTH, False) & " | " & _
                      FormatSubjectCell(subjects(i).remarkText, REMARK_WIDTH, False)
    Next i
    SubjectForm.Grid.Text = displayText
End Sub

Public Sub RefreshScheduleDisplay()
    Const ROW_HEADER_WIDTH As Integer = 10
    Const DAY_CELL_WIDTH As Integer = 24
    Dim dayIndex As Integer
    Dim lessonIndex As Integer
    Dim headerText As String
    Dim displayText As String
    Dim separatorLine As String

    headerText = FormatSubjectCell("节次", ROW_HEADER_WIDTH, False)
    For dayIndex = 0 To DAYS_PER_WEEK - 1
        headerText = headerText & " | " & FormatSubjectCell(GetScheduleDayHeader(dayIndex), DAY_CELL_WIDTH, False)
    Next dayIndex

    separatorLine = String$(ROW_HEADER_WIDTH + DAYS_PER_WEEK * DAY_CELL_WIDTH + DAYS_PER_WEEK * 3, "-")
    displayText = headerText & vbCrLf & separatorLine
    For lessonIndex = 1 To num_of_classes
        displayText = displayText & vbCrLf & FormatSubjectCell("第" & CStr(lessonIndex) & "节课", ROW_HEADER_WIDTH, False)
        For dayIndex = 0 To DAYS_PER_WEEK - 1
            If IsScheduleSlotEnabled(dayIndex * num_of_classes + lessonIndex - 1) Then
                displayText = displayText & " | " & FormatSubjectCell("-", DAY_CELL_WIDTH, False)
            Else
                displayText = displayText & " | " & FormatSubjectCell(GetScheduleUnavailableCellText(dayIndex, lessonIndex - 1), DAY_CELL_WIDTH, False)
            End If
        Next dayIndex
    Next lessonIndex
    ScheduleForm.Schedule.Text = displayText
End Sub
