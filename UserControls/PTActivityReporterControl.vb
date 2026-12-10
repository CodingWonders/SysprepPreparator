Imports SysprepPreparator.Helpers.PreparationTasks

Public Class PTActivityReporterControl

    Private _taskStatusPicture As Image
    Private _taskName As String

    ''' <summary>
    ''' Whether this Preparation Task is currently running
    ''' </summary>
    Private _isActive As Boolean = False

    ''' <summary>
    ''' The overall percentage of the running Preparation Task, or -1 if none was reported
    ''' </summary>
    Private _progress As Integer = -1

    ''' <summary>
    ''' The number of trailing dots currently displayed (Windows Setup style)
    ''' </summary>
    Private _dotCount As Integer = 0

    Private Const MaxDots As Integer = 3

    ''' <summary>
    ''' Animation timer for the trailing dots
    ''' </summary>
    Private WithEvents tmrDots As New Timer() With {.Interval = 1000}

    Public Property TaskName As String
        Get
            Return _taskName
        End Get
        Set(value As String)
            _taskName = value
            UpdateTaskText()
        End Set
    End Property

    Public WriteOnly Property TaskStatus As PreparationTask.PreparationTaskStatus
        Set(value As PreparationTask.PreparationTaskStatus)
            If InvokeRequired Then
                BeginInvoke(Sub() TaskStatus = value)
                Exit Property
            End If
            Select Case value
                Case PreparationTask.PreparationTaskStatus.Succeeded : pbTaskStatus.Image = GetGlyphResource("succeeded")
                Case PreparationTask.PreparationTaskStatus.Failed : pbTaskStatus.Image = GetGlyphResource("failed")
                Case PreparationTask.PreparationTaskStatus.Skipped : pbTaskStatus.Image = GetGlyphResource("skipped")
            End Select
        End Set
    End Property

    Public Sub SetColors()
        BackColor = CurrentTheme.SectionBackgroundColor
        ForeColor = CurrentTheme.ForegroundColor
    End Sub

    Public Sub SetActive()
        If InvokeRequired Then
            BeginInvoke(New MethodInvoker(AddressOf SetActive))
            Exit Sub
        End If
        lblTaskName.Font = New Font("Segoe UI", 9, FontStyle.Bold)
        lblTaskName.ForeColor = CurrentTheme.ForegroundColor
        _isActive = True
        _progress = -1
        _dotCount = 1
        UpdateTaskText()
        tmrDots.Start()
    End Sub

    Public Sub SetInactive()
        If InvokeRequired Then
            BeginInvoke(New MethodInvoker(AddressOf SetInactive))
            Exit Sub
        End If
        _isActive = False
        _progress = -1
        tmrDots.Stop()
        lblTaskName.Font = New Font("Segoe UI", 9)
        lblTaskName.ForeColor = CurrentTheme.DisabledForegroundColor
        UpdateTaskText()
    End Sub

    ''' <summary>
    ''' Shows the overall percentage of the running Preparation Task
    ''' </summary>
    ''' <param name="Percentage">The overall percentage (0-100)</param>
    Public Sub SetProgress(Percentage As Double)
        If InvokeRequired Then
            BeginInvoke(Sub() SetProgress(Percentage))
            Exit Sub
        End If
        If Not _isActive Then Exit Sub
        _progress = CInt(Math.Floor(Math.Max(0, Math.Min(100, Percentage))))
        UpdateTaskText()
    End Sub

    ''' <summary>
    ''' Builds the label text: "Task name (42%) ..." while active, "Task name" otherwise
    ''' </summary>
    Private Sub UpdateTaskText()
        Dim text As String = If(String.IsNullOrEmpty(_taskName), "Task Name", _taskName)
        If _isActive Then
            If _progress > -1 Then text &= String.Format(" ({0}%)", _progress)
            text &= " " & New String("."c, _dotCount)
        End If
        lblTaskName.Text = text
    End Sub

    Private Sub tmrDots_Tick(sender As Object, e As EventArgs) Handles tmrDots.Tick
        _dotCount = If(_dotCount >= MaxDots, 0, _dotCount + 1)
        UpdateTaskText()
    End Sub

    Private Sub PTActivityReporterControl_HandleDestroyed(sender As Object, e As EventArgs) Handles Me.HandleDestroyed
        tmrDots.Stop()
    End Sub

End Class
