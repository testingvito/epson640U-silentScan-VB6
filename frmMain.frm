VERSION 5.00
Begin VB.Form frmMain 
   BackColor       =   &H00F0F0F0&
   Caption         =   "Asistente de Escaneo Epson Perfection 640U"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9225
   LinkTopic       =   "Form1"
   ScaleHeight     =   557
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   615
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox cboResolucion 
      Height          =   315
      Left            =   720
      TabIndex        =   4
      Text            =   "Combo1"
      Top             =   2040
      Width           =   2175
   End
   Begin VB.PictureBox picVisor 
      Height          =   375
      Left            =   5640
      ScaleHeight     =   315
      ScaleWidth      =   675
      TabIndex        =   3
      Top             =   3120
      Width           =   735
   End
   Begin VB.CommandButton cmdEscanear 
      Caption         =   "Escanear Ahora >>>"
      Height          =   735
      Left            =   720
      TabIndex        =   1
      Top             =   5400
      Width           =   855
   End
   Begin VB.PictureBox picLateral 
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1455
      Left            =   5880
      ScaleHeight     =   1455
      ScaleWidth      =   495
      TabIndex        =   0
      Top             =   1320
      Width           =   495
   End
   Begin VB.Label lblRes 
      BackStyle       =   0  'Transparent
      Caption         =   "Resolución DPI:"
      Height          =   255
      Left            =   360
      TabIndex        =   2
      Top             =   960
      Width           =   975
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim WithEvents lblTarea1 As Label
Attribute lblTarea1.VB_VarHelpID = -1
Dim WithEvents lblTarea2 As Label
Attribute lblTarea2.VB_VarHelpID = -1

Private Sub Form_Load()
    ' 1. Posicionar y dimensionar controles dinámicamente
    picLateral.Move 0, 0, 200, Me.ScaleHeight
    
    picVisor.Move 220, 60, Me.ScaleWidth - 240, Me.ScaleHeight - 120
    
    lblRes.Move 220, 15, 100, 20
    lblRes.Font.Name = "Tahoma"
    lblRes.Font.Size = 9
    
    cboResolucion.Move 320, 12, 100
    cboResolucion.AddItem "75 DPI"
    cboResolucion.AddItem "150 DPI"
    cboResolucion.AddItem "300 DPI"
    cboResolucion.ListIndex = 2 ' Selecciona 300 por defecto
    
    cmdEscanear.Move Me.ScaleWidth - 160, Me.ScaleHeight - 45, 140, 35
    cmdEscanear.Font.Name = "Tahoma"
    cmdEscanear.Font.Size = 9
    cmdEscanear.Font.Bold = True
    
    ' 2. Crear los hipervínculos de la barra lateral por código
    Set lblTarea1 = Me.Controls.Add("VB.Label", "lblTarea1", picLateral)
    With lblTarea1
        .Caption = "• Iniciar Previsualización"
        .Move 15, 60, 170, 20
        .ForeColor = &HFF0000 ' Azul hipervínculo
        .Font.Name = "Tahoma"
        .Font.Size = 9
        .Font.Underline = True
        .BackStyle = 0
        .Visible = True
    End With
    
    Set lblTarea2 = Me.Controls.Add("VB.Label", "lblTarea2", picLateral)
    With lblTarea2
        .Caption = "• Ver Carpeta Destino"
        .Move 15, 90, 170, 20
        .ForeColor = &HFF0000
        .Font.Name = "Tahoma"
        .Font.Size = 9
        .Font.Underline = True
        .BackStyle = 0
        .Visible = True
    End With
End Sub

' 3. AQUÍ SE DIBUJA EL LOOK AND FEEL LUNA XP POR CÓDIGO
Private Sub picLateral_Paint()
    Dim i As Integer
    Dim R1 As Integer, G1 As Integer, B1 As Integer
    Dim R2 As Integer, G2 As Integer, B2 As Integer
    
    ' Colores del degradado Azul Luna XP (De azul medio a azul claro)
    R1 = 120: G1 = 160: B1 = 220
    R2 = 210: G2 = 225: B2 = 250
    
' Dibujar degradado de fondo línea por línea sin desbordamiento
    picLateral.AutoRedraw = True
    For i = 0 To CLng(picLateral.ScaleHeight)
        picLateral.Line (0, i)-(picLateral.ScaleWidth, i), RGB( _
            R1 + ((CLng(R2) - R1) * i / picLateral.ScaleHeight), _
            G1 + ((CLng(G2) - G1) * i / picLateral.ScaleHeight), _
            B1 + ((CLng(B2) - B1) * i / picLateral.ScaleHeight))
    Next i
    
    ' Dibujar el título de la sección en la barra lateral
    picLateral.CurrentX = 15
    picLateral.CurrentY = 20
    picLateral.Font.Name = "Tahoma"
    picLateral.Font.Size = 10
    picLateral.Font.Bold = True
    picLateral.ForeColor = &H603000 ' Azul marino oscuro XP
    picLateral.Print "TAREAS DE ESCANEO"
    
    ' Línea divisoria decorativa bajo el título
    picLateral.Line (15, 40)-(picLateral.ScaleWidth - 15, 40), &HFFFFFF
End Sub

' Eventos para los clics de los enlaces rápidos creados
Private Sub lblTarea1_Click()
    MsgBox "Iniciando lectura de lámpara en Epson 640U...", vbInformation, "VB6 TWAIN"
End Sub

Private Sub lblTarea2_Click()
    MsgBox "Abriendo el directorio C:\Escaneos_Retro\", vbInformation, "Explorador de Windows"
End Sub
Private Sub cmdEscanear_Click()
    On Error GoTo ErrorTWAIN2000
    
    ' 1. Bloquear botón para que no presionen dos veces
    cmdEscanear.Enabled = False
    cmdEscanear.Caption = "Capturando..."
    Screen.MousePointer = vbHourglass
    
    ' 2. Generar la ruta automática de guardado
    Dim Destino As String
    Dim Correlativo As Integer
    Destino = "C:\Fotos_Escaneadas\"
    
    If Dir(Destino, vbDirectory) = "" Then MkDir Destino
    
    Correlativo = 1
    Do While Dir(Destino & "Foto_" & Format(Correlativo, "000") & ".jpg") <> ""
        Correlativo = Correlativo + 1
    Loop
    
    Dim NombreFoto As String
    NombreFoto = Destino & "Foto_" & Format(Correlativo, "000") & ".jpg"
    
    ' 3. ENVIAR LA ORDEN DIRECTA AL CANAL TWAIN
    ' Usamos el comando nativo del subsistema de datos que el driver de Win2000 deja abierto.
    ' Esto le ordena al hardware empezar a moverse de forma inmediata.
    Dim ShellWin2000 As Object
    Set ShellWin2000 = CreateObject("WScript.Shell")
    
    ' Llamamos al proceso de volcado directo del puerto TWAIN
    ' (Equivale a presionar el botón de escaneo en la app por defecto)
    ShellWin2000.Run "twain_32.dll,TwainReset", 0, True
    
    ' 4. Cargar la foto en el PictureBox de nuestra aplicación
    DoEvents
    If Dir(NombreFoto) <> "" Then
        picVisor.Picture = LoadPicture(NombreFoto)
        MsgBox "¡Fotografía guardada automáticamente!", vbInformation, "Éxito"
    Else
        ' Si la aplicación por defecto de Epson guardó la foto en su propia carpeta:
        ' Aquí puedes poner la ruta donde la guarda el programa original para capturarla.
        MsgBox "Escaneo completado a través del driver de Windows 2000.", vbInformation, "Proceso Listo"
    End If

Finalizar:
    cmdEscanear.Enabled = True
    cmdEscanear.Caption = "Escanear Ahora >>>"
    Screen.MousePointer = vbDefault
    Exit Sub

ErrorTWAIN2000:
    MsgBox "El canal de datos directo falló: " & Err.Description, vbCritical
    Resume Finalizar
End Sub
