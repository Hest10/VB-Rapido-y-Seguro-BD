VERSION 5.00
Begin VB.Form Form4 
   BackColor       =   &H80000002&
   Caption         =   "Datos del conductor"
   ClientHeight    =   4470
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7815
   Icon            =   "Form4.frx":0000
   LinkTopic       =   "Form4"
   ScaleHeight     =   4470
   ScaleWidth      =   7815
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Textconductor 
      Height          =   285
      Index           =   0
      Left            =   2280
      TabIndex        =   19
      Top             =   360
      Width           =   3615
   End
   Begin VB.TextBox Textconductor 
      Height          =   285
      Index           =   4
      Left            =   2280
      TabIndex        =   18
      Top             =   2280
      Width           =   3615
   End
   Begin VB.TextBox Textconductor 
      Height          =   285
      Index           =   3
      Left            =   2280
      TabIndex        =   17
      Top             =   1800
      Width           =   3615
   End
   Begin VB.TextBox Textconductor 
      Height          =   285
      Index           =   2
      Left            =   2280
      TabIndex        =   16
      Top             =   1320
      Width           =   3615
   End
   Begin VB.TextBox Textconductor 
      Height          =   285
      Index           =   1
      Left            =   2280
      TabIndex        =   15
      Top             =   840
      Width           =   3615
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   3960
      Width           =   5655
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Volver al menú"
      Height          =   375
      Left            =   6240
      TabIndex        =   8
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton conductoredicion 
      Caption         =   "Aceptar"
      Height          =   375
      Index           =   3
      Left            =   4560
      TabIndex        =   7
      Top             =   3360
      Width           =   1335
   End
   Begin VB.CommandButton conductoredicion 
      Caption         =   "Nuevo"
      Height          =   375
      Index           =   2
      Left            =   3120
      TabIndex        =   6
      Top             =   3360
      Width           =   1335
   End
   Begin VB.CommandButton conductoredicion 
      Caption         =   "Modificar"
      Height          =   375
      Index           =   1
      Left            =   1680
      TabIndex        =   5
      Top             =   3360
      Width           =   1335
   End
   Begin VB.CommandButton conductoredicion 
      Caption         =   "Borrar"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   3360
      Width           =   1335
   End
   Begin VB.CommandButton conductordesplazo 
      Caption         =   "Ultimo"
      Height          =   375
      Index           =   3
      Left            =   4560
      TabIndex        =   3
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton conductordesplazo 
      Caption         =   "Siguiente"
      Height          =   375
      Index           =   2
      Left            =   3120
      TabIndex        =   2
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton conductordesplazo 
      Caption         =   "Anterior"
      Height          =   375
      Index           =   1
      Left            =   1680
      TabIndex        =   1
      Top             =   2880
      Width           =   1335
   End
   Begin VB.CommandButton conductordesplazo 
      Caption         =   "Primero"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   2880
      Width           =   1335
   End
   Begin VB.Line Line1 
      BorderColor     =   &H00FFFFFF&
      X1              =   6240
      X2              =   7560
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Datos del conductor"
      BeginProperty Font 
         Name            =   "Onyx"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   975
      Left            =   6240
      TabIndex        =   20
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Labelconductor 
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   4
      Left            =   360
      TabIndex        =   14
      Top             =   2280
      Width           =   1815
   End
   Begin VB.Label Labelconductor 
      BackStyle       =   0  'Transparent
      Caption         =   "Label4"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   3
      Left            =   360
      TabIndex        =   13
      Top             =   1800
      Width           =   2055
   End
   Begin VB.Label Labelconductor 
      BackStyle       =   0  'Transparent
      Caption         =   "Label3"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   2
      Left            =   360
      TabIndex        =   12
      Top             =   1320
      Width           =   1935
   End
   Begin VB.Label Labelconductor 
      BackStyle       =   0  'Transparent
      Caption         =   "Label2"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   1
      Left            =   360
      TabIndex        =   11
      Top             =   840
      Width           =   1815
   End
   Begin VB.Label Labelconductor 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   0
      Left            =   360
      TabIndex        =   10
      Top             =   360
      Width           =   1815
   End
End
Attribute VB_Name = "Form4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command9_Click()
Form2.Show 
Unload Form4 ' para que no se ejecute el form3, elimine de la memoria
End Sub

Private Sub Form_Load()
Call cargar 'carga la base de datos y sus tablas
For x = 0 To 4   'los labels y los text en este caso los hice manualmente
Labelconductor(x).Caption = datoconductor.Fields(x).Name 
Textconductor(x).Text = datoconductor.Fields(x) 
Next 
    conductoredicion(3).Enabled = False
    conductoredicion(0).Enabled = True
    conductoredicion(1).Enabled = True
    conductoredicion(2).Enabled = True
    
    conductordesplazo(0).Enabled = True
    conductordesplazo(1).Enabled = True
    conductordesplazo(2).Enabled = True
    conductordesplazo(3).Enabled = True
End Sub
Private Sub conductordesplazo_Click(Index As Integer)
Select Case Index 'seleccion por su indice ejemplo text1(0) text1(1) con el mismo nombre en el codigo
Case 0 'boton  primero
datoconductor.MoveFirst 
Call mostrar

Case 1 'boton anterior
datoconductor.MovePrevious 
If datoconductor.BOF = True Then 'if BOF=true significa=Si se llega al LIMITE DE LOS REGISTROS al apretar seguidas veces "boton anterior" entonces
MsgBox "Llegó al primer registro", vbInformation, "(...)" 
datoconductor.MoveFirst 
Call mostrar
Else 'tambien
Call mostrar
End If 'cierre del if en el caso1

Case 2 'boton siguiente
datoconductor.MoveNext 
If datoconductor.EOF = True Then 'if EOF=true significa=Si se llega al LIMITE DE LOS REGISTROS al apretar seguidas veces "boton siguiente" entonces
MsgBox "Llegó al último registro", vbInformation, "(...)"  
datoconductor.MoveLast 'ultimo registre
Call mostrar 
Else 'tambien
Call mostrar 
End If 

Case 3 'boton ultimo
datoconductor.MoveLast 'se mueve al ultimo registro de la tabla "Datos del Conductor"
Call mostrar 
End Select 
End Sub

Private Sub conductoredicion_Click(Index As Integer)
On Error GoTo usercancel
Select Case Index 
Case 0 'boton borrar

    
    If conductoredicion(2).Enabled = False And conductoredicion(1).Enabled = False Then
        MsgBox "Borro el registro nuevo", vbInformation, "(...)"
        conductoredicion(2).Enabled = True 'Reestablesco nuevamente los botones Nuevo y Modificar
        conductoredicion(1).Enabled = True
        ''Luego Habilito los botones del cuadro Desplazamiento
        conductordesplazo(0).Enabled = True
        conductordesplazo(1).Enabled = True
        conductordesplazo(2).Enabled = True
        conductordesplazo(3).Enabled = True
        Call Form_Load
        Exit Sub 
    End If
    
     If MsgBox("¿Está seguro de borrar el registro?", vbYesNo + vbExclamation, "Atención") = vbNo Then
        Cancel = True
    Else
        datoconductor.Delete 
        datoconductor.MovePrevious  
        Call mostrar
    End If
    conductoredicion(2).Enabled = True 'Reestablesco nuevamente los botones Nuevo y Modificar
    conductoredicion(1).Enabled = True
    
Case 1 'modificar
    For i = 0 To 4
        If Textconductor(i) = "" Then
            MsgBox "No deve guardar un registro con campos vacios", vbCritical, "Atención"
            Call Form_Load
            Exit Sub
        End If
    Next
    
    datoconductor.Edit  
    For i = 1 To 4   '7 posiciones, labels y textbox
    datoconductor.Fields(i) = Textconductor(i)  'clientes= variable que guarda los datos de la tabla "datos de cliente"
    Next   
    datoconductor.Update
Case 2 'nuevo
    datoconductor.MoveLast 
    cant_registros = datoconductor.RecordCount

    Textconductor(0).Text = cant_registros + 1

    datoconductor.AddNew

    For i = 1 To 4 ' las 7 posiciopnes
    Textconductor(i) = "" ' cajas de texto se vacian
    Next
    conductoredicion(3).Enabled = True
    conductoredicion(0).Enabled = True
    conductoredicion(1).Enabled = False
    conductoredicion(2).Enabled = False
    
    conductordesplazo(0).Enabled = False
    conductordesplazo(1).Enabled = False
    conductordesplazo(2).Enabled = False
    conductordesplazo(3).Enabled = False
Case 3 'boton aceptar
    For i = 0 To 4
        If Textconductor(i) = "" Then
            MsgBox "No deve guardar un registro con campos vacios", vbCritical, "Atención"
            conductoredicion(2).Enabled = True
            conductoredicion(1).Enabled = True
            'Luego Habilito los botones del cuadro Desplazamiento
            conductordesplazo(0).Enabled = True
            conductordesplazo(1).Enabled = True
            conductordesplazo(2).Enabled = True
            conductordesplazo(3).Enabled = True
            Call Form_Load
            Exit Sub
        End If
    Next
    
    For i = 1 To 4 
    datoconductor.Fields(i) = Textconductor(i) 
    Next 'cierre del for
    datoconductor.Update 
    datoconductor.MoveLast
    conductoredicion(3).Enabled = False
    conductoredicion(0).Enabled = True
    conductoredicion(1).Enabled = True
    conductoredicion(2).Enabled = True
        
    conductordesplazo(0).Enabled = True
    conductordesplazo(1).Enabled = True
    conductordesplazo(2).Enabled = True
    conductordesplazo(3).Enabled = True
    Call cargar
    Call mostrar
End Select 

usercancel:
    If Err.Number = 3421 Then
    MsgBox "Deve ingresar los datos en el formato que corresponde   ", vbOKOnly + vbCritical, "Acción no permitida"
    Call Form_Load
    End If

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Form2.Show
End Sub
