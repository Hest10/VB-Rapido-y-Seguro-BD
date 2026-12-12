VERSION 5.00
Begin VB.Form Form3 
   BackColor       =   &H0080FF80&
   Caption         =   "Datos del cliente"
   ClientHeight    =   5205
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8490
   Icon            =   "Form3.frx":0000
   LinkTopic       =   "Form3"
   ScaleHeight     =   5205
   ScaleWidth      =   8490
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   0
      Left            =   2640
      TabIndex        =   23
      Top             =   360
      Width           =   3735
   End
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   6
      Left            =   2640
      TabIndex        =   22
      Top             =   3240
      Width           =   3735
   End
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   5
      Left            =   2640
      TabIndex        =   21
      Top             =   2760
      Width           =   3735
   End
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   4
      Left            =   2640
      TabIndex        =   20
      Top             =   2280
      Width           =   3735
   End
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   3
      Left            =   2640
      TabIndex        =   19
      Top             =   1800
      Width           =   3735
   End
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   2
      Left            =   2640
      TabIndex        =   18
      Top             =   1320
      Width           =   3735
   End
   Begin VB.TextBox Textcliente 
      Height          =   285
      Index           =   1
      Left            =   2640
      TabIndex        =   17
      Top             =   840
      Width           =   3735
   End
   Begin VB.HScrollBar HScroll1 
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   4680
      Width           =   6135
   End
   Begin VB.CommandButton Command9 
      Caption         =   "Volver al menú"
      Height          =   375
      Left            =   6720
      TabIndex        =   8
      Top             =   3720
      Width           =   1455
   End
   Begin VB.CommandButton clienteedicion 
      Caption         =   "Aceptar"
      Height          =   375
      Index           =   3
      Left            =   4920
      TabIndex        =   7
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton clienteedicion 
      Caption         =   "Nuevo"
      Height          =   375
      Index           =   2
      Left            =   3360
      TabIndex        =   6
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton clienteedicion 
      Caption         =   "Modificar"
      Height          =   375
      Index           =   1
      Left            =   1800
      TabIndex        =   5
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton clienteedicion 
      Caption         =   "Borrar"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   4
      Top             =   4200
      Width           =   1455
   End
   Begin VB.CommandButton clientedesplazo 
      Caption         =   "Ultimo"
      Height          =   375
      Index           =   3
      Left            =   4920
      TabIndex        =   3
      Top             =   3720
      Width           =   1455
   End
   Begin VB.CommandButton clientedesplazo 
      Caption         =   "Siguiente"
      Height          =   375
      Index           =   2
      Left            =   3360
      TabIndex        =   2
      Top             =   3720
      Width           =   1455
   End
   Begin VB.CommandButton clientedesplazo 
      Caption         =   "Anterior"
      Height          =   375
      Index           =   1
      Left            =   1800
      TabIndex        =   1
      Top             =   3720
      Width           =   1455
   End
   Begin VB.CommandButton clientedesplazo 
      Caption         =   "Primero"
      Height          =   375
      Index           =   0
      Left            =   240
      TabIndex        =   0
      Top             =   3720
      Width           =   1455
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Formato aceptado: ejemplo: 10:31 / 22:30"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   6600
      TabIndex        =   26
      Top             =   2880
      Width           =   1695
   End
   Begin VB.Line Line1 
      X1              =   6600
      X2              =   8160
      Y1              =   1560
      Y2              =   1560
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Datos del cliente"
      BeginProperty Font 
         Name            =   "Onyx"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   6600
      TabIndex        =   25
      Top             =   360
      Width           =   1575
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Height          =   495
      Left            =   7560
      TabIndex        =   24
      Top             =   2280
      Width           =   735
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label7"
      Height          =   255
      Index           =   6
      Left            =   480
      TabIndex        =   16
      Top             =   3240
      Width           =   1455
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label6"
      Height          =   255
      Index           =   5
      Left            =   480
      TabIndex        =   15
      Top             =   2760
      Width           =   1575
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      Height          =   255
      Index           =   4
      Left            =   480
      TabIndex        =   14
      Top             =   2280
      Width           =   2055
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label4"
      Height          =   255
      Index           =   3
      Left            =   480
      TabIndex        =   13
      Top             =   1800
      Width           =   1815
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label3"
      Height          =   255
      Index           =   2
      Left            =   480
      TabIndex        =   12
      Top             =   1320
      Width           =   1815
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label2"
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   11
      Top             =   840
      Width           =   2055
   End
   Begin VB.Label Labelcliente 
      BackStyle       =   0  'Transparent
      Caption         =   "Label1"
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   10
      Top             =   360
      Width           =   2055
   End
End
Attribute VB_Name = "Form3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim ide As Integer 'integer valores enteros

Private Sub clientedesplazo_Click(Index As Integer) 'matriz de controles
Select Case Index 
Case 0 'boton Primero
clientes.MoveFirst 
Call mostrar 

Case 1 'boton Anterior
clientes.MovePrevious 
If clientes.BOF = True Then 
MsgBox "Llegó al primer registro", vbInformation, "(...)" 
clientes.MoveFirst 
Call mostrar  
Else 
Call mostrar 
End If 

Case 2 
clientes.MoveNext 
If clientes.EOF = True Then 
MsgBox "Llegó al último registro", vbInformation, "(...)" 
clientes.MoveLast 
Call mostrar 
Else
Call mostrar 
End If 

Case 3 
clientes.MoveLast 
Call mostrar 
End Select 
End Sub

Private Sub clienteedicion_Click(Index As Integer) 
On Error GoTo usercancel
Select Case Index 
Case 0 'borrar
    
    If clienteedicion(2).Enabled = False And clienteedicion(1).Enabled = False Then
        MsgBox "Borro el registro nuevo", vbInformation, "(...)"
        clienteedicion(2).Enabled = True 'Reestablesco nuevamente los botones Nuevo y Modificar
        clienteedicion(1).Enabled = True
        ''Luego Habilito los botones del cuadro Desplazamiento
        clientedesplazo(0).Enabled = True
        clientedesplazo(1).Enabled = True
        clientedesplazo(2).Enabled = True
        clientedesplazo(3).Enabled = True
        Call Form_Load
        Exit Sub 
    End If
    
    If MsgBox("¿Está seguro de borrar el registro?", vbYesNo + vbExclamation, "Atención") = vbNo Then
        Cancel = True
    Else
        clientes.Delete 
        clientes.MovePrevious  
        Call mostrar
    End If
    clienteedicion(2).Enabled = True 'Reestablesco nuevamente los botones Nuevo y Modificar
    clienteedicion(1).Enabled = True
    
Case 1 'modificar
    For i = 0 To 4
        If Textcliente(i) = "" Then
            MsgBox "No deve guardar un registro con campos vacios", vbCritical, "Atención"
            Call Form_Load
            Exit Sub
        End If
    Next
    
    clientes.Edit  
    For i = 1 To 6   '7 posiciones, labels y textbox
    clientes.Fields(i) = Textcliente(i)  
    Next   
    clientes.Update 
Case 2 'nuevo
    clientes.MoveLast 
    cant_registros = clientes.RecordCount 

    Textcliente(0).Text = cant_registros + 1 

    clientes.AddNew ' agrega nuevo item

    For i = 1 To 6 ' las 7 posiciopnes
    Textcliente(i) = "" ' cajas de texto se vacian
    Next 'cierre del for_=
    clienteedicion(3).Enabled = True
    clienteedicion(0).Enabled = True
    clienteedicion(1).Enabled = False
    clienteedicion(2).Enabled = False
    
    clientedesplazo(0).Enabled = False
    clientedesplazo(1).Enabled = False
    clientedesplazo(2).Enabled = False
    clientedesplazo(3).Enabled = False
Case 3 'boton= aceptar
    For i = 0 To 6
        If Textcliente(i) = "" Then
            MsgBox "No deve guardar un registro con campos vacios", vbCritical, "Atención"
            clienteedicion(2).Enabled = True
            clienteedicion(1).Enabled = True
            'Luego Habilito los botones del cuadro Desplazamiento
            clientedesplazo(0).Enabled = True
            clientedesplazo(1).Enabled = True
            clientedesplazo(2).Enabled = True
            clientedesplazo(3).Enabled = True
            Call Form_Load
            Exit Sub
        End If
    Next
    
    For i = 1 To 6 'i significa variable no definida. del 1 al 6 significa las pocisiones  de los datos en los labels y text del form 3
    clientes.Fields(i) = Textcliente(i) 
    Next 
    clientes.Update 
    clientes.MoveLast 
    clienteedicion(3).Enabled = False
    clienteedicion(0).Enabled = True
    clienteedicion(1).Enabled = True
    clienteedicion(2).Enabled = True
        
    clientedesplazo(0).Enabled = True
    clientedesplazo(1).Enabled = True
    clientedesplazo(2).Enabled = True
    clientedesplazo(3).Enabled = True
    Call cargar
    Call mostrar 
End Select 

usercancel:
    If Err.Number = 3421 Then
    MsgBox "Deve ingresar los datos en el formato que corresponde   ", vbOKOnly + vbCritical, "Acción no permitida"
    Call Form_Load
    End If

End Sub 'fin del procedimiento



Private Sub Command9_Click()
Form2.Show 'se muestra el form2
Unload Form3 ' para que no se ejecute el form3, elimine de la memoria
End Sub

Private Sub Form_Load()
Call cargar 
Call mostrar 

    clienteedicion(3).Enabled = False
    clienteedicion(0).Enabled = True
    clienteedicion(1).Enabled = True
    clienteedicion(2).Enabled = True
        
    clientedesplazo(0).Enabled = True
    clientedesplazo(1).Enabled = True
    clientedesplazo(2).Enabled = True
    clientedesplazo(3).Enabled = True
End Sub

Public Sub mostrar() 
For x = 0 To 6   
Labelcliente(x).Caption = clientes.Fields(x).Name 
Textcliente(x).Text = clientes.Fields(x) 
Next 

End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
Form2.Show
End Sub
