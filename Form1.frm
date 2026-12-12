VERSION 5.00
Begin VB.Form Form1 
   BackColor       =   &H00C0E0FF&
   Caption         =   "REMISERIA"
   ClientHeight    =   4725
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8790
   Icon            =   "Form1.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   4725
   ScaleWidth      =   8790
   StartUpPosition =   1  'CenterOwner
   Begin VB.Timer Timer1 
      Interval        =   1
      Left            =   360
      Top             =   1680
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Av. Fulano Espósito XXX, Partído X, Buenos Aires"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   11.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000013&
      Height          =   375
      Left            =   3600
      TabIndex        =   2
      Top             =   4080
      Width           =   4935
   End
   Begin VB.Line Line2 
      X1              =   840
      X2              =   9000
      Y1              =   3960
      Y2              =   3960
   End
   Begin VB.Shape Shape1 
      Height          =   495
      Left            =   1560
      Top             =   960
      Width           =   2535
   End
   Begin VB.Line Line1 
      X1              =   0
      X2              =   8040
      Y1              =   960
      Y2              =   960
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "4235- 1212/1124 "
      BeginProperty Font 
         Name            =   "Times New Roman"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1440
      TabIndex        =   1
      Top             =   960
      Width           =   2775
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BackStyle       =   0  'Transparent
      Caption         =   "Remisería: Rapido y Seguro"
      BeginProperty Font 
         Name            =   "Kristen ITC"
         Size            =   20.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   855
      Left            =   1320
      TabIndex        =   0
      Top             =   360
      Width           =   6255
   End
   Begin VB.Image Image1 
      Height          =   4860
      Left            =   0
      Picture         =   "Form1.frx":058A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9000
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub Timer1_Timer() 'Timer sirve para ejecutalr algunas cosas en un determinado tiempo
Timer1.Interval = Timer1.Interval + 1 ' El timer va contando los segundos y despues (ver abajo)
If Timer1.Interval = 50 Then ' si el Timer1 alcanza un intervalo de 50 segundos entonces(ver abajo)/  si pongo interval 0,  en propiedad del TIMER, es como que estuviera desactivado hay que poner 1
Form2.Show 'se muestra el form 2
End If   'cierre del if
End Sub      'cierre del procedimiento

