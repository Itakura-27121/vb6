VERSION 5.00
Object = "{B02F3647-766B-11CE-AF28-C3A2FBE76A13}#3.0#0"; "SPR32X30.ocx"
Begin VB.Form frmTimeTbl2 
   Caption         =   "Form1"
   ClientHeight    =   2100
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9615
   LinkTopic       =   "Form1"
   ScaleHeight     =   2100
   ScaleWidth      =   9615
   StartUpPosition =   3  'Windows ‚ÌŠù’è’l
   Begin FPSpread.vaSpread spdTimeTbl 
      Height          =   1590
      Left            =   180
      TabIndex        =   0
      Top             =   240
      Width           =   9435
      _Version        =   196608
      _ExtentX        =   16642
      _ExtentY        =   2805
      _StockProps     =   64
      AutoSize        =   -1  'True
      MaxCols         =   96
      MaxRows         =   5
      SpreadDesigner  =   "frmTimeTbl.frx":0000
      UserResize      =   0
      VisibleCols     =   96
      VisibleRows     =   5
   End
End
Attribute VB_Name = "frmTimeTbl2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'À²ÑÃ°ÌÞÙ•\Ž¦—p(Ã½Ä)
Private Sub Form_Load()
    Call cSpdSet_Mem(agstrTimeTable, spdTimeTbl, True)
End Sub
