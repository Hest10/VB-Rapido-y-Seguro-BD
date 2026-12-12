Attribute VB_Name = "Module1"
Public basedato As DAO.Database 'variable trae base de dato/ modulo porque funciona en todos los formularios, por eso Public
Public clientes As DAO.Recordset
Public datoconductor As DAO.Recordset
Public Sub cargar() 'procedimiento "cargar" carga los datos de las base de datos y sus tablas
Set basedato = OpenDatabase(App.Path & "\Base de datos1.mdb") 
Set clientes = basedato.OpenRecordset("Datos del cliente", dbOpenDynaset) 
Set datoconductor = basedato.OpenRecordset("Datos del Conductor", dbOpenDynaset) 
End Sub

Public Sub mostrar() 
For i = 0 To 4 'son las 5 posciciones/campos de la tabla"Datos del conductor"
Form4.Textconductor(i) = datoconductor(i) 'todo lo que se le ingrese a esos campos en esas posiciones sera igual a los datos de la tabla
Next 

End Sub
