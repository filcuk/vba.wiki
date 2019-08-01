# Check if array is initialised
_This takes advantage of a bug in VB6_

`Dim someArray() As Integer`  

`If ((Not someArray) = -1) Then`  
  `Debug.Print "this array is NOT initialized"`  
`End If`  