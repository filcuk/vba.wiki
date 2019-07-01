
# NOTE: THIS IS PAGE 2 OF IsDate

ALSO NEEDS TO BE EDITED DOWN

_Original source [stackoverflow.com @Nigel Heffernan](https://stackoverflow.com/posts/4338028)_

***

Late to the game here (mwolfe02 answered this a year ago!) but the issue is still real, there are alternative approaches worth investigating, and StackOverflow is the place to find them: so here's my own answer...

I got tripped up by VBA.IsDate() on this very issue a few years ago, and coded up an extended function to cover cases that VBA.IsDate() handles badly. The worst one is that floats and integers return FALSE from IsDate, even though date serials are frequently passed as Doubles (for DateTime) and Long Integers (for dates).

A point to note: your implementation might not require the ability to check array variants. If not, feel free to strip out the code in the indented block that follows <code>Else   ' Comment this out if you don't need to check array variants</code>. However, you should be aware that some third-party systems (including realtime market data clients) return their data in arrays, even single data points.

More information is in the code comments. 

**Here's the Code:**

    Public Function IsDateEx(TestDate As Variant, Optional LimitPastDays As Long = 7305, Optional LimitFutureDays As Long = 7305, Optional FirstColumnOnly As Boolean = False) As Boolean
    'Attribute IsDateEx.VB_Description = "Returns TRUE if TestDate is a date, and is within ± 20 years of the system date.
    'Attribute IsDateEx.VB_ProcData.VB_Invoke_Func = "w\n9"
    Application.Volatile False
    On Error Resume Next
    
    ' Returns TRUE if TestDate is a date, and is within ± 20 years of the system date.
    
    ' This extends VBA.IsDate(), which returns FALSE for floating-point numbers and integers
    ' even though the VBA Serial Date is a Double. IsDateEx() returns TRUE for variants that
    ' can be parsed into string dates, and numeric values with equivalent date serials.  All
    ' values must still be ±20 years from SysDate. Note: locale and language settings affect
    ' the validity of day- and month names; and partial date strings (eg: '01 January') will
    ' be parsed with the missing components filled-in with system defaults.
    
    ' Optional parameters LimitPastDays/LimitFutureDays vary the default ± 20 years boundary
    
    ' Note that an array variant is an acceptable input parameter: IsDateEx will return TRUE
    ' if all the values in the array are valid dates: set  FirstColumnOnly:=TRUE if you only
    ' need to check the leftmost column of a 2-dimensional array.
    
    
    ' *     THIS CODE IS IN THE PUBLIC DOMAIN
    ' *
    ' *     Author: Nigel Heffernan, May 2005
    ' *     http://excellerando.blogspot.com/
    ' *
    ' *
    ' *     *********************************
    
    Dim i As Long
    Dim j As Long
    Dim k As Long
    
    Dim jStart As Long
    Dim jEnd   As Long
    
    Dim dateFirst As Date
    Dim dateLast As Date
    
    Dim varDate As Variant
    
    dateFirst = VBA.Date - LimitPastDays
    dateLast = VBA.Date + LimitFutureDays
    
    IsDateEx = False
     
    If TypeOf TestDate Is Excel.Range Then
        TestDate = TestDate.Value2
    End If
     
    If VarType(TestDate) < vbArray Then
    
        If IsDate(TestDate) Or IsNumeric(TestDate) Then
            If (dateLast > TestDate) And (TestDate > dateFirst) Then
                IsDateEx = True
            End If
        End If
        
    Else   ' Comment this out if you don't need to check array variants
    
        k = ArrayDimensions(TestDate)
        Select Case k
        Case 1
        
            IsDateEx = True
            For i = LBound(TestDate) To UBound(TestDate)
                If IsDate(TestDate(i)) Or IsNumeric(TestDate(i)) Then
                    If Not ((dateLast > CVDate(TestDate(i))) And (CVDate(TestDate(i)) > dateFirst)) Then
                        IsDateEx = False
                        Exit For
                    End If
                Else
                    IsDateEx = False
                    Exit For
                End If
            Next i
            
        Case 2
        
            IsDateEx = True
            jStart = LBound(TestDate, 2)
            
            If FirstColumnOnly Then
                jEnd = LBound(TestDate, 2)
            Else
                jEnd = UBound(TestDate, 2)
            End If
            
            For i = LBound(TestDate, 1) To UBound(TestDate, 1)
                For j = jStart To jEnd
                    If IsDate(TestDate(i, j)) Or IsNumeric(TestDate(i, j)) Then
                        If Not ((dateLast > CVDate(TestDate(i, j))) And (CVDate(TestDate(i, j)) > dateFirst)) Then
                            IsDateEx = False
                            Exit For
                        End If
                    Else
                        IsDateEx = False
                        Exit For
                    End If
                Next j
            Next i
        
        Case Is > 2
            
            ' Warning: For... Each enumerations are SLOW
            For Each varDate In TestDate
            
                If IsDate(varDate) Or IsNumeric(varDate) Then
                    If Not ((dateLast > CVDate(varDate)) And (CVDate(varDate) > dateFirst)) Then
                        IsDateEx = False
                        Exit For
                    End If
                Else
                    IsDateEx = False
                    Exit For
                End If
            
            Next varDate
            
        End Select
        
    End If
    
    End Function

<b>A Tip for people still using Excel 2003:</b>

If you (or your users) are going to call IsDateEx() from a worksheet, put these two lines in, immediately below the function header, *using a text editor in an exported .bas file and reimporting the file, because VB Attributes are useful, but they are not accessible to the code editor in Excel's VBA IDE*:

    Attribute IsDateEx.VB_Description = "Returns TRUE if TestDate is a date, and is within ± 20 years of the system date.\r\nChange the defaulte default ± 20 years boundaries by setting values for LimitPastDays and LimitFutureDays\r\nIf you are checking an array of dates, ALL the values will be tested: set FirstColumnOnly TRUE to check the leftmost column only."

That's all one line: watch out for line-breaks inserted by the browser! ...And this line, which puts isDateEX into the function Wizard in the 'Information' category, alongside ISNUMBER(), ISERR(), ISTEXT() and so on:

    Attribute IsDateEx.VB_ProcData.VB_Invoke_Func = "w\n9"

Use "w\n2" if you prefer to see it under the Date & Time functions: beats hell outta losing it in the morass of 'Used Defined' functions from your own code, and all those third-party add-ins developed by people who don't do *quite* enough to help occasional users.

I have no idea whether this still works in Office 2010.


<b>Also, you might need the source for ArrayDimensions:</b>

This API declaration is required in the module header:

    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
                       (Destination As Any, _
                        Source As Any, _
                        ByVal Length As Long)

…And here's the function itself: 

    Private Function ArrayDimensions(arr As Variant) As Integer
      '-----------------------------------------------------------------
      ' will return:
      ' -1 if not an array
      ' 0  if an un-dimmed array
      ' 1  or more indicating the number of dimensions of a dimmed array
      '-----------------------------------------------------------------
    
    
      ' Retrieved from Chris Rae's VBA Code Archive - http://chrisrae.com/vba
      ' Code written by Chris Rae, 25/5/00
    
      ' Originally published by R. B. Smissaert.
      ' Additional credits to Bob Phillips, Rick Rothstein, and Thomas Eyde on VB2TheMax
    
      Dim ptr As Long
      Dim vType As Integer
    
      Const VT_BYREF = &H4000&
    
      'get the real VarType of the argument
      'this is similar to VarType(), but returns also the VT_BYREF bit
      CopyMemory vType, arr, 2
    
      'exit if not an array
      If (vType And vbArray) = 0 Then
        ArrayDimensions = -1
        Exit Function
      End If
    
      'get the address of the SAFEARRAY descriptor
      'this is stored in the second half of the
      'Variant parameter that has received the array
      CopyMemory ptr, ByVal VarPtr(arr) + 8, 4
    
      'see whether the routine was passed a Variant
      'that contains an array, rather than directly an array
      'in the former case ptr already points to the SA structure.
      'Thanks to Monte Hansen for this fix
    
      If (vType And VT_BYREF) Then
        ' ptr is a pointer to a pointer
        CopyMemory ptr, ByVal ptr, 4
      End If
    
      'get the address of the SAFEARRAY structure
      'this is stored in the descriptor
    
      'get the first word of the SAFEARRAY structure
      'which holds the number of dimensions
      '...but first check that saAddr is non-zero, otherwise
      'this routine bombs when the array is uninitialized
    
      If ptr Then
        CopyMemory ArrayDimensions, ByVal ptr, 2
      End If
    
    End Function

Please keep the acknowledgements in your source code: as you progress in your career as a developer, you will come to appreciate your own contributions being acknowledged.
 
Also: I would advise you to keep that declaration private. If you must make it a public Sub in another module, insert the <code>Option Private Module</code> statement in the module header. You really don't want your users calling any function with CopyMemoryoperations and pointer arithmetic.