EDIT DOWN
https://stackoverflow.com/questions/14731675/is-there-a-way-to-make-udf-that-gives-a-description-like-the-native-excel-functi
@Kendall

http://www.cpearson.com/excel/writingfunctionsinvba.aspx


***

I suggest further investigating the Application.MacroOptions method.  That method allows you to provide not only a description for the function, but also a description for each of the arguments.  For example, if you have a function called "SampleFunction" that takes two arguments, you can run the following and it will set you up nicely for using the fx button with your function.:

    Private Sub RegisterMyFunction()
        Application.MacroOptions _
            Macro:="SampleFunction", _
            Description:="calculates a result based on provided inputs", _
            Category:="My UDF Category", _
            ArgumentDescriptions:=Array( _
                "is the first argument.  tell the user what it does", _
                "is the second argument.  tell the user what it does")
    End Sub





***

UDFs And Calcuations

As a general rule, you should pass into the function all the values it needs to properly calculate the result. That means that your UDF should not make explicit refences to other cells. If you reference other cells directly from within the function, Excel may not recalculate the function when that cell is changed. For example, a poorly written UDF is as follows:

Public Function BadRectangleArea(Height As Double) As Double
    BadRectangleArea = Height * Range("A1").Value
End Function

In this function, the Width is assumed to be in cell A1. The problem here is that Excel doesn't know that this function depends on cell A1 and therefore will not recalculate the formula when A1 is changed. Thus, the cell calling the function call will not contain the correct result when cell A1 is changed. You can force Excel to recalculate a UDF whenever any calculation is made by adding the line

Application.Volatile True

as the first line in the function. For example,

Function BadRectangleArea(Height As Double) As Double
    Application.Volatile True
    BadRectangleArea = Height * Range("A1").Value
End Function

This has the drawback, however, that the function is recalculated even if it doesn't need to be recalculated, which can cause a performance problem. In general, you shouldn't use Application.Volatile but instead design your UDF to accept as inputs everything it needs to properly caclulate the result. 


***
Returning Errors From Functions

You can return an error value from a UDF if an incorrect input parameter is passed in. To do this, the function must return a Variant data type and use the CVErr function to create an error-type Variant result. For example, the function Divide below will return a #DIV/0 error if the divisor is 0.

Function Divide(A As Double, B As Double) As Variant
    If B = 0 Then
        Divide = CVErr(xlErrDiv0)
    Else
        Divide = A / B
    End If
End Function


You can use any of the following error constants with the CVErr function to return an error to Excel:

    xlErrDiv0 for a #DIV/0 error
    xlErrNA for a #N/A error
    xlErrName for a #NAME? error
    xlErrNull for a #NULL error
    xlErrNum for a #NUM error
    xlErrRef for a #REF error
    xlErrValue for a #VALUE error

If any other value is passed to CVErr, Excel will treat it as a #VALUE error. It is generally good practice to validate the input parameters and return an error value with CVErr rather than letting the VBA code error out with #VALUE errors. If a run-time error occurs in your code, or you attempt to change anything in Excel, such other cells, VBA terminates the function and returns a #VALUE error to Excel. 


