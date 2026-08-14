$Console:Only
Option _Explicit
Type SampleValue
    number As Long
End Type
Dim sourceValues(0 To 2) As SampleValue
Dim targetValues(0 To 2) As SampleValue
_ArrayCopy sourceValues() To targetValues()
