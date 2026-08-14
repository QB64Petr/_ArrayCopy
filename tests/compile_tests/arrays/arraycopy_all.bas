$Console:Only
$Unstable:TypeFields
Option _Explicit
Option Base 1

Type CopyLeaf
    numbers(-2 To 4) As Long
    words(-2 To 4) As String
End Type

Type CopyBox
    inlineNums(-4 To 8) As Long
    staticNums(-4 To 8) _Static As Long
    dynamicNums(0 To 0) _Dynamic As Long
    inlineText(-4 To 8) As String
    staticText(-4 To 8) _Static As String
    dynamicText(0 To 0) _Dynamic As String
    inlineGrid(-2 To 3, -1 To 4) As String
    staticGrid(-2 To 3, -1 To 4) _Static As String
    dynamicGrid(0 To 0, 0 To 0) _Dynamic As String
    leaf As CopyLeaf
End Type

Type DynamicLeaf
    values(0 To 0, 0 To 0) _Dynamic As String
End Type

Type DynamicRoot
    leaf As DynamicLeaf
End Type

Dim Shared runtimeCase As Long
Dim Shared trappedNumber As Long

Dim index1 As Long, index2 As Long

' Correctly suffixed numeric arrays exercise the normal QB64PE suffix rules.
Dim byteSrc%%(1 To 3), byteDst%%(1 To 3)
Dim intSrc%(1 To 3), intDst%(1 To 3)
Dim longSrc&(1 To 3), longDst&(1 To 3)
Dim int64Src&&(1 To 3), int64Dst&&(1 To 3)
Dim singleSrc!(1 To 3), singleDst!(1 To 3)
Dim doubleSrc#(1 To 3), doubleDst#(1 To 3)
Dim uLongSrc~&(1 To 3), uLongDst~&(1 To 3)
Dim floatSrc##(1 To 3), floatDst##(1 To 3)

For index1 = 1 To 3
    byteSrc%%(index1) = index1 * 2
    intSrc%(index1) = index1 * 20
    longSrc&(index1) = index1 * 200
    int64Src&&(index1) = index1 * 2000
    singleSrc!(index1) = index1 + .25
    doubleSrc#(index1) = index1 + .125
    uLongSrc~&(index1) = index1 * 300
    floatSrc##(index1) = index1 + .0625
Next index1

_ArrayCopy byteSrc%%() To byteDst%%()
_ArrayCopy intSrc%() To intDst%()
_ArrayCopy longSrc&() To longDst&()
_ArrayCopy int64Src&&() To int64Dst&&()
_ArrayCopy singleSrc!() To singleDst!()
_ArrayCopy doubleSrc#() To doubleDst#()
_ArrayCopy uLongSrc~&() To uLongDst~&()
_ArrayCopy floatSrc##() To floatDst##()

For index1 = 1 To 3
    CheckTrue "suffix _BYTE", byteDst%%(index1) = byteSrc%%(index1)
    CheckTrue "suffix INTEGER", intDst%(index1) = intSrc%(index1)
    CheckTrue "suffix LONG", longDst&(index1) = longSrc&(index1)
    CheckTrue "suffix _INTEGER64", int64Dst&&(index1) = int64Src&&(index1)
    CheckTrue "suffix SINGLE", singleDst!(index1) = singleSrc!(index1)
    CheckTrue "suffix DOUBLE", doubleDst#(index1) = doubleSrc#(index1)
    CheckTrue "suffix _UNSIGNED LONG", uLongDst~&(index1) = uLongSrc~&(index1)
    CheckTrue "suffix _FLOAT", floatDst##(index1) = floatSrc##(index1)
Next index1

' All four one-dimensional forms and both overlap directions.
Dim numSrc&(-3 To 5), numDst&(-5 To 14)
For index1 = LBound(numSrc&) To UBound(numSrc&)
    numSrc&(index1) = 1000 + index1
Next index1
For index1 = LBound(numDst&) To UBound(numDst&)
    numDst&(index1) = -777
Next index1

_ArrayCopy numSrc&() To numDst&()
For index1 = -3 To 5
    CheckTrue "numeric whole-to-whole", numDst&(index1) = numSrc&(index1)
Next index1
CheckTrue "numeric whole untouched", numDst&(-4) = -777 And numDst&(6) = -777

_ArrayCopy numSrc&(-1 To 3) To numDst&(7)
For index1 = 0 To 4
    CheckTrue "numeric range-to-start", numDst&(7 + index1) = numSrc&(-1 + index1)
Next index1

For index1 = LBound(numDst&) To UBound(numDst&)
    numDst&(index1) = -888
Next index1
_ArrayCopy numSrc&() To numDst&(2)
For index1 = 0 To 8
    CheckTrue "numeric whole-to-start", numDst&(2 + index1) = numSrc&(-3 + index1)
Next index1

For index1 = LBound(numDst&) To UBound(numDst&)
    numDst&(index1) = -999
Next index1
_ArrayCopy numSrc&(-1 To 3) To numDst&()
For index1 = -1 To 3
    CheckTrue "numeric range-to-whole", numDst&(index1) = numSrc&(index1)
Next index1
CheckTrue "numeric range untouched", numDst&(-2) = -999 And numDst&(4) = -999

Dim overlapNums&(0 To 9)
For index1 = 0 To 9
    overlapNums&(index1) = index1
Next index1
_ArrayCopy overlapNums&(0 To 6) To overlapNums&(2)
For index1 = 0 To 6
    CheckTrue "numeric overlap forward", overlapNums&(2 + index1) = index1
Next index1
For index1 = 0 To 9
    overlapNums&(index1) = index1
Next index1
_ArrayCopy overlapNums&(2 To 8) To overlapNums&(0)
For index1 = 0 To 6
    CheckTrue "numeric overlap backward", overlapNums&(index1) = index1 + 2
Next index1

' OPTION BASE 1 with implicit lower bounds.
Dim baseSrc&(3), baseDst&(6)
For index1 = 1 To 3
    baseSrc&(index1) = 50 + index1
Next index1
_ArrayCopy baseSrc&() To baseDst&(3)
For index1 = 1 To 3
    CheckTrue "OPTION BASE 1", baseDst&(index1 + 2) = baseSrc&(index1)
Next index1

' Fixed-length strings use the fixed-size copy path.
Dim fixedSrc(-2 To 3) As String * 8
Dim fixedDst(-4 To 8) As String * 8
For index1 = -2 To 3
    fixedSrc(index1) = "F" + LTrim$(Str$(index1))
Next index1
For index1 = -4 To 8
    fixedDst(index1) = "old"
Next index1
_ArrayCopy fixedSrc(-1 To 2) To fixedDst(3)
For index1 = 0 To 3
    CheckTrue "fixed STRING range-to-start", fixedDst(3 + index1) = fixedSrc(-1 + index1)
Next index1
CheckTrue "fixed STRING untouched", fixedDst(2) = "old" + String$(5, 32) And fixedDst(7) = "old" + String$(5, 32) 'TRUE!!! After fixed string init is "empty" place writed as spaces!!!!!!

' Inline, _Static, _Dynamic and nested numeric TYPE members.
Dim boxes(0 To 1) As CopyBox
ReDim boxes(0).dynamicNums(-4 To 8)
ReDim boxes(1).dynamicNums(-4 To 8)
For index1 = -4 To 8
    boxes(0).inlineNums(index1) = 200 + index1
    boxes(0).staticNums(index1) = -1
    boxes(0).dynamicNums(index1) = -2
    boxes(1).dynamicNums(index1) = -3
Next index1
_ArrayCopy boxes(0).inlineNums(-2 To 3) To boxes(0).staticNums(1)
For index1 = 0 To 5
    CheckTrue "inline to _Static numeric", boxes(0).staticNums(1 + index1) = boxes(0).inlineNums(-2 + index1)
Next index1
_ArrayCopy boxes(0).staticNums(1 To 6) To boxes(0).dynamicNums(-1)
For index1 = 0 To 5
    CheckTrue "_Static to _Dynamic numeric", boxes(0).dynamicNums(-1 + index1) = boxes(0).staticNums(1 + index1)
Next index1
_ArrayCopy boxes(0).dynamicNums(-1 To 4) To boxes(1).dynamicNums()
For index1 = -1 To 4
    CheckTrue "_Dynamic numeric range-to-whole", boxes(1).dynamicNums(index1) = boxes(0).dynamicNums(index1)
Next index1

For index1 = -2 To 4
    boxes(0).leaf.numbers(index1) = 700 + index1
Next index1
_ArrayCopy boxes(0).leaf.numbers() To boxes(1).leaf.numbers()
For index1 = -2 To 4
    CheckTrue "nested member numeric", boxes(1).leaf.numbers(index1) = boxes(0).leaf.numbers(index1)
Next index1

' Variable strings: all four forms, mixed slot layouts, binary data and deep copy.
Dim topText(-4 To 8) As String
ReDim boxes(0).dynamicText(-4 To 8)
ReDim boxes(1).dynamicText(-4 To 8)
For index1 = -4 To 8
    boxes(0).dynamicText(index1) = "dyn:" + LTrim$(Str$(index1))
    boxes(0).inlineText(index1) = "inline-old:" + LTrim$(Str$(index1))
    boxes(0).staticText(index1) = "static-old:" + LTrim$(Str$(index1))
    boxes(1).dynamicText(index1) = "target-old:" + LTrim$(Str$(index1))
    topText(index1) = "top-old:" + LTrim$(Str$(index1))
Next index1
boxes(0).dynamicText(-1) = "A" + Chr$(0) + "B"
boxes(0).dynamicText(0) = String$(2048, 77)

_ArrayCopy boxes(0).dynamicText(-1 To 2) To boxes(0).inlineText(1)
CheckText "variable range-to-start binary", boxes(0).inlineText(1), "A" + Chr$(0) + "B"
CheckText "variable range-to-start long", boxes(0).inlineText(2), String$(2048, 77)
CheckText "variable range-to-start tail", boxes(0).inlineText(4), "dyn:2"

_ArrayCopy boxes(0).inlineText() To boxes(0).staticText()
For index1 = -4 To 8
    CheckText "variable whole-to-whole", boxes(0).staticText(index1), boxes(0).inlineText(index1)
Next index1

_ArrayCopy boxes(0).staticText() To boxes(1).dynamicText(-4)
For index1 = -4 To 8
    CheckText "variable whole-to-start", boxes(1).dynamicText(index1), boxes(0).staticText(index1)
Next index1

_ArrayCopy boxes(0).dynamicText(-1 To 2) To topText()
For index1 = -1 To 2
    CheckText "variable range-to-whole", topText(index1), boxes(0).dynamicText(index1)
Next index1
CheckText "variable range-to-whole untouched", topText(-2), "top-old:-2"

boxes(0).dynamicText(-1) = "changed"
boxes(0).dynamicText(0) = "changed"
CheckText "variable deep copy binary", topText(-1), "A" + Chr$(0) + "B"
CheckText "variable deep copy long", topText(0), String$(2048, 77)

Dim overlapText(0 To 9) As String
For index1 = 0 To 9
    overlapText(index1) = "S:" + LTrim$(Str$(index1))
Next index1
overlapText(2) = "B" + Chr$(0) + "IN"
_ArrayCopy overlapText(0 To 6) To overlapText(2)
For index1 = 0 To 6
    If index1 = 2 Then
        CheckText "variable overlap binary", overlapText(2 + index1), "B" + Chr$(0) + "IN"
    Else
        CheckText "variable overlap forward", overlapText(2 + index1), "S:" + LTrim$(Str$(index1))
    End If
Next index1

' Multidimensional numeric whole and rectangular range copies.
Dim gridSrc&(0 To 3, 2 To 5)
Dim gridDst&(-2 To 6, 0 To 8)
Dim gridSame&(0 To 3, 2 To 5)
For index2 = 2 To 5
    For index1 = 0 To 3
        gridSrc&(index1, index2) = index1 + 100 * index2
        gridSame&(index1, index2) = -1
    Next index1
Next index2
For index2 = 0 To 8
    For index1 = -2 To 6
        gridDst&(index1, index2) = -7000
    Next index1
Next index2
_ArrayCopy gridSrc&() To gridSame&()
For index2 = 2 To 5
    For index1 = 0 To 3
        CheckTrue "numeric 2D whole", gridSame&(index1, index2) = gridSrc&(index1, index2)
    Next index1
Next index2
_ArrayCopy gridSrc&(1 To 3, 3 To 4) To gridDst&(2, 5)
For index2 = 0 To 1
    For index1 = 0 To 2
        CheckTrue "numeric 2D range-to-start", gridDst&(2 + index1, 5 + index2) = gridSrc&(1 + index1, 3 + index2)
    Next index1
Next index2
CheckTrue "numeric 2D untouched", gridDst&(1, 5) = -7000 And gridDst&(5, 6) = -7000

' Multidimensional variable strings across all storage representations.
Dim sourceGrid(-2 To 3, -1 To 4) As String
Dim targetGrid(-4 To 7, -3 To 8) As String
Dim exactGrid(-2 To 3, -1 To 4) As String
For index2 = -1 To 4
    For index1 = -2 To 3
        sourceGrid(index1, index2) = "G:" + LTrim$(Str$(index1)) + ":" + LTrim$(Str$(index2))
        exactGrid(index1, index2) = "exact-old"
    Next index1
Next index2
For index2 = -3 To 8
    For index1 = -4 To 7
        targetGrid(index1, index2) = "target-old"
    Next index1
Next index2
sourceGrid(-1, 1) = "X" + Chr$(0) + "Y"
sourceGrid(2, 3) = String$(4096, 90) + Chr$(0)

_ArrayCopy sourceGrid() To exactGrid()
For index2 = -1 To 4
    For index1 = -2 To 3
        CheckText "variable 2D whole", exactGrid(index1, index2), sourceGrid(index1, index2)
    Next index1
Next index2

_ArrayCopy sourceGrid() To targetGrid(0, 2)
For index2 = 0 To 5
    For index1 = 0 To 5
        CheckText "variable 2D whole-to-start", targetGrid(index1, 2 + index2), sourceGrid(-2 + index1, -1 + index2)
    Next index1
Next index2

_ArrayCopy sourceGrid(-1 To 2, 1 To 3) To boxes(0).staticGrid()
For index2 = 1 To 3
    For index1 = -1 To 2
        CheckText "variable 2D range-to-whole", boxes(0).staticGrid(index1, index2), sourceGrid(index1, index2)
    Next index1
Next index2

ReDim boxes(0).dynamicGrid(-4 To 7, -3 To 8)
_ArrayCopy sourceGrid(-1 To 2, 1 To 3) To boxes(0).dynamicGrid(2, 4)
For index2 = 0 To 2
    For index1 = 0 To 3
        CheckText "variable 2D range-to-start", boxes(0).dynamicGrid(2 + index1, 4 + index2), sourceGrid(-1 + index1, 1 + index2)
    Next index1
Next index2

sourceGrid(-1, 1) = "changed"
sourceGrid(2, 3) = "changed"
CheckText "variable 2D binary deep copy", boxes(0).staticGrid(-1, 1), "X" + Chr$(0) + "Y"
CheckText "variable 2D long deep copy", boxes(0).staticGrid(2, 3), String$(4096, 90) + Chr$(0)

' Nested descriptor-backed member in a scalar root and in a parent UDT array.
Dim nestedRoots(0 To 1) As DynamicRoot
ReDim nestedRoots(0).leaf.values(-1 To 2, 1 To 3)
ReDim nestedRoots(1).leaf.values(-2 To 4, 0 To 5)
For index2 = 1 To 3
    For index1 = -1 To 2
        nestedRoots(0).leaf.values(index1, index2) = "N:" + LTrim$(Str$(index1)) + ":" + LTrim$(Str$(index2))
    Next index1
Next index2
nestedRoots(0).leaf.values(0, 2) = "N" + Chr$(0) + "D"
_ArrayCopy nestedRoots(0).leaf.values() To nestedRoots(1).leaf.values(0, 2)
For index2 = 0 To 2
    For index1 = 0 To 3
        CheckText "nested dynamic 2D", nestedRoots(1).leaf.values(index1, 2 + index2), nestedRoots(0).leaf.values(-1 + index1, 1 + index2)
    Next index1
Next index2
nestedRoots(0).leaf.values(0, 2) = "changed"
CheckText "nested dynamic deep copy", nestedRoots(1).leaf.values(1, 3), "N" + Chr$(0) + "D"

' A trapped runtime bounds error must not partially modify the destination.
Dim boundsSrc&(0 To 3), boundsDst&(0 To 5)
For index1 = 0 To 3
    boundsSrc&(index1) = 900 + index1
Next index1
For index1 = 0 To 5
    boundsDst&(index1) = 777
Next index1
runtimeCase = 1
On Error GoTo CopyErrorTrap
_ArrayCopy boundsSrc&(0 To 5) To boundsDst&(1)
FailTest "out-of-range _ArrayCopy did not raise error 9"

AfterBoundsTrap:
On Error GoTo 0
CheckTrue "runtime bounds error number", trappedNumber = 9
For index1 = 0 To 5
    CheckTrue "runtime bounds atomic destination", boundsDst&(index1) = 777
Next index1

Print "PASSED"
System

CopyErrorTrap:
trappedNumber = Err
If runtimeCase = 1 Then Resume AfterBoundsTrap
Print "FAIL: unexpected runtime error"; trappedNumber
System 1

Sub CheckTrue (caseName As String, condition As Long)
    If condition = 0 Then FailTest caseName
End Sub

Sub CheckText (caseName As String, actualText As String, expectedText As String)
    If actualText <> expectedText Then FailTest caseName
End Sub

Sub FailTest (caseName As String)
    Print "FAIL: " + caseName
    System 1
End Sub

