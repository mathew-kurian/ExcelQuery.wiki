Query
-----  

```vba
FilvbaeSystem(Optional pRootBook) As QueryFS  
Workbook(Optional pBook) As QueryBook  
Log(ParamArray pArgs() As Variant)  
LogF(pFormat As String, ParamArray pArgs() As Variant)  
Color() As QueryColor  
Interact() As QueryInteract  
ErrTrace() As QueryError  
Utils() As QueryUtils  
```

QueryBook  
---------  

```vba  
VBAOBject() As Workbook  
Name() As String  
Create(pName As String, Optional pReuseOldSheets As Boolean = True) As QuerySheet  
ContainsWorksheet(pName As String) As Boolean  
Finish(Optional pSave As Boolean = False) As QueryBook  
Worksheets() As QuerySheets  
Worksheet(pName As String) As QuerySheet  
```

QuerySheets  
-----------  

```vba  
ForEachName(pObj, pMethod As String, pExpect, Optional pText, Optional pIgnoreCase As Boolean = False) As QuerySheets  
SelectEndsWith(pText, Optional pIgnoreCase As Boolean = False) As QuerySheets  
SelectStartsWith(pText, Optional pIgnoreCase As Boolean = False) As QuerySheets  
SelectContains(pText, Optional pIgnoreCase As Boolean = False) As QuerySheets  
SelectContainsExactly(pText, Optional pIgnoreCase As Boolean = False) As QuerySheet  
SelectContainsNotExactly(pText, Optional pIgnoreCase As Boolean = False) As QuerySheets  
Eq(pIndex As Integer) As QuerySheet  
EqAll() As Collection  
```

QuerySheet  
----------  

```vba  
Rename(pName As String) As QuerySheet  
Name() As String  
VBAOBject() As Worksheet  
CopyTo(pSheet As QuerySheet) As QuerySheet  
PasteFrom(pSheet As QuerySheet) As QuerySheet  
Delete()  
Cells(Optional pRange As String = "*") As QueryRange  
Cell(Optional pCell As String = "A1") As QueryCell  
  
QueryFS  
-------  
File(pPath As String) As QueryFile  
FilesIn(Optional pFolder As String = "", Optional pExtension As String) As Collection  
```

QueryInteract  
-------------  

```vba  
Inform(Optional pMessage = "Did you forget to enter a message?", Optional pTitle = "ExcelQuery") As QueryInteract  
AskYesNo(Optional pMessage = "Did you forget to enter a message?", Optional pTitle = "ExcelQuery") As QueryInteract  
AskForInput(Optional pMessage = "Did you forget to enter a message?", Optional pTitle = "ExcelQuery", Optional pDefault = "") As QueryInteract  
Wait(Optional pDelay As Long = 50) As QueryInteract  
AllowUserInput(Optional pMessage = "Did you forget to enter a message?", Optional pTitle = "ExcelQuery", Optional pWait As Boolean = True) As QueryInteract  
Yes() As Boolean  
No() As Boolean  
Valid() As Boolean  
Value() As String  
```

QueryUtils  
----------  

```vba  
StringContains(pText, pSubText, Optional pIgnoreCase As Boolean = False) As Boolean  
StringIsLike(pText, pPattern, Optional pIgnoreCase As Boolean = False) As Boolean  
StringInsertAfter(pText, pSubText, pIndex As Long, Optional pIgnoreCase As Boolean = False) As String  
StringSplit(pText, pSeperator) As String()  
StringSplitAndGet(pText, pSeperator, pIndex As Integer) As String  
StringInsertBefore(pText, pSubText, pIndex As Long, Optional pIgnoreCase As Boolean = False) As String  
StringAppend(pText, pSubText) As String  
StringReplaceAll(pText, pSubText, pNewText) As String  
StringReplace(pText, pSubText, pNewText) As String  
StringInsertEvery(pText, pSubText, pWidth As Long) As String  
StringPrepend(pText, pSubText) As String  
StringIndexOf(pText, pSubText, Optional pIgnoreCase As Boolean = False) As Long  
StringIndexOfRev(pText, pSubText, Optional pIgnoreCase As Boolean = False) As Long  
StringLeft(pText, pLength As Long) As String  
StringRight(pText, pLength As Long) As String  
StringSplice(pText, pStartIndex As Long, pLength As Long) As String  
StringContainsExactly(pText, pSubText, Optional pIgnoreCase As Boolean = False) As Boolean  
StringIsEmpty(pText, Optional RES, Optional res2) As Boolean  
StringTrimmedIsEmpty(pText, Optional RES, Optional res2) As Boolean  
StringLength(pText) As Integer  
StringFormat(pFormat, ParamArray pArgs() As Variant) As String  
CollectionContains(pList As Collection, pVal As Variant) As Boolean  
CollectionReverse(pList As Collection) As Collection  
CollectionIndexOf(pList As Collection, pVal As Variant) As Integer  
MathMin(pVal1 As Double, pVal2 As Double) As Double  
NormalizePath(pPath As String, pRoot As String) As String  
```

QueryRange  
----------  

```vba  
VBAOBject() As range  
Sum() As Variant  
Merge() As QueryCell  
VBAObjectToCollection(pRange) As Collection  
ForEachValue(pObj, pMethod As String, pExpect, Optional pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
ForEachText(pObj, pMethod As String, pExpect, Optional pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
ForEachProperty(pMethod As String, pExpect, pRes) As QueryRange  
SelectContains(pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
Reverse() As QueryRange  
SelectContainsExactly(pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
SelectContainsNotExactly(pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
SelectStartsWith(pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
SelectEndsWith(pText, Optional pIgnoreCase As Boolean = False) As QueryRange  
SelectGreaterThan(pVal As Variant) As QueryRange  
SelectLessThan(pVal As Variant) As QueryRange  
SelectEqualTo(pVal As Variant) As QueryRange  
SelectNotEmpty() As QueryRange  
SelectEmpty() As QueryRange  
SelectLike(pPattern As String) As QueryRange  
Count() As Integer  
First() As QueryCell  
Last() As QueryCell  
Eq(pIndex As Integer) As QueryCell  
EqAll() As Collection  
SelectUnique() As QueryRange  
SelectNumeric() As QueryRange  
Delete()  
DeleteRows()  
DeleteColumns()  
SelectBackgroundEquals(pColor As Long) As QueryRange  
SelectBackgroundNotEquals(pColor As Long) As QueryRange  
SelectForegroundEquals(pColor As Long) As QueryRange  
SelectForegroundNotEquals(pColor As Long) As QueryRange  
Bold(Optional pEnabled As Boolean = True) As QueryRange  
Underline(Optional pEnabled As Boolean = True) As QueryRange  
Background(pColor As Long) As QueryRange  
Foreground(pColor As Long) As QueryRange  
AutoFit() As QueryRange  
Update(pText) As QueryRange  
Random(Optional pLowerBound As Variant = 0, Optional pUpperBound As Variant = 1000000, Optional pDecimalPlaces As Integer = 2) As QueryCell  
Round(pDecimalPlaces As Integer) As QueryCell  
Header(ParamArray pText() As Variant) As QueryRange  
ForDirection(pDirection As Integer, pBy As Integer) As QueryRange  
Up(Optional pBy As Integer = 1) As QueryRange  
Left(Optional pBy As Integer = 1) As QueryRange  
Down(Optional pBy As Integer = 1) As QueryRange  
Right(Optional pBy As Integer = 1) As QueryRange  
```

QueryCell  
---------  

```vba  
Name() As String  
IsNamed(pName As String) As Boolean  
Update(pVal) As QueryCell  
Random(Optional pLowerBound As Variant = 0, Optional pUpperBound As Variant = 1000000, Optional pDecimalPlaces As Integer = 2) As QueryCell  
InsertRowBelow() As QueryCell  
Round(pDecimalPlaces As Integer) As QueryCell  
Text(Optional pJoin As String = ",") As String  
TextFromLeftTo(pBoundary, Optional pFullOnFail As Boolean = True) As String  
StartsWith(pText, Optional pIgnoreCase As Boolean = False) As Boolean  
EndsWith(pText, Optional pIgnoreCase As Boolean = False) As Boolean  
DeleteRow()  
DeleteColumn()  
ToColumn(pColumnName As String) As QueryCell  
TopMost() As QueryCell  
LeftMost() As QueryCell  
TextFromRightTo(pBoundary, Optional pFullOnFail As Boolean = True) As String  
TextFromMiddle(pBoundary, pEndBoundary, Optional pFullOnFail As Boolean = True) As String  
Value() As Variant  
IsNumber() As Boolean  
ValueFromLeftTo(pBoundary, Optional pFullOnFail As Boolean = True) As Variant  
ValueFromRightTo(pBoundary, Optional pFullOnFail As Boolean = True) As Variant  
ValueFromMiddle(pBoundary, pEndBoundary, Optional pFullOnFail As Boolean = True) As Variant  
TextInsertAtEnd(pText) As QueryCell  
TextInsertAfter(pVal, pIndex As Long, Optional pIgnoreCase As Boolean = False) As QueryCell  
TextInsertBefore(pVal, pIndex As Long, Optional pIgnoreCase As Boolean = False) As QueryCell  
TextInsertAtStart(pText) As QueryCell  
VBAOBject() As range  
Activate() As QueryCell  
AutoFit() As QueryCell  
Bold(Optional pEnable As Boolean = True) As QueryCell  
Underline(Optional pEnable As Boolean = True) As QueryCell  
Background(pColor As Long) As QueryCell  
IsBackground(pColor As Long) As Boolean  
Foreground(pColor As Long) As QueryCell  
IsForeground(pColor As Long) As Boolean  
Right(Optional pBy As Integer = 1) As QueryCell  
Top(Optional pBy As Integer = 1) As QueryCell  
Bottom(Optional pBy As Integer = 1) As QueryCell  
Left(Optional pBy As Integer = 1) As QueryCell  
SelectRight(pCount As Long, Optional pIncludeSelf As Boolean = False) As QueryRange  
SelectRightTo(pOtherCell As QueryCell, Optional pIncludeSelf As Boolean = False) As QueryRange  
SelectDownTo(pOtherCell As QueryCell, Optional pIncludeSelf As Boolean = False) As QueryRange  
SelectDown(pCount As Long, Optional pIncludeSelf As Boolean = False) As QueryRange  
Column() As Integer  
Row() As Integer  
Contains(pText, Optional pIgnoreCase As Boolean = False) As Boolean  
ContainsExactly(pText, Optional pIgnoreCase As Boolean = False) As Boolean  
ContainsNotExactly(pText, Optional pIgnoreCase As Boolean = False) As Boolean  
IsGreaterThan(pVal As Variant) As Boolean  
IsLessThan(pVal As Variant) As Boolean  
IsEqualTo(pVal As Variant) As Boolean  
IsNotEmpty() As Boolean  
IsEmpty() As Boolean  
  
QueryColor  
----------  
constructor(pErr As QueryError) As QueryColor  
RED() As Long  
BLACK() As Long  
WHITE() As Long  
TURQUOISE() As Long  
LIGHT_GREEN() As Long  
GREEN() As Long  
LIGHT_BLUE() As Long  
BLUE() As Long  
ANTIQUE_WHITE() As Long  
AQUA() As Long  
AQUAMARINE() As Long  
AZURE() As Long  
BEIGE() As Long  
BISQUE() As Long  
BLANCHED_ALMOND() As Long  
BLUE_VIOLET() As Long  
BROWN() As Long  
BURLY_WOOD() As Long  
CADET_BLUE() As Long  
CHARTREUSE() As Long  
CHOCOLATE() As Long  
CORAL() As Long  
CORNFLOWER_BLUE() As Long  
CORNSILK() As Long  
CRIMSON() As Long  
CYAN() As Long  
DARK_BLUE() As Long  
DARK_CYAN() As Long  
DARK_GOLDEN_ROD() As Long  
DARK_GRAY() As Long  
DARK_GREEN() As Long  
DARK_KHAKI() As Long  
DARK_MAGENTA() As Long  
DARK_OLIVE_GREEN() As Long  
DARK_ORANGE() As Long  
DARK_ORCHID() As Long  
DARK_RED() As Long  
DARK_SALMON() As Long  
DARK_SEA_GREEN() As Long  
DARK_SLATE_BLUE() As Long  
DARK_SLATE_GRAY() As Long  
DARK_TURQUOISE() As Long  
DARK_VIOLET() As Long  
DEEP_PINK() As Long  
DEEP_SKY_BLUE() As Long  
DIM_GRAY() As Long  
DODGER_BLUE() As Long  
FIRE_BRICK() As Long  
FLORAL_WHITE() As Long  
FOREST_GREEN() As Long  
FUCHSIA() As Long  
GAINSBORO() As Long  
GHOST_WHITE() As Long  
GOLD() As Long  
GOLDEN_ROD() As Long  
GRAY() As Long  
GREEN_YELLOW() As Long  
HONEY_DEW() As Long  
HOT_PINK() As Long  
INDIAN_RED() As Long  
INDIGO() As Long  
IVORY() As Long  
KHAKI() As Long  
LAVENDER() As Long  
LAVENDER_BLUSH() As Long  
LAWN_GREEN() As Long  
LEMON_CHIFFON() As Long  
LIGHT_CORAL() As Long  
LIGHT_CYAN() As Long  
LIGHT_GOLDEN_ROD_YELLOW() As Long  
LIGHT_GRAY() As Long  
LIGHT_PINK() As Long  
LIGHT_SALMON() As Long  
LIGHT_SEA_GREEN() As Long  
LIGHT_SKY_BLUE() As Long  
LIGHT_SLATE_GRAY() As Long  
LIGHT_STEEL_BLUE() As Long  
LIGHT_YELLOW() As Long  
LIME() As Long  
LIME_GREEN() As Long  
LINEN() As Long  
MAGENTA() As Long  
MAROON() As Long  
MEDIUM_AQUA_MARINE() As Long  
MEDIUM_BLUE() As Long  
MEDIUM_ORCHID() As Long  
MEDIUM_PURPLE() As Long  
MEDIUM_SEA_GREEN() As Long  
MEDIUM_SLATE_BLUE() As Long  
MEDIUM_SPRING_GREEN() As Long  
MEDIUM_TURQUOISE() As Long  
MEDIUM_VIOLET_RED() As Long  
MIDNIGHT_BLUE() As Long  
MINT_CREAM() As Long  
MISTY_ROSE() As Long  
MOCCASIN() As Long  
NAVAJO_WHITE() As Long  
NAVY() As Long  
OLD_LACE() As Long  
OLIVE() As Long  
OLIVE_DRAB() As Long  
ORANGE() As Long  
ORANGE_RED() As Long  
ORCHID() As Long  
PALE_GOLDEN_ROD() As Long  
PALE_GREEN() As Long  
PALE_TURQUOISE() As Long  
PALE_VIOLET_RED() As Long  
PAPAYA_WHIP() As Long  
PEACH_PUFF() As Long  
PERU() As Long  
PINK() As Long  
PLUM() As Long  
POWDER_BLUE() As Long  
PURPLE() As Long  
REBECCA_PURPLE() As Long  
ROSY_BROWN() As Long  
ROYAL_BLUE() As Long  
SADDLE_BROWN() As Long  
SALMON() As Long  
SANDY_BROWN() As Long  
SEA_GREEN() As Long  
SEA_SHELL() As Long  
SIENNA() As Long  
SILVER() As Long  
SKY_BLUE() As Long  
SLATE_BLUE() As Long  
SLATE_GRAY() As Long  
SNOW() As Long  
SPRING_GREEN() As Long  
STEEL_BLUE() As Long  
TAN() As Long  
TEAL() As Long  
THISTLE() As Long  
TOMATO() As Long  
VIOLET() As Long  
WHEAT() As Long  
WHITE_SMOKE() As Long  
YELLOW() As Long  
YELLOW_GREEN() As Long  
From(R As Integer, B As Integer, G As Integer) As Long  
```