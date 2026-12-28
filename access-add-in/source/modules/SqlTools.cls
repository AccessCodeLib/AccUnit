VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SqlTools"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Class: data.sql.SqlTools
'---------------------------------------------------------------------------------------
'
' Functions to build sql strings
'
' Author:
'     Josef Poetzl
'
' Remarks:
'     "Attribute VB_PredeclaredId = True" to enable using SqlTools without explicit instantiation.
'
' Warning:
'
'|    Don't forget to set parameters for date format, boolean and wildcard for the DBMS.
'
'---------------------------------------------------------------------------------------

'---------------------------------------------------------------------------------------
'<codelib>
'  <file>data/SqlTools.cls</file>
'  <license>_codelib/license.bas</license>
'  <replace>data/SqlTools.bas</replace>
'  <test>_test/data/SqlToolsTests.cls</test>
'  <test>_test/data/SqlToolsBuildCriteriaTests.cls</test>
'  <description>Converts values to SQL literals (text, number, date, boolean) for DAO or T-SQL and builds criteria safely</description>
'  <example>_examples/data/SqlTools_BuildCriteria_Examples.bas</example>
'</codelib>
'---------------------------------------------------------------------------------------
'
Option Compare Text
Option Explicit

Private Enum SqlToolsErrorNumbers
   ERRNR_NOCONFIG = vbObjectError + 1
   ERRNR_INVALIDSPLITSEPARATOR = vbObjectError + 2
End Enum

' Default values for method parameters
Private Const SQL_DEFAULT_TEXTDELIMITER As String = "'"
Private Const SQL_DEFAULT_DATEFORMAT As String = ""     ' "" => SqlDateFormat property will use.
                                                        ' To disable, enter value (e.g. "\#yyyy-mm\-dd\#"),
                                                        ' then this value will be used as the default entry.
Private Const SQL_DEFAULT_BOOLTRUESTRING As String = "" ' "" => SqlBooleanTrueString is used.
                                                        ' Enter value to disable (e.g. "True or 1")
Private Const SQL_DEFAULT_WILDCARD As String = "%"      ' % = default value,
                                                        ' set required variations via SqlWildCardString

Private Const DaoWildCardString As String = "*"
Private Const DaoLikeWildCardPattern As String = "*[*?#[]*"  ' any of: * ? # [

Private Const SqlAndConcatString As String = " And "
Private Const SqlOrConcatString As String = " Or "

Private Type SqlFormatSettings
   SqlDateFormat As String
   SqlBooleanTrueString As String
   SqlWildCardString As String
End Type

Private m_SqlFormat As SqlFormatSettings

' Separators for SQL_SplitValueToArray
Private Const TextDefaultSplitOrSeparator As String = ";"   ' text has no default And separator
Private Const NonTextSplitOrSymbol As String = ";"          ' numeric, date, boolean
Private Const NonTextSplitOrWord As String = " or "         ' numeric, date, boolean
Private Const NonTextSplitAndSymbol As String = "+"         ' numeric, date, boolean
Private Const NonTextSplitAndWord As String = " and "       ' numeric, date, boolean
Private Const CommaSplitSeparator As String = ","           ' set for text => also splits numbers and dates
Private Const SplitMarker As String = vbNullChar            ' joins all separators of one kind before Split

Private m_TextSplitOrSeparators As Variant          ' Empty => TextDefaultSplitOrSeparator
Private m_TextSplitAndSeparators As Variant         ' Empty => no And split for text

Private Const ResultTextIfNull As String = "Null"

Public Enum SqlRelationalOperators
   [_IgnoreAll] = &H80000000
   SQL_Not = 1
   SQL_Equal = 2
   SQL_LessThan = 4
   SQL_GreaterThan = 8
   SQL_Like = 256
   SQL_Between = 512
   SQL_In = 1024
   SQL_Add_WildCardSuffix = 2048
   SQL_Add_WildCardPrefix = 4096
   SQL_SplitValueToArray = 8192
   SQL_AllowSqlDirect = 16384
   SQL_UseLikeBehavior = 65536
End Enum

Public Enum SqlFieldDataType
   SQL_Boolean = 1
   SQL_Numeric = 2
   SQL_Text = 3
   SQL_Date = 4
End Enum

Public Enum SqlLogicalOperator
   [_SQL_Default] = 0
   SQL_And = 1
   SQL_Or = 2
   SQL_CommaSeparator = 3
End Enum

Public Enum SqlDialect
   SQL_Custom = 0
   SQL_DAO = 1
   SQL_TSQL = 2
End Enum

'##################################
' Group: Class support

'---------------------------------------------------------------------------------------
' Function: FromDialect
'---------------------------------------------------------------------------------------
'
' Create a new instance with basic settings of the selected dialect.
' The split separators of the current instance are copied.
'
' Parameters:
'
'     UseDialect - use setting of dialect (as base)
'     NewSqlDateFormat - use this date format instead of base dialect
'     NewSqlBooleanTrueString - use this text for true instead of base dialect
'     NewSqlWildCardString - use this wildcard string instead of base dialect
'
' Returns:
'
'     SqlTools instance with config form base
'
' See Also:
'     NewInstance
'
'---------------------------------------------------------------------------------------
Public Function FromDialect(ByVal UseDialect As SqlDialect, _
                     Optional ByVal NewSqlDateFormat As String = vbNullString, _
                     Optional ByVal NewSqlBooleanTrueString As String = vbNullString, _
                     Optional ByVal NewSqlWildCardString As String = vbNullString) As SqlTools

   Dim NewSlqToolsInstance As SqlTools

   Select Case UseDialect
      Case SqlDialect.SQL_DAO
         Set NewSlqToolsInstance = Me.DAO
      Case SqlDialect.SQL_TSQL
         Set NewSlqToolsInstance = Me.TSql
      Case Else
         Set NewSlqToolsInstance = Me.Clone
   End Select

   If Len(NewSqlDateFormat) > 0 Then NewSlqToolsInstance.SqlDateFormat = NewSqlDateFormat
   If Len(NewSqlBooleanTrueString) > 0 Then NewSlqToolsInstance.SqlBooleanTrueString = NewSqlBooleanTrueString
   If Len(NewSqlWildCardString) > 0 Then NewSlqToolsInstance.SqlWildCardString = NewSqlWildCardString

   Set FromDialect = NewSlqToolsInstance

End Function


'---------------------------------------------------------------------------------------
' Function: Clone
'---------------------------------------------------------------------------------------
'
' Create a new instance with basic settings of the current instance.
' The split separators (<TextSplitOrSeparators>, <TextSplitAndSeparators>) are copied too.
'
' Parameters:
'
'     NewSqlDateFormat - use this date format instead of base instance
'     NewSqlBooleanTrueString - use this text for true instead of base instance
'     NewSqlWildCardString - use this wildcard string instead of base instance
'
' Returns:
'
'     SqlTools instance with config form base
'
' See Also:
'     NewInstance
'
'---------------------------------------------------------------------------------------
Public Function Clone(Optional ByVal NewSqlDateFormat As String = vbNullString, _
                      Optional ByVal NewSqlBooleanTrueString As String = vbNullString, _
                      Optional ByVal NewSqlWildCardString As String = vbNullString) As SqlTools

   If Len(NewSqlDateFormat) = 0 Then NewSqlDateFormat = Me.SqlDateFormat
   If Len(NewSqlBooleanTrueString) = 0 Then NewSqlBooleanTrueString = Me.SqlBooleanTrueString
   If Len(NewSqlWildCardString) = 0 Then NewSqlWildCardString = Me.SqlWildCardString

   Dim NewInst As SqlTools

   Set NewInst = NewInstance(NewSqlDateFormat, NewSqlBooleanTrueString, NewSqlWildCardString)
   CopySplitSeparatorsTo NewInst

   Set Clone = NewInst

End Function

'---------------------------------------------------------------------------------------
' Function: NewInstance
'---------------------------------------------------------------------------------------
'
' Create a new instance (split separators with default values)
'
' Parameters:
'     NewSqlDateFormat          - Output string format for date values
'     NewSqlBooleanTrueString   - Output string for boolean value True
'     NewSqlWildCardString      - Wildcard string (e.g. * .. DAO, % .. T-SQL)
'
' Returns:
'     SqlTools
'
'---------------------------------------------------------------------------------------
Public Function NewInstance(ByVal NewSqlDateFormat As String, _
                            ByVal NewSqlBooleanTrueString As String, _
                            ByVal NewSqlWildCardString As String) As SqlTools

   Dim NewInst As SqlTools

   Set NewInst = New SqlTools
   With NewInst
      .SqlDateFormat = NewSqlDateFormat
      .SqlBooleanTrueString = NewSqlBooleanTrueString
      .SqlWildCardString = NewSqlWildCardString
   End With

   Set NewInstance = NewInst

End Function

'---------------------------------------------------------------------------------------
' Function: InitSqlDialect
'---------------------------------------------------------------------------------------
'
' Config sql text output format for specific sql dialect
'
' Parameters:
'     UseDialect                - SQL dialect (SQL_DAO, SQL_TSQL, SQL_Custom)
'     NewSqlDateFormat          - Output string format for date values
'     NewSqlBooleanTrueString   - Output string for boolean value True
'     NewSqlWildCardString      - Wildcard string (e.g. * .. DAO, % .. T-SQL)
'
'---------------------------------------------------------------------------------------
Friend Sub InitSqlDialect(ByVal UseDialect As SqlDialect, _
                     Optional ByVal NewSqlDateFormat As String = vbNullString, _
                     Optional ByVal NewSqlBooleanTrueString As String = vbNullString, _
                     Optional ByVal NewSqlWildCardString As String = vbNullString)

   Dim SqlFormat As SqlFormatSettings

   Select Case UseDialect
      Case SqlDialect.SQL_DAO
         SqlFormat = DaoSqlFormat
      Case SqlDialect.SQL_TSQL
         SqlFormat = TSqlSqlFormat
      Case Else
         ' set nothing => use NewSql* parameter
   End Select

   If Len(NewSqlDateFormat) > 0 Then SqlFormat.SqlDateFormat = NewSqlDateFormat
   If Len(NewSqlBooleanTrueString) > 0 Then SqlFormat.SqlBooleanTrueString = NewSqlBooleanTrueString
   If Len(NewSqlWildCardString) > 0 Then SqlFormat.SqlWildCardString = NewSqlWildCardString

   InitSqlFormat SqlFormat.SqlDateFormat, SqlFormat.SqlBooleanTrueString, SqlFormat.SqlWildCardString

End Sub

'---------------------------------------------------------------------------------------
' Function: InitSqlFormat
'---------------------------------------------------------------------------------------
'
' Config sql text output format for specific sql dialect
'
' Parameters:
'
'     SqlDateFormat - output string format for date values
'     SqlBooleanTrueString - output string format for boolean values
'     SqlWildCardString - wildcard string (e.g. * .. dao, % .. T-SQL)
'
'---------------------------------------------------------------------------------------
Friend Sub InitSqlFormat(ByVal SqlDateFormat As String, _
                           ByVal SqlBooleanTrueString As String, _
                           ByVal SqlWildCardString As String)

   Me.SqlDateFormat = SqlDateFormat
   Me.SqlBooleanTrueString = SqlBooleanTrueString
   Me.SqlWildCardString = SqlWildCardString

End Sub

'##################################
' Group: SQL dialect preferences

'---------------------------------------------------------------------------------------
' Property: DAO
'---------------------------------------------------------------------------------------
'
' SqlTools instance configured for DAO-SQL (Jet/ACE).
' The split separators of the current instance are copied (they do not depend on the dialect).
'
'---------------------------------------------------------------------------------------
Public Property Get DAO() As SqlTools

   Dim NewInst As SqlTools

   With DaoSqlFormat
      Set NewInst = Me.NewInstance(.SqlDateFormat, .SqlBooleanTrueString, .SqlWildCardString)
   End With
   CopySplitSeparatorsTo NewInst

   Set DAO = NewInst

End Property

Private Property Get DaoSqlFormat() As SqlFormatSettings

   Dim SqlFormat As SqlFormatSettings

   SqlFormat.SqlDateFormat = "\#yyyy-mm-dd hh:nn:ss\#"
   SqlFormat.SqlBooleanTrueString = "True"
   SqlFormat.SqlWildCardString = "*"

   DaoSqlFormat = SqlFormat

End Property

'---------------------------------------------------------------------------------------
' Property: TSql
'---------------------------------------------------------------------------------------
'
' SqlTools instance configured for T-SQL.
' The split separators of the current instance are copied (they do not depend on the dialect).
'
'---------------------------------------------------------------------------------------
Public Property Get TSql() As SqlTools

   Dim NewInst As SqlTools

   With TSqlSqlFormat
      Set NewInst = Me.NewInstance(.SqlDateFormat, .SqlBooleanTrueString, .SqlWildCardString)
   End With
   CopySplitSeparatorsTo NewInst

   Set TSql = NewInst

End Property

Private Property Get TSqlSqlFormat() As SqlFormatSettings

   Dim SqlFormat As SqlFormatSettings

   SqlFormat.SqlDateFormat = "'yyyymmdd hh:nn:ss'"
   SqlFormat.SqlBooleanTrueString = "1"
   SqlFormat.SqlWildCardString = "%"

   TSqlSqlFormat = SqlFormat

End Property

' Configuration for SQL dialect

'---------------------------------------------------------------------------------------
' Property: SqlWildCardString
'---------------------------------------------------------------------------------------
'
' Wildcard character for like
'
'---------------------------------------------------------------------------------------
Public Property Get SqlWildCardString() As String
   If Len(m_SqlFormat.SqlWildCardString) > 0 Then
      SqlWildCardString = m_SqlFormat.SqlWildCardString
   Else
      SqlWildCardString = SQL_DEFAULT_WILDCARD
   End If
End Property

Public Property Let SqlWildCardString(ByVal NewValue As String)
   m_SqlFormat.SqlWildCardString = NewValue
End Property

'---------------------------------------------------------------------------------------
' Property: SqlDateFormat
'---------------------------------------------------------------------------------------
'
' Format for date values
'
'---------------------------------------------------------------------------------------
Public Property Get SqlDateFormat() As String
   If Len(m_SqlFormat.SqlDateFormat) > 0 Then
      SqlDateFormat = m_SqlFormat.SqlDateFormat
   Else
      SqlDateFormat = SQL_DEFAULT_DATEFORMAT
   End If
End Property

Public Property Let SqlDateFormat(ByVal NewValue As String)
   m_SqlFormat.SqlDateFormat = NewValue
End Property

'---------------------------------------------------------------------------------------
' Property: SqlBooleanTrueString
'---------------------------------------------------------------------------------------
'
' Boolean string in SQL statement
'
'---------------------------------------------------------------------------------------
Public Property Get SqlBooleanTrueString() As String
   If Len(m_SqlFormat.SqlBooleanTrueString) > 0 Then
      SqlBooleanTrueString = m_SqlFormat.SqlBooleanTrueString
   Else
      SqlBooleanTrueString = SQL_DEFAULT_BOOLTRUESTRING
   End If
End Property

Public Property Let SqlBooleanTrueString(ByVal NewValue As String)
   m_SqlFormat.SqlBooleanTrueString = NewValue
End Property

'##################################
' Group: Split separators

'---------------------------------------------------------------------------------------
' Property: TextSplitOrSeparators
'---------------------------------------------------------------------------------------
'
' Separators that split a text filter value into Or parts (SQL_SplitValueToArray)
'
' Remarks:
'     Default: ";"
'     Accepts one separator as string or several separators as array.
'     Separators are used as they are (no trim): " ; " splits only where spaces surround the ;.
'     An empty string, Null or an empty array disables the Or split for text values.
'     Get returns an array.
'     Numeric, date and boolean values always split at ";" and " or ". If "," (also with spaces, e.g. ", ")
'     is one of the separators, numeric and date values split at "," too;
'     decimal numbers are then entered with "." (e.g. "1.5, 2").
'
' Example:
' (start code)
' With SqlTools.Clone
'    .TextSplitOrSeparators = Array(";", ",")
'    Criteria = .BuildCriteria("F", SQL_Text, SQL_Equal + SQL_SplitValueToArray, "a, b; c")
'    ' => F = 'a' Or F = 'b' Or F = 'c'
' End With
' (end)
'
'---------------------------------------------------------------------------------------
Public Property Get TextSplitOrSeparators() As Variant
   If IsEmpty(m_TextSplitOrSeparators) Then
      TextSplitOrSeparators = Array(TextDefaultSplitOrSeparator)
   Else
      TextSplitOrSeparators = m_TextSplitOrSeparators
   End If
End Property

Public Property Let TextSplitOrSeparators(ByVal NewValue As Variant)
   m_TextSplitOrSeparators = ToSplitSeparatorArray(NewValue, "TextSplitOrSeparators")
End Property

'---------------------------------------------------------------------------------------
' Property: TextSplitAndSeparators
'---------------------------------------------------------------------------------------
'
' Separators that split a text filter value into And parts (SQL_SplitValueToArray)
'
' Remarks:
'     Default: no separator, text values are not split into And parts
'     (a "+" is often part of a text, e.g. "C++"); set separators that suit the users.
'     Accepts one separator as string or several separators as array.
'     Separators are used as they are (no trim): " + " splits "a + b", but not "C++".
'     An empty string, Null or an empty array disables the And split for text values.
'     Get returns an array.
'     Numeric, date and boolean values always split at "+" and " and ".
'
' Example:
' (start code)
' With SqlTools.Clone
'    .TextSplitAndSeparators = " + "
'    Criteria = .BuildCriteria("F", SQL_Text, SQL_Equal + SQL_SplitValueToArray, "C++ + Java")
'    ' => F = 'C++' And F = 'Java'
' End With
' (end)
'
'---------------------------------------------------------------------------------------
Public Property Get TextSplitAndSeparators() As Variant
   If IsEmpty(m_TextSplitAndSeparators) Then
      TextSplitAndSeparators = Array()
   Else
      TextSplitAndSeparators = m_TextSplitAndSeparators
   End If
End Property

Public Property Let TextSplitAndSeparators(ByVal NewValue As Variant)
   m_TextSplitAndSeparators = ToSplitSeparatorArray(NewValue, "TextSplitAndSeparators")
End Property

'##################################
' Group: BuildCriteria

'---------------------------------------------------------------------------------------
' Function: BuildCriteria
'---------------------------------------------------------------------------------------
'
' Create SQL criteria string
'
' Parameters:
'     FieldName              - Field name in the data source to be filtered
'     FieldDataType          - Data type of the field (SqlFieldDataType)
'     RelationalOperator     - Relational operator (=, <=, etc.)
'     FilterValue            - Filter value (can be a single value or an array of values)
'     FilterValue2           - Optional 2nd filter value (for Between)
'     IgnoreValue            - The value for which no filter condition is to be created. (Array transfer of values possible)
'     DisableIgnoreNullValue - True: Null is not ignored as filter value (creates "Is Null" criteria)
'
' Returns:
'     SQL criteria string
'
' Remarks:
'     DAO dialect (wildcard *): SQL_Like without SQL_Add_WildCardPrefix/Suffix and without a wildcard
'     (*, ?, #, [...]) in the filter value creates "=" (Jet/ACE uses an index then).
'     Escaped characters ([*], [?], [#], [[]) are treated as literals.
'     Other dialects: the filter value is expected in DAO syntax and converted for Like
'     (* -> SqlWildCardString, ? -> _, # -> [0-9], [!...] -> [^...]); % and _ stay wildcards.
'     SQL_SplitValueToArray splits a text value at <TextSplitOrSeparators> (default ";", Or) and
'     <TextSplitAndSeparators> (default none, And). Numeric, date and boolean values split at ";", "+",
'     " or " and " and "; see <TextSplitOrSeparators> for ",".
'
'---------------------------------------------------------------------------------------
Public Function BuildCriteria(ByVal FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                              ByVal RelationalOperator As SqlRelationalOperators, _
                              ByVal FilterValue As Variant, _
                     Optional ByVal FilterValue2 As Variant = Null, _
                     Optional ByVal IgnoreValue As Variant, _
                     Optional ByVal DisableIgnoreNullValue As Boolean = False) As String

   Dim FilterValueString As String
   Dim OperatorString As String
   Dim Criteria As String

   If (RelationalOperator And [_IgnoreAll]) = [_IgnoreAll] Then
      Exit Function
   End If

   If IsMissing(IgnoreValue) Then
      If Not DisableIgnoreNullValue Then
         DisableIgnoreNullValue = True
      End If
      IgnoreValue = Null
   End If

   ' Special cases (part 1):
   If Not IsArray(FilterValue) Then

      If FilterValue = "{NULL}" Or FilterValue = "{LEER}" Or FilterValue = "{EMPTY}" Then
         FilterValue = Null
         DisableIgnoreNullValue = True
      End If

      If FilterValue2 = "{NULL}" Or FilterValue2 = "{LEER}" Or FilterValue2 = "{EMPTY}" Then
         FilterValue2 = Null
         DisableIgnoreNullValue = True
      End If

      If (RelationalOperator And SQL_AllowSqlDirect) = SQL_AllowSqlDirect Then
         If FilterValue Like "{*@*}" Then ' Idee von Ulrich: Anwender schreibt SQL-Ausdruck
            Criteria = Replace(Mid(FilterValue, 2, Len(FilterValue) - 2), "@", FieldName)
            If (RelationalOperator And SQL_Not) = SQL_Not Then
               Criteria = "Not " & Criteria
            End If
            BuildCriteria = Criteria
            Exit Function
         End If
      End If

   End If

   If NullFilterOrEmptyFilter(FieldName, FieldDataType, RelationalOperator, Nz(FilterValue, FilterValue2), IgnoreValue, Criteria, DisableIgnoreNullValue) Then
      BuildCriteria = Criteria
      Exit Function
   End If

   If TryBuildSplitToArrayCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, IgnoreValue, Criteria) Then
      BuildCriteria = Criteria
      Exit Function
   End If

   'Special cases (part 2):
   If Not IsArray(FilterValue) Then

      If FieldDataType = SQL_Numeric Or FieldDataType = SQL_Date Then

         If FilterValue = "*" And RelationalOperator = SQL_Equal Then
            BuildCriteria = BuildCriteria(FieldName, FieldDataType, SQL_Not, Null, Null, 0, True)
            Exit Function
         End If

         If IsNull(FilterValue2) Then
            If TryBuildNumericSpecialCasesCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, IgnoreValue, DisableIgnoreNullValue, Criteria) Then
               BuildCriteria = Criteria
               Exit Function
            End If
         End If

         ConfigNumericSpecials RelationalOperator, FilterValue, FilterValue2

      End If

   End If

   If TryBuildInCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, IgnoreValue, Criteria) Then
      BuildCriteria = Criteria
      Exit Function
   End If

   If TryBuildArrayCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, IgnoreValue, Criteria) Then
      BuildCriteria = Criteria
      Exit Function
   End If

   If TryBuildBetweenCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, FilterValue2, IgnoreValue, Criteria) Then
      BuildCriteria = Criteria
      Exit Function
   End If

   If (RelationalOperator And SQL_Like) = SQL_Like Or (RelationalOperator And SQL_UseLikeBehavior) = SQL_UseLikeBehavior Then

      If SqlWildCardString <> DaoWildCardString And Not IsNull(FilterValue) Then
         FilterValue = ConvertDaoLikePatternToAnsi92(FilterValue)
      End If

      ' Jet/ACE ignores an index for "Like 'abc'" without wildcards => use "=" instead
      If SqlWildCardString = DaoWildCardString _
             And Not IsNull(FilterValue) _
             And ((RelationalOperator And SQL_Add_WildCardPrefix) = 0) _
             And ((RelationalOperator And SQL_Add_WildCardSuffix) = 0) Then

         If Not ContainsDaoLikeWildCard(FilterValue) Then
            RelationalOperator = (RelationalOperator And Not SQL_Like) Or SQL_Equal
            FilterValue = UnescapeDaoLikeValue(FilterValue)
         End If

      End If


   End If

   If (RelationalOperator And SQL_Add_WildCardSuffix) = SQL_Add_WildCardSuffix Then
      If TryBuildWildCardSuffixOrPreBuildParams(FieldName, FieldDataType, RelationalOperator, FilterValue, FilterValue2, IgnoreValue, Criteria) Then
         BuildCriteria = Criteria
         Exit Function
      End If
   End If

   If (RelationalOperator And SQL_Add_WildCardPrefix) = SQL_Add_WildCardPrefix Then
      If (RelationalOperator And SQL_Like) = SQL_Like Or (RelationalOperator And SQL_UseLikeBehavior) = SQL_UseLikeBehavior Then
         FilterValue = SqlWildCardString & FilterValue
      End If
   End If

   FilterValueString = ConvertToSqlText(FilterValue, FieldDataType)

   If (RelationalOperator And SQL_Like) = SQL_Like Then
      OperatorString = " Like "
      If (RelationalOperator And SQL_Not) = SQL_Not Then
         OperatorString = " Not" & OperatorString
      End If
      BuildCriteria = FieldName & OperatorString & FilterValueString
      Exit Function
   End If

   OperatorString = GetRelationalOperatorString(RelationalOperator)

   Criteria = FieldName & " " & OperatorString & " " & FilterValueString

   If (RelationalOperator And SQL_Not) = SQL_Not Then
      '?: will this line be reached?
      Criteria = "Not " & Criteria
   End If

   BuildCriteria = Criteria

End Function

'##################################
' Group: Convert to SQL

'---------------------------------------------------------------------------------------
' Function: ConvertToSqlText
'---------------------------------------------------------------------------------------
'
' Convert values to string for SQL statement assembled by VBA.
'
' Parameters:
'     Value          - Value to convert
'     FieldDataType  - Data type of the value to be converted
'
' Returns:
'     String   - SQL conform string
'
'---------------------------------------------------------------------------------------
Public Function ConvertToSqlText(ByVal Value As Variant, _
                                 ByVal FieldDataType As SqlFieldDataType) As String

   Select Case FieldDataType
      Case SqlFieldDataType.SQL_Text
         ConvertToSqlText = TextToSqlText(Value)
      Case SqlFieldDataType.SQL_Numeric
         ConvertToSqlText = NumberToSqlText(Value)
      Case SqlFieldDataType.SQL_Date
         ConvertToSqlText = DateToSqlText(Value)
      Case SqlFieldDataType.SQL_Boolean
         ConvertToSqlText = BooleanToSqlText(Value)
      Case Else
         Err.Raise vbObjectError, "SqlTools.ConvertToSqlText", "FieldDataType '" & FieldDataType & "' not supported"
   End Select

End Function

'---------------------------------------------------------------------------------------
' Function: TextToSqlText
'---------------------------------------------------------------------------------------
'
' Prepare text for SQL statement
'
' Parameters:
'     Value                   - Value to convert
'     Delimiter               - Delimiter for text values. (In most DBMS ' is used as a delimiter).
'     WithoutLeftRightDelim   - Only double the boundary drawing within the values, but do not set the boundary.
'
' Returns:
'     String
'
' Example:
'        strSQL = "select ... from TableName where FieldName = " & TextToSqlText("ab'cd")
'     => strSQL = "select ... from TableName where FieldName = 'ab''cd'"
'
'---------------------------------------------------------------------------------------
Public Function TextToSqlText(ByVal Value As Variant, _
                     Optional ByVal Delimiter As String = SQL_DEFAULT_TEXTDELIMITER, _
                     Optional ByVal WithoutLeftRightDelim As Boolean = False) As String

   Dim Result As String

   If IsNull(Value) Then
      TextToSqlText = ResultTextIfNull
      Exit Function
   End If

   Result = Replace$(Value, Delimiter, Delimiter & Delimiter)
   If Not WithoutLeftRightDelim Then
      Result = Delimiter & Result & Delimiter
   End If

   TextToSqlText = Result

End Function

'---------------------------------------------------------------------------------------
' Function: DateToSqlText
'---------------------------------------------------------------------------------------
'
' Convert date value to string for SQL statement assembled by VBA.
'
' Parameters:
'     Value          - Value to convert
'     FormatString   - Date format (depends on DBMS!)
'
' Returns:
'     String
'
'---------------------------------------------------------------------------------------
Public Function DateToSqlText(ByVal Value As Variant, _
                     Optional ByVal FormatString As String = SQL_DEFAULT_DATEFORMAT) As String

   If IsNull(Value) Then
      DateToSqlText = ResultTextIfNull
      Exit Function
   End If

   If Not IsDate(Value) Then
      Err.Raise vbObjectError, "SqlTools.DateToSqlText", "Der Wert '" & Value & "' vom Parameter Value ist kein Datumswert!"
   End If

   If Len(FormatString) = 0 Then
      FormatString = SqlDateFormat
      If Len(FormatString) = 0 Then
         Err.Raise SqlToolsErrorNumbers.ERRNR_NOCONFIG, "DateToSqlText", "date format is not defined"
      End If
   End If

   DateToSqlText = VBA.Format$(Value, FormatString)

End Function

'---------------------------------------------------------------------------------------
' Function: NumberToSqlText
'---------------------------------------------------------------------------------------
'
' Convert numeric value to string for SQL statement assembled by VBA.
'
' Parameters:
'     Value          - Value to convert
'
' Returns:
'     String
'
' Remarks:
'     Str function ensures ".".
'
'---------------------------------------------------------------------------------------
Public Function NumberToSqlText(ByVal Value As Variant) As String

   Dim Result As String

   If IsNull(Value) Then
      NumberToSqlText = ResultTextIfNull
      Exit Function
   End If

   Value = ConvertToNumeric(Value)

   Result = Trim$(Str$(Value))
   If Left(Result, 1) = "." Then
      Result = "0" & Result
   End If

   NumberToSqlText = Result

End Function

Friend Function ConvertToNumeric(ByVal Value As Variant) As Variant

   Const CheckNumber As Double = 1.23

   Dim CheckText As String
   Dim DecimalSeparatorToReplace As String
   Dim NewDecimalSeparator As String

   If IsNull(Value) Then
      ConvertToNumeric = Null
      Exit Function
   ElseIf CStr(Value) = vbNullString Then
      ConvertToNumeric = Null
      Exit Function
   End If

   CheckText = CStr(CheckNumber)
   If InStr(1, CheckText, ",") > 0 Then
      DecimalSeparatorToReplace = "."
      NewDecimalSeparator = ","
   Else
      DecimalSeparatorToReplace = ","
      NewDecimalSeparator = "."
   End If

   If InStr(1, Value, DecimalSeparatorToReplace) > 0 Then
       Value = Replace(Value, DecimalSeparatorToReplace, NewDecimalSeparator)
       Do While Value Like "*" & NewDecimalSeparator & "*" & NewDecimalSeparator & "*"
          Value = Replace(Value, NewDecimalSeparator, vbNullString, 1, 1)
       Loop
    End If

   ConvertToNumeric = CDbl(Value)

End Function

'---------------------------------------------------------------------------------------
' Function: BooleanToSqlText
'---------------------------------------------------------------------------------------
'
' Prepare Boolean for SQL text
'
' Parameters:
'     Value          - Value to convert
'     TrueString   -   String for true value (optional)
'
' Returns:
'     String
'
'---------------------------------------------------------------------------------------
Public Function BooleanToSqlText(ByVal Value As Variant, _
                        Optional ByVal TrueString As String = SQL_DEFAULT_BOOLTRUESTRING) As String

   If IsNull(Value) Then
      BooleanToSqlText = ResultTextIfNull
      Exit Function
   End If

   If CBool(Value) = True Then ' CBool(Value) to raise error 13 (type mismatch) if Value is not a boolean
      If Len(TrueString) = 0 Then
         TrueString = SqlBooleanTrueString
         If Len(TrueString) = 0 Then
            Err.Raise SqlToolsErrorNumbers.ERRNR_NOCONFIG, "BooleanToSqlText", "boolean string for true is not defined"
         End If
      End If
      BooleanToSqlText = TrueString
   Else
      BooleanToSqlText = "0"
   End If

End Function

Private Function ConfigNumericSpecials( _
                              ByRef RelationalOperator As SqlRelationalOperators, _
                              ByRef FilterValue As Variant, _
                              ByRef FilterValue2 As Variant)

   If Left(FilterValue, 1) = "<" Then
      If ((RelationalOperator And SQL_Equal) = SQL_Equal) Then
         RelationalOperator = RelationalOperator - SQL_Equal
      End If
      RelationalOperator = RelationalOperator Or SQL_LessThan
      FilterValue = Mid(FilterValue, 2)
   End If

   If Left(FilterValue, 1) = ">" Then
      If ((RelationalOperator And SQL_Equal) = SQL_Equal) Then
         RelationalOperator = RelationalOperator - SQL_Equal
      End If
      RelationalOperator = RelationalOperator Or SQL_GreaterThan
      FilterValue = Mid(FilterValue, 2)
   End If

   If Left(FilterValue, 1) = "=" Then
      RelationalOperator = RelationalOperator Or SQL_Equal
      FilterValue = Mid(FilterValue, 2)
   End If

   If Right(FilterValue, 1) = "*" Then
      RelationalOperator = RelationalOperator Or SQL_Add_WildCardSuffix
   ElseIf Right(FilterValue2, 1) = "*" Then
      RelationalOperator = RelationalOperator Or SQL_Add_WildCardSuffix
   End If

End Function

Private Function GetNextDigitNumber(ByVal NumValue As Variant, Optional AddToAbsoluteValue As Boolean = False) As Double

   Dim TestString As String
   Dim DecSignPos As Long
   Dim Digits As Long
   Dim IsNegativ As Boolean

   Const AdditionalDecDigit As String = "1"
   Const AdditionalDecDigitKorr As Double = 0.1

   ' the calculation below expects the wildcard: 45.3 means 45.3* (followed by any digits)
   If InStr(1, CStr(NumValue), "*") = 0 Then
      NumValue = CStr(NumValue) & "*"
   End If

   TestString = Trim(CStr(ConvertToNumeric(Replace(CStr(NumValue), "*", AdditionalDecDigit))))

   If Left(TestString, 1) = "-" And (Not AddToAbsoluteValue) Then
      GetNextDigitNumber = CDbl(Replace(CStr(NumValue), "*", vbNullString))
      Exit Function
   End If

   If Left(TestString, 1) = "-" Then
      IsNegativ = True
   End If

   DecSignPos = InStrRev(TestString, DecimalMarker)
   If DecSignPos = 0 Then ' next integer
      If AddToAbsoluteValue And IsNegativ Then
         GetNextDigitNumber = CDbl(Replace(CStr(NumValue), "*", vbNullString)) - 1
      Else
         GetNextDigitNumber = CDbl(Replace(CStr(NumValue), "*", vbNullString)) + 1
      End If
      Exit Function
   End If

   Digits = Len(TestString) - DecSignPos - 1

   If Left(TestString, 1) = "-" Then
      IsNegativ = True
   End If

   If AddToAbsoluteValue And IsNegativ Then
      GetNextDigitNumber = CDbl(TestString) + AdditionalDecDigitKorr / 10 ^ Digits - AdditionalDecDigitKorr / 10 ^ (Digits - 1)
   Else
      GetNextDigitNumber = CDbl(TestString) + (1 - AdditionalDecDigitKorr) / 10 ^ Digits
   End If

End Function

Private Property Get DecimalMarker() As String

   Static DecChar As String
   Dim CheckString As String

   If Len(DecChar) = 0 Then
      CheckString = Trim(CStr(1.2))
      DecChar = Mid(CheckString, 2, 1)
   End If

   DecimalMarker = DecChar

End Property

' Spaces around every part do not matter, also at the start and end of the whole value.
' A value without separator is not split and keeps its spaces (as without SQL_SplitValueToArray).
Private Function SplitAndTrimParts(ByVal ValueToSplit As String, ByVal Separator As String) As String()

   Dim Parts() As String
   Dim i As Long

   Parts = Split(ValueToSplit, Separator)
   For i = LBound(Parts) To UBound(Parts)
      Parts(i) = Trim$(Parts(i))
   Next

   SplitAndTrimParts = Parts

End Function

' All separators are replaced by one marker first, so that each of them splits.
Private Function SplitBySeparators(ByVal ValueToSplit As String, ByVal Separators As Variant) As String()

   Dim Separator As Variant

   For Each Separator In Separators
      ValueToSplit = Replace(ValueToSplit, Separator, SplitMarker, , , vbTextCompare)
   Next

   SplitBySeparators = SplitAndTrimParts(ValueToSplit, SplitMarker)

End Function

Private Function ContainsSplitSeparator(ByVal Value As Variant, ByVal Separators As Variant) As Boolean

   Dim Separator As Variant

   For Each Separator In Separators
      If InStr(1, Value, Separator, vbTextCompare) > 0 Then
         ContainsSplitSeparator = True
         Exit Function
      End If
   Next

End Function

Private Function GetSplitOrSeparators(ByVal FieldDataType As SqlFieldDataType) As Variant

   Select Case FieldDataType
      Case SqlFieldDataType.SQL_Text
         GetSplitOrSeparators = Me.TextSplitOrSeparators
      Case SqlFieldDataType.SQL_Numeric, SqlFieldDataType.SQL_Date
         ' Whoever enters "," as text separator does not write decimal commas.
         If ContainsCommaSeparator(Me.TextSplitOrSeparators) Then
            GetSplitOrSeparators = Array(NonTextSplitOrSymbol, NonTextSplitOrWord, CommaSplitSeparator)
         Else
            GetSplitOrSeparators = Array(NonTextSplitOrSymbol, NonTextSplitOrWord)
         End If
      Case Else
         GetSplitOrSeparators = Array(NonTextSplitOrSymbol, NonTextSplitOrWord)
   End Select

End Function

Private Function GetSplitAndSeparators(ByVal FieldDataType As SqlFieldDataType) As Variant

   If FieldDataType = SQL_Text Then
      GetSplitAndSeparators = Me.TextSplitAndSeparators
   Else
      GetSplitAndSeparators = Array(NonTextSplitAndSymbol, NonTextSplitAndWord)
   End If

End Function

Private Function ContainsCommaSeparator(ByVal Separators As Variant) As Boolean

   Dim Separator As Variant

   For Each Separator In Separators
      If Trim$(Separator) = CommaSplitSeparator Then
         ContainsCommaSeparator = True
         Exit Function
      End If
   Next

End Function

Private Sub CopySplitSeparatorsTo(ByVal Target As SqlTools)
   Target.TextSplitOrSeparators = Me.TextSplitOrSeparators
   Target.TextSplitAndSeparators = Me.TextSplitAndSeparators
End Sub

Private Function ToSplitSeparatorArray(ByVal Separators As Variant, ByVal PropertyName As String) As Variant

   Dim Separator As Variant

   If IsNull(Separators) Then
      ToSplitSeparatorArray = Array()
   ElseIf IsArray(Separators) Then
      For Each Separator In Separators
         CheckSplitSeparator Separator, PropertyName
      Next
      ToSplitSeparatorArray = Separators
   ElseIf VarType(Separators) = vbString And Len(Separators) = 0 Then
      ToSplitSeparatorArray = Array()
   Else
      CheckSplitSeparator Separators, PropertyName
      ToSplitSeparatorArray = Array(Separators)
   End If

End Function

Private Sub CheckSplitSeparator(ByVal Separator As Variant, ByVal PropertyName As String)

   If VarType(Separator) <> vbString Then
      Err.Raise SqlToolsErrorNumbers.ERRNR_INVALIDSPLITSEPARATOR, "SqlTools." & PropertyName, "separator must be a string"
   ElseIf Len(Separator) = 0 Then
      Err.Raise SqlToolsErrorNumbers.ERRNR_INVALIDSPLITSEPARATOR, "SqlTools." & PropertyName, "separator must not be empty"
   End If

End Sub

Friend Function GetRelationalOperatorString(ByRef RelationalOperator As SqlRelationalOperators) As String

   Dim OperatorString As String
   Dim op As SqlRelationalOperators

   If (RelationalOperator And SQL_In) = SQL_In Then
      OperatorString = OperatorString & "In"
      If (RelationalOperator And SQL_Not) = SQL_Not Then
         OperatorString = "Not " & OperatorString
      End If
      GetRelationalOperatorString = OperatorString
      Exit Function
   End If

   If (RelationalOperator And SQL_Not) = SQL_Not Then

      op = RelationalOperator Xor SQL_Not

      If op = SqlRelationalOperators.SQL_Equal Then ' => "=" zu "<>" .. check for Null required?
         RelationalOperator = SQL_LessThan + SQL_GreaterThan
      ElseIf op = SQL_GreaterThan + SQL_LessThan Then ' => "<>" zu "=" .. check for Null required?
         RelationalOperator = SQL_Equal
      Else
         RelationalOperator = RelationalOperator Xor SQL_Not
         If (op And SQL_Equal) = SQL_Equal Then
            RelationalOperator = RelationalOperator Xor SQL_Equal
         Else
            RelationalOperator = RelationalOperator Or SQL_Equal
         End If
         If (op And SQL_LessThan) = SQL_LessThan Then
            RelationalOperator = RelationalOperator Xor SQL_LessThan
            RelationalOperator = RelationalOperator Or SQL_GreaterThan
         End If
         If (op And SQL_GreaterThan) = SQL_GreaterThan Then
            RelationalOperator = RelationalOperator Xor SQL_GreaterThan
            RelationalOperator = RelationalOperator Or SQL_LessThan
         End If
      End If
   End If

   If (RelationalOperator And SQL_LessThan) = SQL_LessThan Then
      OperatorString = OperatorString & "<"
   End If

   If (RelationalOperator And SQL_GreaterThan) = SQL_GreaterThan Then
      OperatorString = OperatorString & ">"
   End If

   If (RelationalOperator And SQL_Equal) = SQL_Equal Then
      OperatorString = OperatorString & "="
   End If

   GetRelationalOperatorString = OperatorString

End Function

Private Function TryBuildWildCardSuffixOrPreBuildParams(ByVal FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                       ByRef RelationalOperator As SqlRelationalOperators, _
                                       ByRef FilterValue As Variant, _
                                       ByRef FilterValue2 As Variant, _
                                       ByRef IgnoreValue As Variant, _
                                       ByRef Criteria As String) As Boolean

   Dim Criteria1 As String
   Dim Criteria2 As String

   If (RelationalOperator And SQL_Like) = SQL_Like Or (RelationalOperator And SQL_UseLikeBehavior) = SQL_UseLikeBehavior Then
      FilterValue = FilterValue & SqlWildCardString
   ElseIf FieldDataType = SQL_Date Then
      If (RelationalOperator And SQL_LessThan) = 0 Then ' no < therefore:  >, >= or only =
         If (RelationalOperator And SQL_GreaterThan) = SQL_GreaterThan Then
            ' change nothing ... >= DataValue  / SQL_Add_WildCardSuffix is not logical
         Else ' Consider the whole day ... FieldName >= DateValue and FieldName < DateAdd("d", 1, FilterValue))
            Criteria = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan + SQL_Equal, FilterValue, , , False) & _
                            SqlAndConcatString & _
                            BuildCriteria(FieldName, FieldDataType, SQL_LessThan, GetNextDayStart(FilterValue), , , False)
            TryBuildWildCardSuffixOrPreBuildParams = True
            Exit Function
         End If
      Else
         If (RelationalOperator And SQL_Equal) = SQL_Equal Then
            RelationalOperator = RelationalOperator - SQL_Equal
         End If
         FilterValue = GetNextDayStart(FilterValue)
      End If
   ElseIf FieldDataType = SQL_Numeric Then
      If (RelationalOperator And SQL_LessThan) = 0 Then ' no < daher:  >, >= or only =
         If (RelationalOperator And SQL_GreaterThan) = SQL_GreaterThan Then
            FilterValue = RemoveNumericWildCard(FilterValue)
            ' change nothing => >= Number  / SQL_Add_WildCardSuffix is not logical
         Else ' Consider following decimal values ... FieldName >= Number and FieldName < (Number + x)
            If IsNegativeNumber(FilterValue) Then ' -5 covers -5.x: > -6 and <= -5
               FilterValue2 = RemoveNumericWildCard(FilterValue)
               Criteria1 = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan, GetNextDigitNumber(FilterValue, True), , Null, False)
               Criteria2 = BuildCriteria(FieldName, FieldDataType, SQL_LessThan + SQL_Equal, FilterValue2, , Null, False)
            Else
               Criteria1 = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan + SQL_Equal, FilterValue, , Null, False)
               Criteria2 = BuildCriteria(FieldName, FieldDataType, SQL_LessThan, GetNextDigitNumber(FilterValue), , Null, False)
            End If
            Criteria = Criteria1 & SqlAndConcatString & Criteria2
            TryBuildWildCardSuffixOrPreBuildParams = True
            Exit Function
         End If
      ElseIf IsNegativeNumber(FilterValue) Then ' -5 covers -5.x => the value itself is the upper bound
         FilterValue = RemoveNumericWildCard(FilterValue)
      Else
         If (RelationalOperator And SQL_Equal) = SQL_Equal Then
            RelationalOperator = RelationalOperator - SQL_Equal
         End If
         FilterValue = GetNextDigitNumber(FilterValue)
      End If
   End If

End Function

Private Function GetNextDayStart(ByVal Value As Variant) As Date
   GetNextDayStart = DateAdd("d", 1, DateValue(CDate(Value)))
End Function

Private Function IsNegativeNumber(ByVal Value As Variant) As Boolean
   IsNegativeNumber = (Left$(Trim$(CStr(Value)), 1) = "-")
End Function

Private Function RemoveNumericWildCard(ByVal Value As Variant) As Variant

   If Value Like "*[,.]*[*]" Then
      RemoveNumericWildCard = Replace(Value, "*", 0)
   ElseIf Value Like "*[*]" Then
      RemoveNumericWildCard = Replace(Value, "*", vbNullString)
   Else
      RemoveNumericWildCard = Value
   End If

End Function

Private Function ContainsDaoLikeWildCard(ByVal Value As String) As Boolean

   Dim EscapedChar As Variant

   For Each EscapedChar In DaoLikeEscapedChars
      Value = Replace(Value, "[" & EscapedChar & "]", vbNullString)
   Next

   ContainsDaoLikeWildCard = (Value Like DaoLikeWildCardPattern)

End Function

Private Function UnescapeDaoLikeValue(ByVal Value As String) As String

   Dim EscapedChar As Variant

   For Each EscapedChar In DaoLikeEscapedChars
      Value = Replace(Value, "[" & EscapedChar & "]", EscapedChar)
   Next

   UnescapeDaoLikeValue = Value

End Function

Private Function DaoLikeEscapedChars() As Variant
   DaoLikeEscapedChars = Array("*", "?", "#", "[")
End Function

Private Function ConvertDaoLikePatternToAnsi92(ByVal DaoPattern As String) As String

   Dim Result As String
   Dim Position As Long
   Dim CharListEnd As Long

   Position = 1
   Do While Position <= Len(DaoPattern)

      CharListEnd = 0
      If Mid$(DaoPattern, Position, 1) = "[" Then
         CharListEnd = InStr(Position + 1, DaoPattern, "]")
      End If

      If CharListEnd > 0 Then
         Result = Result & ConvertDaoCharListToAnsi92(Mid$(DaoPattern, Position + 1, CharListEnd - Position - 1))
         Position = CharListEnd + 1
      Else
         Result = Result & ConvertDaoLikeCharToAnsi92(Mid$(DaoPattern, Position, 1))
         Position = Position + 1
      End If

   Loop

   ConvertDaoLikePatternToAnsi92 = Result

End Function

Private Function ConvertDaoLikeCharToAnsi92(ByVal DaoChar As String) As String

   Select Case DaoChar
      Case "*"
         ConvertDaoLikeCharToAnsi92 = SqlWildCardString
      Case "?"
         ConvertDaoLikeCharToAnsi92 = "_"
      Case "#"
         ConvertDaoLikeCharToAnsi92 = "[0-9]"
      Case "[" ' literal in DAO syntax ("[" without closing "]")
         ConvertDaoLikeCharToAnsi92 = "[[]"
      Case Else
         ConvertDaoLikeCharToAnsi92 = DaoChar
   End Select

End Function

Private Function ConvertDaoCharListToAnsi92(ByVal DaoCharList As String) As String

   Const DaoNegation As String = "!"
   Const Ansi92Negation As String = "^"

   If Left$(DaoCharList, 1) = DaoNegation Then
      ConvertDaoCharListToAnsi92 = "[" & Ansi92Negation & Mid$(DaoCharList, 2) & "]"
   ElseIf DaoCharList = Ansi92Negation Then
      ConvertDaoCharListToAnsi92 = Ansi92Negation
   ElseIf Left$(DaoCharList, 1) = Ansi92Negation Then
      ' literal ^ in DAO: move it away from the first position, where ANSI-92 reads it as negation
      ConvertDaoCharListToAnsi92 = "[" & Mid$(DaoCharList, 2) & Ansi92Negation & "]"
   Else
      ConvertDaoCharListToAnsi92 = "[" & DaoCharList & "]"
   End If

End Function

Private Function TryBuildNumericSpecialCasesCriteria(ByRef FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                       ByRef RelationalOperator As SqlRelationalOperators, _
                                       ByRef FilterValue As Variant, _
                                       ByRef IgnoreValue As Variant, _
                                       ByRef DisableIgnoreNullValue As Boolean, _
                                       ByRef Criteria As String) As Boolean

   Dim CriteriaBuild As Boolean
   Dim TempArr() As String

   Const FilterValue2 As Variant = Null

   If VarType(FilterValue) = vbString Then
      FilterValue = Trim(FilterValue)
   End If

   If FilterValue Like "[0-9]*..*[0-9]*" Or FilterValue Like "[+-][0-9]*..*[0-9]*" Then
      TempArr = Split(FilterValue, "..")
      Criteria = BuildCriteria(FieldName, FieldDataType, SQL_Between, Trim(TempArr(0)), Trim(TempArr(1)), IgnoreValue, DisableIgnoreNullValue)
      CriteriaBuild = True
   ElseIf FilterValue Like "[0-9]*-*[0-9]*" Or FilterValue Like "[+-][0-9]*-*[0-9]*" Then    ' convert to a..b
      If Left(FilterValue, 1) = "-" Then
         FilterValue = "{M}" & Mid(FilterValue, 2)
      End If
      FilterValue = Replace(FilterValue, "  ", " ")
      FilterValue = Replace(FilterValue, "- -", "--")
      FilterValue = Replace(FilterValue, "--", "-{M}")
      FilterValue = Replace(FilterValue, "-", "..")
      FilterValue = Replace(FilterValue, "{M}", "-")

      TempArr = Split(FilterValue, "..")
      Criteria = BuildCriteria(FieldName, FieldDataType, SQL_Between, Trim(TempArr(0)), Trim(TempArr(1)), IgnoreValue, DisableIgnoreNullValue)
      CriteriaBuild = True
   ElseIf FilterValue Like "*[0-9]" & DecimalMarker & "*[*]" Then
      If (RelationalOperator And SQL_Add_WildCardSuffix) = 0 Then
         Criteria = BuildCriteria(FieldName, FieldDataType, RelationalOperator + SQL_Add_WildCardSuffix, FilterValue, FilterValue2, IgnoreValue, DisableIgnoreNullValue)
         CriteriaBuild = True
      End If
   End If

   TryBuildNumericSpecialCasesCriteria = CriteriaBuild

End Function


Private Function TryBuildSplitToArrayCriteria(ByRef FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                       ByRef RelationalOperator As SqlRelationalOperators, _
                                       ByRef FilterValue As Variant, _
                                       ByRef IgnoreValue As Variant, _
                                       ByRef Criteria As String) As Boolean

   Dim ValueSplitted As Boolean
   Dim CriteriaConcatString As String
   Dim OrSeparators As Variant
   Dim AndSeparators As Variant

   If (RelationalOperator And SQL_SplitValueToArray) = SQL_SplitValueToArray Then

      RelationalOperator = RelationalOperator Xor SQL_SplitValueToArray

      OrSeparators = GetSplitOrSeparators(FieldDataType)
      AndSeparators = GetSplitAndSeparators(FieldDataType)

      If ContainsSplitSeparator(FilterValue, OrSeparators) Then
         If ContainsSplitSeparator(FilterValue, AndSeparators) Then
            RelationalOperator = RelationalOperator Or SQL_SplitValueToArray
         End If
         CriteriaConcatString = SqlOrConcatString
         FilterValue = SplitBySeparators(FilterValue, OrSeparators)
         ValueSplitted = True
      ElseIf ContainsSplitSeparator(FilterValue, AndSeparators) Then
         CriteriaConcatString = SqlAndConcatString
         FilterValue = SplitBySeparators(FilterValue, AndSeparators)
         ValueSplitted = True
      End If
   End If

   If ValueSplitted Then

      If CriteriaConcatString = SqlOrConcatString Then
         ' Parts with + keep the split flag and become And groups: (a And b) Or c
         If (RelationalOperator And SQL_SplitValueToArray) = 0 Then
            If TryBuildInCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, IgnoreValue, Criteria) Then
               TryBuildSplitToArrayCriteria = True
               Exit Function
            End If
         End If
      End If

      TryBuildSplitToArrayCriteria = TryBuildArrayCriteria(FieldName, FieldDataType, RelationalOperator, FilterValue, IgnoreValue, Criteria, CriteriaConcatString)

   End If

End Function


Private Function TryBuildArrayCriteria(ByRef FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                       ByRef RelationalOperator As SqlRelationalOperators, _
                                       ByRef FilterValue As Variant, _
                                       ByRef IgnoreValue As Variant, _
                                       ByRef Criteria As String, _
                              Optional ByVal CriteriaConcatString As String = SqlOrConcatString) As Boolean
   Dim itm As Variant
   Dim ItmCriteria As String

   Dim arrFilterValue() As Variant

   If Not IsArray(FilterValue) Then
      Exit Function
   End If

   'Connect criteria via Or
   For Each itm In FilterValue
      ItmCriteria = BuildCriteria(FieldName, FieldDataType, RelationalOperator, itm, , IgnoreValue, False)
      If Len(ItmCriteria) > 0 Then
         Criteria = Criteria & CriteriaConcatString & ItmCriteria
      End If
   Next
   If Len(Criteria) > 0 Then
      Criteria = Mid(Criteria, Len(CriteriaConcatString) + 1) ' 1. Or wegschneiden
   End If

   TryBuildArrayCriteria = True

End Function

Private Function TryBuildInCriteria(ByRef FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                    ByRef RelationalOperator As SqlRelationalOperators, _
                                    ByRef FilterValue As Variant, _
                                    ByRef IgnoreValue As Variant, _
                                    ByRef Criteria As String) As Boolean

   Dim OperatorString As String
   Dim FilterValueString As String

   If (RelationalOperator And SQL_In) = 0 Then
      Exit Function
   End If

   If IsArray(FilterValue) Then
      FilterValueString = GetValueArrayString(FilterValue, FieldDataType, ",", IgnoreValue)
   ElseIf VarType(FilterValue) = vbString Then
      If FieldDataType = SQL_Text Then
         If Left(FilterValue, 1) = "'" Then ' Is already as SQL text in the FilterString
            FilterValueString = FilterValue
         Else
            FilterValueString = ConvertToSqlText(FilterValue, FieldDataType)
         End If
      Else
         FilterValueString = FilterValue ' Value is already in the listing as a string
      End If
   Else
      FilterValueString = ConvertToSqlText(FilterValue, FieldDataType)
   End If

   OperatorString = " In "
   If (RelationalOperator And SQL_Not) = SQL_Not Then
      OperatorString = " Not" & OperatorString
   End If

   If Len(FilterValueString) > 0 Then

      If RemoveNullFromInValueString(FilterValueString) Then
         Criteria = FieldName & " Is Null"
         If Len(FilterValueString) > 0 Then
            Criteria = Criteria & " Or " & FieldName & OperatorString & "(" & FilterValueString & ")"
         End If
      Else
         Criteria = FieldName & OperatorString & "(" & FilterValueString & ")"
      End If

   End If

   TryBuildInCriteria = True

End Function

Private Function TryBuildBetweenCriteria(ByRef FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                         ByRef RelationalOperator As SqlRelationalOperators, _
                                         ByRef FilterValue As Variant, _
                                         ByRef FilterValue2 As Variant, _
                                         ByRef IgnoreValue As Variant, _
                                         ByRef Criteria As String) As Boolean

   Dim Criteria1 As String
   Dim Criteria2 As String

   If (RelationalOperator And SQL_Between) = False Then
      TryBuildBetweenCriteria = False
      Exit Function
   End If

   If (RelationalOperator And SQL_Not) = SQL_Not Then 'Reverse condition
      Criteria1 = BuildCriteria(FieldName, FieldDataType, SQL_LessThan, FilterValue, , IgnoreValue, False)
      Criteria2 = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan, FilterValue2, , IgnoreValue, False)
      Criteria = Criteria1 & SqlAndConcatString & Criteria2
      TryBuildBetweenCriteria = True
      Exit Function
   End If

   If FieldDataType = SQL_Numeric Then
      If FilterValue2 Like "<=*" Then 'cut away
         FilterValue2 = Mid(FilterValue2, 3)
      ElseIf FilterValue2 Like "<*" Then
         FilterValue2 = Mid(FilterValue2, 2)
         Criteria1 = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan + SQL_Equal, FilterValue, , Null, False)
         Criteria2 = BuildCriteria(FieldName, FieldDataType, SQL_LessThan, FilterValue2, , Null, False)
         Criteria = Criteria1 & SqlAndConcatString & Criteria2
         TryBuildBetweenCriteria = True
         Exit Function
      End If
   End If

   If IsNull(FilterValue2) Or IsMissing(FilterValue2) Or ValuesAreEqual(FieldDataType, FilterValue2, IgnoreValue) Then
      RelationalOperator = SQL_GreaterThan + SQL_Equal
   ElseIf IsNull(FilterValue) Or ValuesAreEqual(FieldDataType, FilterValue, IgnoreValue) Then
      ' keep suffix: include the end value (whole day, following digits) as with both values
      RelationalOperator = SQL_LessThan + SQL_Equal + (RelationalOperator And SQL_Add_WildCardSuffix)
      FilterValue = FilterValue2
      FilterValue2 = GetCheckedIgnoreValue(IgnoreValue)
   ElseIf (FieldDataType And SQL_Date) = SQL_Date And (RelationalOperator And SQL_Add_WildCardSuffix) Then
      Criteria1 = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan + SQL_Equal, FilterValue, , Null, False)
      Criteria2 = BuildCriteria(FieldName, FieldDataType, SQL_LessThan + SQL_Equal + SQL_Add_WildCardSuffix, FilterValue2, , Null, False)
      Criteria = Criteria1 & SqlAndConcatString & Criteria2
      TryBuildBetweenCriteria = True
      Exit Function
   ElseIf (FieldDataType And SQL_Numeric) = SQL_Numeric And (RelationalOperator And SQL_Add_WildCardSuffix) Then
      Criteria1 = BuildCriteria(FieldName, FieldDataType, SQL_GreaterThan + SQL_Equal, FilterValue, , Null, False)
      Criteria2 = BuildCriteria(FieldName, FieldDataType, SQL_LessThan + SQL_Equal + SQL_Add_WildCardSuffix, FilterValue2, , Null, False)
      Criteria = Criteria1 & SqlAndConcatString & Criteria2
      TryBuildBetweenCriteria = True
      Exit Function
   Else
      Criteria = FieldName & " Between " & ConvertToSqlText(FilterValue, FieldDataType) & SqlAndConcatString & ConvertToSqlText(FilterValue2, FieldDataType)
      TryBuildBetweenCriteria = True
      Exit Function
   End If

End Function

Private Function GetCheckedIgnoreValue(ByVal IgnoreValue As Variant) As Variant
   If IsArray(IgnoreValue) Then
      GetCheckedIgnoreValue = IgnoreValue(LBound(IgnoreValue))
   Else
      GetCheckedIgnoreValue = IgnoreValue
   End If
End Function

Private Function NullFilterOrEmptyFilter(ByVal FieldName As String, ByVal FieldDataType As SqlFieldDataType, _
                                         ByVal RelationalOperator As SqlRelationalOperators, _
                                         ByVal Value As Variant, ByVal IgnoreValue As Variant, _
                                         ByRef NullFilterString As String, _
                                Optional ByVal DisableIgnoreNullValue As Boolean = False) As Boolean

   If IsObject(IgnoreValue) Then
   If IgnoreValue Is Nothing Then
      If IsNull(Value) Then
         If (RelationalOperator And SQL_Not) = SQL_Not Then
            NullFilterString = FieldName & " Is Not Null"
         Else
            NullFilterString = FieldName & " Is Null"
         End If
         NullFilterOrEmptyFilter = True
      Else
         NullFilterOrEmptyFilter = False
      End If
      Exit Function
   End If
   End If

   If IsNull(Value) Then
      If DisableIgnoreNullValue Then
         NullFilterString = FieldName & " Is Null"
      ElseIf Not ValuesAreEqual(FieldDataType, Value, IgnoreValue) Then
         NullFilterString = FieldName & " Is Null"
      End If
      NullFilterOrEmptyFilter = True
   ElseIf IsArray(Value) Then
      Dim CheckArray() As Variant
On Error Resume Next
      CheckArray = Value
      If Err.Number = 0 Then
      If (0 / 1) + (Not Not CheckArray) = 0 Then
         NullFilterOrEmptyFilter = True
         Exit Function
      End If
      Else
         Err.Clear
         Dim ArraySize As Long
         ArraySize = UBound(Value)
         If Err.Number <> 0 Then
            Err.Clear
            NullFilterOrEmptyFilter = True
            Exit Function
         End If
      End If
   Else
      NullFilterOrEmptyFilter = ValuesAreEqual(FieldDataType, Value, IgnoreValue)
   End If

   If (RelationalOperator And SQL_Not) = SQL_Not Then
         NullFilterString = Replace(NullFilterString, "Is Null", "Is Not Null")
   End If

End Function

Private Function ValuesAreEqual(ByVal FieldDataType As SqlFieldDataType, ByVal Value As Variant, ByVal Value2 As Variant) As Boolean

   If IsArray(Value2) Then
      ValuesAreEqual = ArrayContains(FieldDataType, Value2, Value)
   ElseIf IsNull(Value) Then
      ValuesAreEqual = IsNull(Value2)
   ElseIf IsNull(Value2) Then
      ValuesAreEqual = False
   Else
      Select Case FieldDataType
         Case SqlFieldDataType.SQL_Text
            ValuesAreEqual = (VBA.StrComp(Value, Value2, vbTextCompare) = 0)
         Case SqlFieldDataType.SQL_Numeric
            ValuesAreEqual = (CDbl(Value) = CDbl(Value2))
         Case SqlFieldDataType.SQL_Date
            ValuesAreEqual = (CDate(Value) = CDate(Value2))
         Case SqlFieldDataType.SQL_Boolean
            ValuesAreEqual = (CBool(Value) = CBool(Value2))
         Case Else
            ValuesAreEqual = (Value = Value2)
      End Select
   End If

End Function

Private Function ArrayContains(ByVal FieldDataType As SqlFieldDataType, ByVal ArrayToCheck As Variant, ByVal SearchValue As Variant) As Boolean

   Dim i As Long

   If IsNull(SearchValue) Then
      ArrayContains = ArrayContainsNull(ArrayToCheck)
      Exit Function
   End If

   For i = LBound(ArrayToCheck) To UBound(ArrayToCheck)
      If ValuesAreEqual(FieldDataType, ArrayToCheck(i), SearchValue) Then
         ArrayContains = True
         Exit Function
      End If
   Next

   ArrayContains = False

End Function

Private Function ArrayContainsNull(ByVal ArrayToCheck As Variant) As Boolean

   Dim i As Long

   For i = LBound(ArrayToCheck) To UBound(ArrayToCheck)
      If IsNull(ArrayToCheck(i)) Then
         ArrayContainsNull = True
         Exit Function
      End If
   Next

   ArrayContainsNull = False

End Function

Private Function GetValueArrayString(ByVal Value As Variant, ByVal FieldDataType As SqlFieldDataType, _
                                     ByVal Delimiter As String, ByVal IgnoreValue As Variant) As String

   Dim i As Long
   Dim s As String

   For i = LBound(Value) To UBound(Value)
      If IsArray(IgnoreValue) Then
         If ArrayContains(FieldDataType, IgnoreValue, Value(i)) Then
         Else
            s = s & Delimiter & ConvertToSqlText(Value(i), FieldDataType)
         End If
      Else
         If Value(i) = IgnoreValue Then
         ElseIf IsNull(Value(i)) And IsNull(IgnoreValue) Then
         Else
            s = s & Delimiter & ConvertToSqlText(Value(i), FieldDataType)
         End If
      End If
   Next
   If Len(s) > 0 And Len(Delimiter) > 0 Then
      s = Mid(s, Len(Delimiter) + 1)
   End If
   GetValueArrayString = s

End Function

Private Function RemoveNullFromInValueString(ByRef ValueString As String) As Boolean

   Const NullCheckString As String = ",Null,"
   Dim TestString As String

   TestString = "," & ValueString & ","

   If Not (InStr(1, TestString, NullCheckString) > 0) Then
      RemoveNullFromInValueString = False
      Exit Function
   End If

   TestString = Replace(TestString, NullCheckString, ",")

   If Len(TestString) > 1 Then
      ValueString = Mid(TestString, 2, Len(TestString) - 2)
   Else
      ValueString = vbNullString
   End If

   RemoveNullFromInValueString = True

End Function
