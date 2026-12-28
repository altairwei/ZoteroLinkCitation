Attribute VB_Name = "ZoteroLinkCitation"
' An MS Word macro that links author-date or number style citations to their bibliography entry.
' altair_wei@outlook.com
' https://github.com/altairwei/ZoteroLinkCitation

Option Explicit

Type Citation
    BibPattern As String
    Start As Long
    End As Long
End Type

'-------------------------------------------------------------------
' VBA JSON Parser
' https://medium.com/swlh/excel-vba-parse-json-easily-c2213f4d8e7a
'-------------------------------------------------------------------

Private p&, token, dic

Private Sub DictSet(ByVal dictObj As Object, ByVal key As Variant, ByVal value As Variant)
    If Not dictObj.Exists(key) Then
        dictObj.Add key, value
    End If
End Sub

Private Function ParseJSON(json$, Optional key$ = "obj") As Object
    p = 1
    token = Tokenize(json)
    Set dic = CreateDict()
    If token(p) = "{" Then ParseObj key Else ParseArr key
    Set ParseJSON = dic
End Function

Private Function ParseObj(key$)
    Do: p = p + 1
        Select Case token(p)
            Case "]"
            Case "[":  ParseArr key
            Case "{"
                       If token(p + 1) = "}" Then
                           p = p + 1
                           DictSet dic, key, "null"
                       Else
                           ParseObj key
                       End If
                
            Case "}":  key = ReducePath(key): Exit Do
            Case ":":  key = key & "." & token(p - 1)
            Case ",":  key = ReducePath(key)
            Case Else: If token(p + 1) <> ":" Then DictSet dic, key, token(p)
        End Select
    Loop
End Function

Private Function ParseArr(key$)
    Dim e&
    Do: p = p + 1
        Select Case token(p)
            Case "}"
            Case "{":  ParseObj key & ArrayID(e)
            Case "[":  ParseArr key & ArrayID(e)
            Case "]":  Exit Do
            Case ":":  key = key & ArrayID(e)
            Case ",":  e = e + 1
            Case Else: DictSet dic, key & ArrayID(e), token(p)
        End Select
    Loop
End Function

Private Function Tokenize(s$)
    #If Mac Then
        Tokenize = TokenizeVBA(s)
    #Else
        Const Pattern = """(([^""\\]|\\.)*)""|[+\-]?(?:0|[1-9]\d*)(?:\.\d*)?(?:[eE][+\-]?\d+)?|\w+|[^\s""']+?"
        Tokenize = RExtract(s, Pattern, True)
    #End If
End Function

Private Function RExtract(s$, Pattern, Optional bGroup1Bias As Boolean, Optional bGlobal As Boolean = True)
  Dim c&, m, n
  Dim v()
  With CreateObject("VBScript.RegExp")
    .Global = bGlobal
    .MultiLine = False
    .IgnoreCase = True
    .Pattern = Pattern
    If .TEST(s) Then
      Set m = .Execute(s)
      ReDim v(1 To m.Count)
      For Each n In m
        c = c + 1
        v(c) = n.value
        If bGroup1Bias Then If Len(n.submatches(0)) Or n.value = """""" Then v(c) = n.submatches(0)
      Next
    End If
  End With
  RExtract = v
End Function

' Pure VBA JSON tokenizer for macOS compatibility (no VBScript.RegExp dependency)
Private Function TokenizeVBA(s$)
    Dim tokens() As String
    Dim tCount As Long
    Dim i As Long
    Dim sLen As Long
    Dim ch As String
    Dim strVal As String
    Dim numStr As String
    Dim word As String

    sLen = Len(s)
    tCount = 0
    ReDim tokens(1 To sLen + 1)

    i = 1
    Do While i <= sLen
        ch = Mid(s, i, 1)

        ' Skip whitespace
        If ch = " " Or ch = vbCr Or ch = vbLf Or ch = vbTab Then
            i = i + 1

        ' String literal
        ElseIf ch = """" Then
            strVal = ""
            i = i + 1
            Do While i <= sLen
                ch = Mid(s, i, 1)
                If ch = "\" Then
                    ' Keep escape sequences as-is (matching regex behavior)
                    strVal = strVal & ch
                    i = i + 1
                    If i <= sLen Then
                        strVal = strVal & Mid(s, i, 1)
                    End If
                ElseIf ch = """" Then
                    Exit Do
                Else
                    strVal = strVal & ch
                End If
                i = i + 1
            Loop
            i = i + 1
            tCount = tCount + 1
            tokens(tCount) = strVal

        ' Number (optionally with sign)
        ElseIf ch Like "[0-9]" Or _
               (ch = "-" And i + 1 <= sLen And Mid(s, i + 1, 1) Like "[0-9]") Or _
               (ch = "+" And i + 1 <= sLen And Mid(s, i + 1, 1) Like "[0-9]") Then
            numStr = ch
            i = i + 1
            Do While i <= sLen
                ch = Mid(s, i, 1)
                If ch Like "[0-9]" Or ch = "." Then
                    numStr = numStr & ch
                    i = i + 1
                ElseIf ch = "e" Or ch = "E" Then
                    numStr = numStr & ch
                    i = i + 1
                    ' Optional sign after exponent
                    If i <= sLen Then
                        ch = Mid(s, i, 1)
                        If ch = "+" Or ch = "-" Then
                            numStr = numStr & ch
                            i = i + 1
                        End If
                    End If
                Else
                    Exit Do
                End If
            Loop
            tCount = tCount + 1
            tokens(tCount) = numStr

        ' Word (true, false, null, identifiers)
        ElseIf ch Like "[A-Za-z_]" Then
            word = ch
            i = i + 1
            Do While i <= sLen
                ch = Mid(s, i, 1)
                If ch Like "[A-Za-z0-9_]" Then
                    word = word & ch
                    i = i + 1
                Else
                    Exit Do
                End If
            Loop
            tCount = tCount + 1
            tokens(tCount) = word

        ' Punctuation and other single characters
        Else
            tCount = tCount + 1
            tokens(tCount) = ch
            i = i + 1
        End If
    Loop

    If tCount > 0 Then
        ReDim Preserve tokens(1 To tCount)
    Else
        ReDim tokens(1 To 1)
        tokens(1) = ""
    End If

    TokenizeVBA = tokens
End Function

Private Function ArrayID$(e)
    ArrayID = "(" & e & ")"
End Function

Private Function ReducePath$(key$)
    If InStr(key, ".") Then ReducePath = Left(key, InStrRev(key, ".") - 1) Else ReducePath = key
End Function

Private Function CreateDict() As Object
    #If Mac Then
        Set CreateDict = New CustomDictionary
    #Else
        Set CreateDict = CreateObject("Scripting.Dictionary")
    #End If
End Function

Function GetFilteredValues(dic, match)
    Dim c&, i&, v, w
    v = dic.keys
    ReDim w(1 To dic.Count)
    For i = 0 To UBound(v)
        If v(i) Like match Then
            c = c + 1
            w(c) = dic.Item(v(i))
        End If
    Next
    ReDim Preserve w(1 To c)
    GetFilteredValues = w
End Function

Function GetFilteredTable(dic, cols)
    Dim c&, i&, j&, v, w, z
    v = dic.keys
    z = GetFilteredValues(dic, cols(0))
    ReDim w(1 To UBound(z), 1 To UBound(cols) + 1)
    For j = 1 To UBound(cols) + 1
         z = GetFilteredValues(dic, cols(j - 1))
         For i = 1 To UBound(z)
            w(i, j) = z(i)
         Next
    Next
    GetFilteredTable = w
End Function

'-------------------------------------------------------------------
' ZoteroLinkCitation Utilities
'-------------------------------------------------------------------

Private Sub QuickSort(arr As Variant, inLow As Long, inHigh As Long)
    Dim pivot As String
    Dim tmpSwap As Variant
    Dim low As Long
    Dim high As Long
    
    low = inLow
    high = inHigh
    pivot = arr((low + high) \ 2)
    
    While (low <= high)
        While (arr(low) < pivot And low < inHigh)
            low = low + 1
        Wend
        
        While (pivot < arr(high) And high > inLow)
            high = high - 1
        Wend
        
        If (low <= high) Then
            tmpSwap = arr(low)
            arr(low) = arr(high)
            arr(high) = tmpSwap
            low = low + 1
            high = high - 1
        End If
    Wend
    
    If (inLow < high) Then QuickSort arr, inLow, high
    If (low < inHigh) Then QuickSort arr, low, inHigh
End Sub

Private Function ExtractZoteroPrefData() As String
    Dim prop As Variant
    Dim dict As Object
    Set dict = CreateDict()

    For Each prop In ActiveDocument.CustomDocumentProperties
        If Left(prop.Name, 11) = "ZOTERO_PREF" Then
            dict.Item(prop.Name) = prop.Value
        End If
    Next prop
    
    Dim sortedKeys As Variant
    sortedKeys = dict.Keys
    Call QuickSort(sortedKeys, LBound(sortedKeys), UBound(sortedKeys))

    Dim concatenatedValues As String
    Dim key As Variant
    For Each key In sortedKeys
        concatenatedValues = concatenatedValues & dict.Item(key)
    Next key

    ExtractZoteroPrefData = concatenatedValues
End Function

' Extract an attribute value from the first matching XML tag (for macOS compatibility)
Private Function GetXmlTagAttribute(ByVal xml As String, ByVal tagName As String, ByVal attrName As String) As String
    Dim pos As Long
    pos = InStr(1, xml, "<" & tagName, vbTextCompare)
    If pos = 0 Then
        GetXmlTagAttribute = ""
        Exit Function
    End If

    Dim tagEnd As Long
    tagEnd = InStr(pos, xml, ">")
    If tagEnd = 0 Then
        GetXmlTagAttribute = ""
        Exit Function
    End If

    Dim tagContent As String
    tagContent = Mid(xml, pos, tagEnd - pos + 1)

    Dim attrPos As Long
    attrPos = InStr(1, tagContent, attrName & "=""", vbTextCompare)
    If attrPos = 0 Then
        GetXmlTagAttribute = ""
        Exit Function
    End If

    Dim valueStart As Long
    valueStart = attrPos + Len(attrName) + 2
    Dim valueEnd As Long
    valueEnd = InStr(valueStart, tagContent, """")
    If valueEnd = 0 Then
        GetXmlTagAttribute = ""
        Exit Function
    End If

    GetXmlTagAttribute = Mid(tagContent, valueStart, valueEnd - valueStart)
End Function

' Find a <pref> tag with a specific name attribute and return its value attribute (for macOS compatibility)
Private Function GetXmlPrefValue(ByVal xml As String, ByVal prefName As String) As String
    Dim searchPattern As String
    searchPattern = "name=""" & prefName & """"

    Dim pos As Long
    pos = 1
    Do
        pos = InStr(pos, xml, "<pref", vbTextCompare)
        If pos = 0 Then
            GetXmlPrefValue = ""
            Exit Function
        End If

        Dim tagEnd As Long
        tagEnd = InStr(pos, xml, ">")
        If tagEnd = 0 Then
            GetXmlPrefValue = ""
            Exit Function
        End If

        Dim tagContent As String
        tagContent = Mid(xml, pos, tagEnd - pos + 1)

        If InStr(1, tagContent, searchPattern, vbTextCompare) > 0 Then
            Dim attrPos As Long
            attrPos = InStr(1, tagContent, "value=""", vbTextCompare)
            If attrPos = 0 Then
                GetXmlPrefValue = ""
                Exit Function
            End If

            Dim valueStart As Long
            valueStart = attrPos + 7
            Dim valueEnd As Long
            valueEnd = InStr(valueStart, tagContent, """")
            If valueEnd = 0 Then
                GetXmlPrefValue = ""
                Exit Function
            End If

            GetXmlPrefValue = Mid(tagContent, valueStart, valueEnd - valueStart)
            Exit Function
        End If

        pos = tagEnd + 1
    Loop
End Function

Private Function GetZoteroPrefsFromXml(zoteroData As String) As Object
    Dim dict As Object
    Set dict = CreateDict()

    #If Mac Then
        dict.Item("data-version") = GetXmlTagAttribute(zoteroData, "data", "data-version")
        dict.Item("zotero-version") = GetXmlTagAttribute(zoteroData, "data", "zotero-version")
        dict.Item("session-id") = GetXmlTagAttribute(zoteroData, "session", "id")

        Dim styleIdFull As String
        styleIdFull = GetXmlTagAttribute(zoteroData, "style", "id")
        If Len(styleIdFull) > 0 Then
            Dim segments() As String
            segments = Split(styleIdFull, "/")
            dict.Item("style-id") = segments(UBound(segments))
            dict.Item("hasBibliography") = GetXmlTagAttribute(zoteroData, "style", "hasBibliography")
            dict.Item("bibliographyStyleHasBeenSet") = GetXmlTagAttribute(zoteroData, "style", "bibliographyStyleHasBeenSet")
        End If

        dict.Item("pref-fieldType") = GetXmlPrefValue(zoteroData, "fieldType")
    #Else
        Dim xmlDoc As Object
        Set xmlDoc = CreateObject("MSXML2.DOMDocument.6.0")

        xmlDoc.Async = False
        xmlDoc.LoadXML zoteroData

        If xmlDoc.ParseError.ErrorCode <> 0 Then
            MsgBox "XML Parse Error: " & xmlDoc.ParseError.Reason
            Set GetZoteroPrefsFromXml = dict
            Exit Function
        End If

        Dim dataElem As Object
        Set dataElem = xmlDoc.SelectSingleNode("//data")
        If Not dataElem Is Nothing Then
            dict.Item("data-version") = dataElem.getAttribute("data-version")
            dict.Item("zotero-version") = dataElem.getAttribute("zotero-version")
        End If

        Dim sessionElem As Object
        Set sessionElem = xmlDoc.SelectSingleNode("//session")
        If Not sessionElem Is Nothing Then
            dict.Item("session-id") = sessionElem.getAttribute("id")
        End If

        Dim styleElem As Object
        Set styleElem = xmlDoc.SelectSingleNode("//style")
        If Not styleElem Is Nothing Then
            Dim segments() As String
            segments = Split(styleElem.getAttribute("id"), "/")
            dict.Item("style-id") = segments(UBound(segments))
            dict.Item("hasBibliography") = styleElem.getAttribute("hasBibliography")
            dict.Item("bibliographyStyleHasBeenSet") = styleElem.getAttribute("bibliographyStyleHasBeenSet")
        End If

        Dim prefElem As Object
        Set prefElem = xmlDoc.SelectSingleNode("//prefs/pref[@name='fieldType']")
        If Not prefElem Is Nothing Then
            dict.Item("pref-fieldType") = prefElem.getAttribute("value")
        End If
    #End If

    Set GetZoteroPrefsFromXml = dict
End Function

Private Function GetZoteroPrefsFromJson(zoteroData As String) As Object
    Dim jsonObj As Object
    Set jsonObj = ParseJSON(Trim(zoteroData), "prefs")

    Dim dict As Object
    Set dict = CreateDict()

    dict.Item("data-version") = jsonObj.Item("prefs.dataVersion")
    dict.Item("zotero-version") = jsonObj.Item("prefs.zoteroVersion")
    dict.Item("session-id") = jsonObj.Item("prefs.sessionID")

    Dim segments() As String
    segments = Split(jsonObj.Item("prefs.style.styleID"), "/")
    dict.Item("style-id") = segments(UBound(segments))
    dict.Item("hasBibliography") = jsonObj.Item("prefs.style.hasBibliography")
    dict.Item("bibliographyStyleHasBeenSet") = jsonObj.Item("prefs.style.bibliographyStyleHasBeenSet")

    dict.Item("pref-fieldType") = jsonObj.Item("prefs.prefs.fieldType")

    Set GetZoteroPrefsFromJson = dict
End Function

Private Function GetZoteroPrefs() As Object
    Dim zoteroData As String
    zoteroData = ExtractZoteroPrefData()

    Dim firstChar As String
    firstChar = Left(Trim(zoteroData), 1)

    Select Case firstChar
        Case "<"
            Set GetZoteroPrefs = GetZoteroPrefsFromXml(zoteroData)
        Case "{", "["
            Set GetZoteroPrefs = GetZoteroPrefsFromJson(zoteroData)
        Case Else
            Err.Raise vbObjectError + 1, "GetZoteroPrefs", "Can not find Zotero Preference in this document."
    End Select

End Function

Private Function RemoveSpecifiedHtmlTags(inputString As String, tagsToRemove As Variant) As String
    Dim tag As Variant

    #If Mac Then
        Dim pos As Long, endPos As Long
        For Each tag In tagsToRemove
            ' Remove closing tags: </tag>
            inputString = Replace(inputString, "</" & tag & ">", "", Compare:=vbTextCompare)
            ' Remove simple opening tags: <tag>
            inputString = Replace(inputString, "<" & tag & ">", "", Compare:=vbTextCompare)
            ' Remove opening tags with attributes: <tag ...>
            Do
                pos = InStr(1, inputString, "<" & tag & " ", vbTextCompare)
                If pos = 0 Then Exit Do
                endPos = InStr(pos, inputString, ">")
                If endPos = 0 Then Exit Do
                inputString = Left(inputString, pos - 1) & Mid(inputString, endPos + 1)
            Loop
        Next tag
    #Else
        Dim regex As Object
        Set regex = CreateObject("VBScript.RegExp")

        For Each tag In tagsToRemove
            With regex
                .Global = True
                .IgnoreCase = True
                .Pattern = "</?" & tag & ".*?>"
                inputString = .Replace(inputString, "")
            End With
        Next tag
    #End If

    RemoveSpecifiedHtmlTags = inputString
End Function

Private Function RemoveHtmlTags(inputString As String) As String
    Dim tagsToRemove() As Variant
    tagsToRemove = Array("i", "sub", "sup")

    RemoveHtmlTags = RemoveSpecifiedHtmlTags(inputString, tagsToRemove)
End Function

Function SimpleHash(ByVal inputString As String) As String
    Dim i As Long
    Dim hashValue As Long

    For i = 1 To Len(inputString)
        hashValue = hashValue + (Asc(Mid(inputString, i, 1)) * i)
    Next i

    Dim modValue As Long
    modValue = 100
    hashValue = hashValue Mod modValue

    If hashValue < 0 Then
        hashValue = hashValue + modValue
    End If

    SimpleHash = Format$(hashValue, "000")
End Function

Private Function Hex32(ByVal value As Double) As String
    Dim digits As String
    Dim output As String
    Dim i As Integer
    Dim digit As Long

    digits = "0123456789ABCDEF"
    For i = 1 To 8
        digit = CLng(value - Int(value / 16#) * 16#)
        output = Mid$(digits, digit + 1, 1) & output
        value = Int(value / 16#)
    Next i
    Hex32 = output
End Function

' Hash the full Unicode title into 64 bits. The previous three-digit hash used
' Asc(), so different CJK titles of the same length could receive the same
' bookmark name and silently replace each other's link targets.
Private Function BookmarkHash(ByVal str As String) As String
    Dim h1 As Double, h2 As Double
    Dim i As Long, c As Long
    Const Modulus As Double = 4294967296#

    h1 = 5381#
    h2 = 2166136261#
    For i = 1 To Len(str)
        c = UnicodeCodeUnit(Mid$(str, i, 1))
        h1 = h1 * 131# + c
        h1 = h1 - Int(h1 / Modulus) * Modulus
        h2 = h2 * 65599# + c
        h2 = h2 - Int(h2 / Modulus) * Modulus
    Next i
    h2 = h2 + Len(str) * 7919#
    h2 = h2 - Int(h2 / Modulus) * Modulus

    BookmarkHash = Hex32(h1) & Hex32(h2)
End Function

Private Function ConvertToBookmarkName(ByVal str As String) As String
    Dim result As String
    Dim i As Integer

    ' Replace illegal characters
    result = Replace(str, " ", "_")
    For i = 1 To Len(result)
        ' Check each character and replace if not alphanumeric or underscore
        If Not (Mid(result, i, 1) Like "[A-Za-z0-9_]") Then
            Mid(result, i, 1) = "_"
        End If
    Next i

    ' Avoid starting with a digit
    If Left(result, 1) Like "[0-9]" Then
        result = "_" & result
    End If

    If Len(result) = 0 Then result = "_"

    ' Word bookmark names are limited to 40 characters. Keep a readable prefix
    ' and append a hash of the complete original title so distinct titles
    ' (including CJK-only titles) always get distinct bookmark names.
    If Len(result) > 23 Then result = Left$(result, 23)
    result = result & "_" & BookmarkHash(str)

    ConvertToBookmarkName = result
End Function

Private Sub AssertArrayLengthsEqual(array1 As Variant, array2 As Variant)
    If Not UBound(array1) - LBound(array1) = UBound(array2) - LBound(array2) Then
        MsgBox "Assertion Failed: The lengths of the two arrays are not equal.", vbCritical, "Assertion Failed"
        Err.Raise Number:=vbObjectError + 513, Description:="Array length assertion failed."
    End If
End Sub

Private Function ParseCSLCitationJson(ByVal code As String) As Object
    Dim jsonObj As Object
    Set jsonObj = ParseJSON(Trim(Replace(code, "ADDIN ZOTERO_ITEM CSL_CITATION", "")), "CSL")
    Set ParseCSLCitationJson = jsonObj
End Function

Function StyleExists(ByVal styleToTest As String, ByVal docToTest as Word.Document) As Boolean
    Dim testStyle as Word.Style
    On Error Resume Next
    Set testStyle = docToTest.Styles(styleToTest)
    StyleExists = Not testStyle Is Nothing
End Function

'-------------------------------------------------------------------
' Citation Style Handler
'-------------------------------------------------------------------

' Such as (Dweba et al., 2017; Hu et al., 2022; Moonjely et al., 2023)
Private Sub ExtractAuthorYearCitations(field As Field, ByRef citations() As Citation, _
        Optional onlyYear As Boolean = False, Optional multiRefCommaSep As Boolean = True)
    Dim targetRange As Range, charRange As Range
    Set targetRange = field.Result
    Set charRange = targetRange.Duplicate
    charRange.Collapse wdCollapseStart

    ReDim citations(0)
    Dim rangeIndex As Long
    rangeIndex = -1

    Dim inCitation As Boolean, nComma As Integer, beginYear As Boolean
    inCitation = False
    nComma = 0
    beginYear = False

    Dim json As Object
    Set json = ParseCSLCitationJson(field.Code)

    Dim startChar As Long, endChar As Long

    Dim i As Long
    For i = 1 To targetRange.Characters.Count
        charRange.Start = targetRange.Start + i - 1
        charRange.End = targetRange.Start + i

        ' Start of full author-year citation
        If charRange.Text = "(" And Not onlyYear Then
            inCitation = True
            startChar = charRange.Start + 1

        ' Start of year citation
        ElseIf charRange.Text Like "[0-9]" Then
            beginYear = True

            If onlyYear And Not inCitation Then
                inCitation = True
                startChar = charRange.Start
            EndIf

        ' Check multiple citations of same author
        ElseIf multiRefCommaSep And charRange.Text = "," Then
            nComma = nComma + 1
            If nComma > 1 And beginYear Then
                GoTo CreateCitationObject
            End If

        ' End of citation
        ElseIf charRange.Text = ";" Or charRange.Text = ")" Then
            beginYear = False
            If multiRefCommaSep Then nComma = 0

        CreateCitationObject:
            If inCitation Then
                endChar = charRange.Start

                rangeIndex = rangeIndex + 1
                If rangeIndex > UBound(citations) Then
                    ReDim Preserve citations(0 To rangeIndex)
                End If

                citations(rangeIndex).Start = startChar
                citations(rangeIndex).End = endChar
                citations(rangeIndex).BibPattern = RemoveHtmlTags( _
                    json.Item("CSL.citationItems(" & rangeIndex & ").itemData.title"))

                inCitation = False
            End If

            ' Skip space after delimiter
            If (charRange.Text = ";" Or charRange.Text = ",") And Not onlyYear Then
                i = i + 1
                startChar = endChar + 2
                inCitation = True
            End If

        End If
    Next i

    ' Resize the array to fit the number of found ranges
    If rangeIndex >= 0 Then
        ReDim Preserve citations(0 To rangeIndex)
    Else
        ReDim citations(-1 To -1)
    End If
End Sub

' Such as [1], [2], [3] etc.
Private Sub ExtractNumberInBrackets(field As Field, ByRef citations() As Citation, Optional bracket As String = "[]")
    Dim targetRange As Range, charRange As Range
    Set targetRange = field.Result
    Set charRange = targetRange.Duplicate
    charRange.Collapse wdCollapseStart

    ReDim citations(0)
    Dim rangeIndex As Long
    rangeIndex = -1

    Dim startBracket As String, endBracket As String
    startBracket = Left(bracket, 1)
    endBracket = Right(bracket, 1)

    Dim inBrackets As Boolean
    inBrackets = False

    Dim json As Object
    Set json = ParseCSLCitationJson(field.code)

    Dim startChar As Long, endChar As Long

    Dim i As Long
    For i = 1 To targetRange.Characters.Count
        charRange.Start = targetRange.Start + i - 1
        charRange.End = targetRange.Start + i

        If charRange.Text = startBracket Then
            inBrackets = True
            startChar = charRange.Start + 1 ' Start after the bracket
        ElseIf charRange.Text = endBracket And inBrackets Then
            If startChar < endChar Then
                rangeIndex = rangeIndex + 1
                If rangeIndex > UBound(citations) Then
                    ReDim Preserve citations(0 To rangeIndex)
                End If
                With citations(rangeIndex)
                    .Start = startChar
                    .End = endChar
                    .BibPattern = RemoveHtmlTags( _
                        json.Item("CSL.citationItems(" & rangeIndex & ").itemData.title"))
                End With
            End If
            inBrackets = False
        ElseIf inBrackets And IsNumeric(charRange.Text) Then
            endChar = charRange.End ' Update end if still in brackets and character is numeric
        End If
    Next i

    ' Resize the array to fit the number of found ranges
    If rangeIndex >= 0 Then
        ReDim Preserve citations(0 To rangeIndex)
    Else
        ReDim citations(-1 To -1)
    End If

End Sub

' AscW returns a signed 16-bit Integer in VBA. Normalize it to an unsigned
' code unit so fullwidth punctuation and dashes compare correctly.
Private Function UnicodeCodeUnit(ByVal ch As String) As Long
    UnicodeCodeUnit = CLng(AscW(ch)) And &HFFFF&
End Function

' Return True for the hyphen/dash characters used in numeric citation ranges.
' Numeric code points keep the source file ASCII-only for VBA import.
Private Function IsNumberRangeDash(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function

    Select Case UnicodeCodeUnit(ch)
        Case 45, 8208, 8209, 8210, 8211, 8212, 8213, 8722, 65115, 65293
            ' - hyphen-minus, non-breaking hyphen, figure/en/em/horizontal-bar dash,
            ' minus sign, small hyphen-minus, fullwidth hyphen-minus
            IsNumberRangeDash = True
    End Select
End Function

Private Function IsAsciiDigit(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    IsAsciiDigit = (UnicodeCodeUnit(ch) >= 48 And UnicodeCodeUnit(ch) <= 57)
End Function

Private Function IsAsciiLetter(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = UnicodeCodeUnit(ch)
    IsAsciiLetter = (c >= 65 And c <= 90) Or (c >= 97 And c <= 122)
End Function

Private Function IsDateWhitespace(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Select Case UnicodeCodeUnit(ch)
        Case 9, 10, 13, 32, 160, 12288
            IsDateWhitespace = True
    End Select
End Function

Private Sub AddCitationFromJson(ByRef citations() As Citation, ByRef rangeIndex As Long, _
        ByVal json As Object, ByVal itemIndex As Long, ByVal startChar As Long, ByVal endChar As Long)
    Dim key As String
    key = "CSL.citationItems(" & itemIndex & ").itemData.title"
    If Not json.Exists(key) Then
        Err.Raise vbObjectError + 1, "ExtractCitations", "Can not find citation CSL data"
    End If

    rangeIndex = rangeIndex + 1
    If rangeIndex > UBound(citations) Then
        ReDim Preserve citations(0 To rangeIndex)
    End If
    citations(rangeIndex).Start = startChar
    citations(rangeIndex).End = endChar
    citations(rangeIndex).BibPattern = RemoveHtmlTags(CStr(json.Item(key)))
End Sub

' GB/T 7714-2025 author-date uses fullwidth punctuation, for example:
'   (author, 2020a, 2021; another author, no date) using fullwidth punctuation.
' One group can contain several items when the same author's years are collapsed.
' Link each year/date token separately so every item gets its own hyperlink.
Private Sub ExtractAuthorDate2025Citations(field As Field, ByRef citations() As Citation)
    Dim targetRange As Range
    Set targetRange = field.Result

    Dim resultText As String
    resultText = targetRange.Text

    Dim json As Object
    Set json = ParseCSLCitationJson(field.Code)

    ReDim citations(0)
    Dim rangeIndex As Long, itemIndex As Long
    rangeIndex = -1
    itemIndex = 0

    ' Use only the text inside the citation parentheses. ASCII punctuation is
    ' accepted as a fallback for documents edited with an older style output.
    Dim openPos As Long, closePos As Long
    openPos = InStr(1, resultText, ChrW(65288)) ' fullwidth left parenthesis
    If openPos = 0 Then openPos = InStr(1, resultText, "(")

    If openPos > 0 Then
        If Mid$(resultText, openPos, 1) = ChrW$(65288) Then
            closePos = InStr(openPos + 1, resultText, ChrW(65289))
        Else
            closePos = InStr(openPos + 1, resultText, ")")
        End If
    End If

    Dim contentStart As Long, contentEnd As Long
    If openPos > 0 And closePos > openPos Then
        contentStart = openPos + 1
        contentEnd = closePos - 1
    Else
        contentStart = 1
        contentEnd = Len(resultText)
    End If

    If contentEnd < contentStart Then
        ReDim citations(-1 To -1)
        Exit Sub
    End If

    Dim groupStart As Long, groupEnd As Long, p As Long
    Dim dateSep As Long, dateStart As Long, dateEnd As Long
    Dim i As Long, tokenStart As Long, tokenEnd As Long
    Dim ch As String, code As Long
    groupStart = contentStart

    ' Include one extra iteration to finish the group at contentEnd.
    For p = contentStart To contentEnd + 1
        If p <= contentEnd Then
            code = UnicodeCodeUnit(Mid$(resultText, p, 1))
        Else
            code = 0
        End If

        If p > contentEnd Or code = 65307 Or code = 59 Then ' fullwidth/ASCII semicolon
            groupEnd = p - 1

            If groupEnd >= groupStart Then
                ' A group is "author, date1, date2" with a fullwidth first comma.
                ' Find the first date separator.
                dateSep = InStr(groupStart, resultText, ChrW(65292))
                If dateSep = 0 Or dateSep > groupEnd Then
                    dateSep = InStr(groupStart, resultText, ",")
                End If

                If dateSep >= groupStart And dateSep <= groupEnd Then
                    dateStart = dateSep + 1
                Else
                    ' No author part (or an unexpected layout): parse the whole group.
                    dateStart = groupStart
                End If
                dateEnd = groupEnd
                i = dateStart

                Do While i <= dateEnd
                    ch = Mid$(resultText, i, 1)
                    code = UnicodeCodeUnit(ch)

                    If code = 44 Or code = 65292 Or IsDateWhitespace(ch) Then
                        ' Skip separators and padding before the next date token.
                        i = i + 1
                    ElseIf IsAsciiDigit(ch) Then
                        ' A year, optionally with a disambiguation suffix (2020a)
                        ' and/or a date-range end (for example 2020-2021).
                        tokenStart = i
                        Do While i <= dateEnd And IsAsciiDigit(Mid$(resultText, i, 1))
                            i = i + 1
                        Loop
                        Do While i <= dateEnd And IsAsciiLetter(Mid$(resultText, i, 1))
                            i = i + 1
                        Loop
                        If i <= dateEnd And IsNumberRangeDash(Mid$(resultText, i, 1)) Then
                            If i + 1 <= dateEnd And IsAsciiDigit(Mid$(resultText, i + 1, 1)) Then
                                i = i + 1
                                Do While i <= dateEnd And IsAsciiDigit(Mid$(resultText, i, 1))
                                    i = i + 1
                                Loop
                                Do While i <= dateEnd And IsAsciiLetter(Mid$(resultText, i, 1))
                                    i = i + 1
                                Loop
                            End If
                        End If
                        tokenEnd = i - 1

                        Call AddCitationFromJson(citations, rangeIndex, json, itemIndex, _
                            targetRange.Start + tokenStart - 1, targetRange.Start + tokenEnd)
                        itemIndex = itemIndex + 1
                    Else
                        ' Localized no-date text (for example "n.d." in English)
                        ' and bracketed dates are kept together as one token.
                        tokenStart = i
                        Do While i <= dateEnd
                            code = UnicodeCodeUnit(Mid$(resultText, i, 1))
                            If code = 44 Or code = 65292 Then Exit Do
                            i = i + 1
                        Loop
                        tokenEnd = i - 1
                        Do While tokenEnd >= tokenStart And IsDateWhitespace(Mid$(resultText, tokenEnd, 1))
                            tokenEnd = tokenEnd - 1
                        Loop
                        Do While tokenStart <= tokenEnd And IsDateWhitespace(Mid$(resultText, tokenStart, 1))
                            tokenStart = tokenStart + 1
                        Loop

                        If tokenEnd >= tokenStart Then
                            Call AddCitationFromJson(citations, rangeIndex, json, itemIndex, _
                                targetRange.Start + tokenStart - 1, targetRange.Start + tokenEnd)
                            itemIndex = itemIndex + 1
                        End If
                    End If
                Loop
            End If

            groupStart = p + 1
        End If
    Next p

    If rangeIndex >= 0 Then
        ReDim Preserve citations(0 To rangeIndex)
    Else
        ReDim citations(-1 To -1)
    End If
End Sub

' Such as [47,98,100-102] or [1-3] or [1-3,5] with typographic dashes.
Private Sub ExtractSerialNumberCitations(field As Field, ByRef citations() As Citation, Optional border = "")
    Dim targetRange As Range, charRange As Range
    Set targetRange = field.Result
    Set charRange = targetRange.Duplicate
    charRange.Collapse wdCollapseStart

    ReDim citations(0)
    Dim rangeIndex As Long, citOrder As Long
    rangeIndex = -1
    citOrder = -1

    Dim startBorder As String, endBorder As String
    startBorder = Left(border, 1)
    endBorder = Right(border, 1)

    Dim inCitation As Boolean
    inCitation = False

    Dim lastNum As Long
    lastNum = 0

    Dim json As Object
    Set json = ParseCSLCitationJson(field.Code)

    Dim startChar As Long, endChar As Long

    Dim currentChar As String
    Dim citationText As String

    Dim i As Long, RL As Long
    RL = targetRange.Characters.Count

    ' Add a pseudo-border to the citation text without borders
    If Len(endBorder) = 0 Then
        RL = RL + 1
        endBorder = "]"
    EndIf

    For i = 1 To RL
        charRange.Start = targetRange.Start + i - 1
        charRange.End = targetRange.Start + i

        If i <= targetRange.Characters.Count Then
            currentChar = charRange.Text
        Else
            ' Point to the psuedo-border
            currentChar = endBorder
        EndIf

        If currentChar Like "[0-9]" And Not inCitation Then
            inCitation = True
            startChar = charRange.Start
            citationText = currentChar

        ElseIf currentChar = "," Or currentChar = endBorder Or IsNumberRangeDash(currentChar) Then

            If IsNumberRangeDash(currentChar) Then
                lastNum = CLng(citationText)
            End If

            If inCitation Then
                endChar = charRange.Start

                rangeIndex = rangeIndex + 1
                If rangeIndex > UBound(citations) Then
                    ReDim Preserve citations(0 To rangeIndex)
                End If

                If (currentChar = "," Or currentChar = endBorder) And lastNum > 0 Then
                    citOrder = citOrder + CLng(citationText) - lastNum
                Else
                    citOrder = citOrder + 1
                End If

                citations(rangeIndex).Start = startChar
                citations(rangeIndex).End = endChar
                citations(rangeIndex).BibPattern = RemoveHtmlTags( _
                    json.Item("CSL.citationItems(" & citOrder & ").itemData.title"))

                If Len(citations(rangeIndex).BibPattern) = 0 Then
                    Err.Raise vbObjectError + 1, "ExtractCitations", "Can not find citation CSL data"
                EndIf

                inCitation = False
            End If

            If currentChar = "," Or currentChar = endBorder Then
                lastNum = 0
            End If

        ElseIf inCitation Then
            citationText = citationText & currentChar

        End If

    Next i

    If rangeIndex >= 0 Then
        ReDim Preserve citations(0 To rangeIndex)
    Else
        ReDim citations(-1 To -1)
    End If
End Sub

'-------------------------------------------------------------------
' Supported Citation Styles
'-------------------------------------------------------------------

Private Function isSupportedStyle(ByVal style As String) As Boolean
    Dim predefinedList As String
    predefinedList = "|" & _
        "molecular-plant|ieee|apa|vancouver|american-chemical-society|" & _
        "american-medical-association|nature|american-political-science-association|" & _
        "american-sociological-association|chicago-author-date|bmc-medicine|" & _
        "china-national-standard-gb-t-7714-2025-numeric|" & _
        "china-national-standard-gb-t-7714-2025-author-date|" & _
        "china-national-standard-gb-t-7714-2015-numeric|" & _
        "china-national-standard-gb-t-7714-2015-author-date|" & _
        "harvard-cite-them-right|elsevier-harvard|modern-language-association|" & _
        "multidisciplinary-digital-publishing-institute|" & _
        "acm-sig-proceedings|acm-sig-proceedings-long-author-list|" & _
        "the-geological-society-of-america|"
    style = "|" & style & "|"
    isSupportedStyle = InStr(1, predefinedList, style, vbTextCompare) > 0
End Function

Private Sub ExtractCitations(field As Field, ByRef citations() As Citation, style As String)
    Select Case style
        Case "molecular-plant", "chicago-author-date", "modern-language-association"
            Call ExtractAuthorYearCitations(field, citations, onlyYear:=False, multiRefCommaSep:=False)

        Case "china-national-standard-gb-t-7714-2025-author-date"
            Call ExtractAuthorDate2025Citations(field, citations)

        Case "apa", "china-national-standard-gb-t-7714-2015-author-date", _
             "american-political-science-association", "american-sociological-association", _
             "harvard-cite-them-right", "the-geological-society-of-america"
            Call ExtractAuthorYearCitations(field, citations, onlyYear:=True, multiRefCommaSep:=True)

        Case "elsevier-harvard"
            Call ExtractAuthorYearCitations(field, citations, onlyYear:=False, multiRefCommaSep:=True)

        Case "ieee"
            Call ExtractNumberInBrackets(field, citations, "[]")

        Case "vancouver"
            Call ExtractSerialNumberCitations(field, citations, "()")

        Case "china-national-standard-gb-t-7714-2015-numeric", _
             "china-national-standard-gb-t-7714-2025-numeric", "bmc-medicine", _
             "multidisciplinary-digital-publishing-institute", _
             "acm-sig-proceedings-long-author-list", "acm-sig-proceedings"
            Call ExtractSerialNumberCitations(field, citations, "[]")

        Case "american-chemical-society", "american-medical-association", "nature"
            Call ExtractSerialNumberCitations(field, citations, "")

        Case Else
            Err.Raise vbObjectError + 1, "ExtractCitations", "Citation style not recognized"
    End Select
End Sub

'-------------------------------------------------------------------
' ZoteroLinkCitation Macro
'-------------------------------------------------------------------

' Collect fields from the main text, footnotes and endnotes.
' ActiveDocument.Fields only returns the fields of the main text story.
Private Function GetAllFields() As Collection
    Dim result As New Collection
    Dim stories As Variant, st As Variant
    Dim sr As Range, fld As Field

    stories = Array(wdMainTextStory, wdFootnotesStory, wdEndnotesStory)
    For Each st In stories
        Set sr = Nothing
        On Error Resume Next
        Set sr = ActiveDocument.StoryRanges(CLng(st))
        On Error GoTo 0
        If Not sr Is Nothing Then
            For Each fld In sr.Fields
                result.Add fld
            Next fld
        End If
    Next st

    Set GetAllFields = result
End Function

Public Sub ZoteroLinkCitationWithinSelection()
    If Selection.Fields.Count > 0 Then
        Dim originalRng As Range
        Set originalRng = Selection.Range

        Application.ScreenUpdating = False

        Dim targetFields As New Collection
        Dim fld As Field

        For Each fld In Selection.Fields
            targetFields.Add fld
        Next fld

        Call ZoteroLinkCitation(targetFields, False, False)

        ' Restore the original selection
        ActiveWindow.ScrollIntoView originalRng, True
        originalRng.Select

        Application.ScreenUpdating = True
    End If
End Sub

Public Sub ZoteroLinkCitationAll()
    Dim originalRng As Range
    Set originalRng = Selection.Range

    Dim debugging As Boolean
    debugging = (MsgBox("Do you want run in debug mode?", vbYesNo + vbQuestion, "Debug?") = vbYes)

    ' Disable screen updating for performance
    Application.ScreenUpdating = False

    Call ZoteroLinkCitation(GetAllFields(), debugging)

    ' Restore the original selection
    ActiveWindow.ScrollIntoView originalRng, True
    originalRng.Select

    ' Re-enable screen updating
    Application.ScreenUpdating = True
    Exit Sub
End Sub

Public Sub ZoteroLinkCitationAllNoPrompt()
    Dim originalRng As Range
    Set originalRng = Selection.Range

    Application.ScreenUpdating = False

    Call ZoteroLinkCitation(GetAllFields(), False, False)

    ActiveWindow.ScrollIntoView originalRng, True
    originalRng.Select

    Application.ScreenUpdating = True
End Sub

Private Sub ZoteroLinkCitation(targetFields, Optional debugging As Boolean = False, Optional notify As Boolean = True)
    ' Do not support Bookmark-type citations
    Dim prefs As Object
    Set prefs = GetZoteroPrefs()
    If Not prefs.Item("pref-fieldType") = "Field" Then
        MsgBox "Only support 'Fields' type citations" & vbCrLf & vbCrLf & _
            "Click on Document Preferences in Word, then expand the Advanced Options section. " & _
            "This will allow you to verify whether the 'Store citation as bookmarks' option was accidentally enabled.", _
            vbCritical, "Error"
        Exit Sub
    End If

    Dim styleId As String
    styleId = prefs.Item("style-id")
    If Not isSupportedStyle(styleId) Then
        MsgBox "The current citation style is not yet supported: " & styleId, vbCritical, "Error"
        Exit Sub
    End If

    ' Linking edits bookmark targets inside the Zotero fields. Running the macro
    ' again on an already-linked document can invalidate those targets, so refuse
    ' before making any changes and let the user work from a clean copy.
    Dim existingHp As Hyperlink
    For Each existingHp In ActiveDocument.Hyperlinks
        If Len(existingHp.SubAddress) > 0 Then
            ' Word also lists automatic table-of-contents links here. Only
            ' non-TOC internal links indicate that citation links already exist.
            If InStr(1, existingHp.SubAddress, "_RefToc", vbTextCompare) <> 1 And _
               InStr(1, existingHp.SubAddress, "_Toc", vbTextCompare) <> 1 Then
                MsgBox "This document already contains internal hyperlinks." & vbCrLf & vbCrLf & _
                    "To protect existing links, the macro made no changes. " & _
                    "Please run it on an unlinked copy of the document. " & _
                    "If a previous run left broken links, restore a backup first.", _
                    vbExclamation, "No changes made"
                Exit Sub
            End If
        End If
    Next existingHp

    Dim userTextStyle As String

    If notify Then
        Dim resp As String
        resp = InputBox(title := "Set an MS Word style for hyperlinks?", _
                        prompt := "If you want to set a certain style for hyperlinks," & _
                                    " enter the name of that style below.")
        If StyleExists(resp, ActiveDocument) Then userTextStyle = resp
    End If

    Dim i As Long
    Dim bibField As Field
    Set bibField = Nothing

    ' Find the Zotero bibliography field
    For i = ActiveDocument.Fields.Count To 1 Step -1
        If ActiveDocument.Fields(i).Type = wdFieldAddin Then
            If InStr(ActiveDocument.Fields(i).Code, "ADDIN ZOTERO_BIBL") > 0 Then
                Set bibField = ActiveDocument.Fields(i)
                Exit For
            EndIf
        End If
    Next i

    If bibField Is Nothing Then
        Err.Raise vbObjectError + 513, , "Can not find Zotero bibliography field."
    End If

    ' Iterate through all fields in the document
    Dim aField As Field, iCount As Integer
    For Each aField In targetFields
        ' Check if the field is a Zotero citation
        If aField.Type = wdFieldAddin Then
            If InStr(aField.Code, "ADDIN ZOTERO_ITEM") > 0 Then

                If debugging Then
                    ' Focus to next field
                    Application.ScreenUpdating = True
                    ActiveWindow.ScrollIntoView aField.Result, True
                    aField.Result.Select

                    ' Update the document
                    DoEvents

                    If MsgBox("Processed " & iCount & " citations, and found the next group:" & vbCrLf & vbCrLf & _ 
                                aField.Result.Text & vbCrLf & vbCrLf & "Do you want to continue?", _
                                vbYesNo + vbQuestion, "Continue?") = vbNo Then
                        Exit For
                    End If

                    Application.ScreenUpdating = False
                End If

                Dim cit As Citation, cits() As Citation
                Call ExtractCitations(aField, cits, styleId)

                ' Locate all citations in the field
                Dim tempBookmarkName As String
                For i = 0 To UBound(cits)
                    cit = cits(i)
                    Dim rng As Range
                    ' Preserve the citation's story when using footnote or endnote positions.
                    Set rng = aField.Result.Duplicate
                    rng.SetRange cit.Start, cit.End
                    tempBookmarkName = "ZoteroLinkCitationTempBookmark" & i
                    ActiveDocument.Bookmarks.Add Name:=tempBookmarkName, Range:=rng
                Next i

                ' Link citations to bibliography
                For i = 0 To UBound(cits)
                    cit = cits(i)

                    Dim title As String
                    title = cit.BibPattern

                    ' Create a sanitized anchor name from the title
                    Dim titleAnchor As String
                    titleAnchor = ConvertToBookmarkName(title)

                    ' Get the range of Zotero bibliography
                    Dim rngBibliography As Range
                    Set rngBibliography = bibField.Result

                    With rngBibliography.Find
                        .ClearFormatting
                        .Text = Left(title, 255)
                        .Forward = True
                        ' .MatchPhrase = True
                        .Wrap = wdFindStop ' Stop when reaching the end of the range
                        .Format = False
                        .MatchCase = False
                        .MatchWholeWord = False
                        .MatchWildcards = False
                        .Execute
                    End With

                    ' Check if the text was found
                    If rngBibliography.Find.Found Then
                        ' Bookmark the matched title, not its whole paragraph. A paragraph
                        ' range can include hidden field codes or touch a field-result
                        ' boundary, which makes Word expand the bookmark to the entire
                        ' bibliography field (notably for author-date first/last entries).
                        Dim rngFound As Range
                        Set rngFound = rngBibliography.Duplicate
                        ' Leave one character at each end so the range is strictly
                        ' inside the field result, even for the first/last entry.
                        If rngFound.End - rngFound.Start > 2 Then
                            rngFound.Start = rngFound.Start + 1
                            rngFound.End = rngFound.End - 1
                        End If
                        ActiveDocument.Bookmarks.Add Range:=rngFound, Name:=titleAnchor
                    Else
                        If notify Then
                            If MsgBox("Not found in bibliography:" & vbCrLf & title & vbCrLf & vbCrLf & _
                                        "Do you want to continue with the next Zotero citation?", _
                                            vbYesNo + vbCritical, "Error") = vbNo Then
                                GoTo ExitTheMacro
                            Else
                                GoTo SkipToNextCitation
                            End If
                        Else
                            GoTo SkipToNextCitation
                        End If
                    End If

                    ' Create hyperlink according to temporary bookmark
                    Dim hp As Hyperlink
                    Set hp = ActiveDocument.Hyperlinks.Add( _
                        Anchor:=ActiveDocument.Bookmarks("ZoteroLinkCitationTempBookmark" & i).Range, _
                        SubAddress:=titleAnchor, ScreenTip:="")

                    ' Apply a user-selected style if provided. Otherwise override the
                    ' Hyperlink style's blue font with black while keeping its underline.
                    If userTextStyle <> "" Then
                        hp.Range.style = ActiveDocument.Styles(userTextStyle)
                    Else
                        hp.Range.Font.Color = wdColorBlack
                    End If

                    iCount = iCount + 1

                SkipToNextCitation:
                    ActiveDocument.Bookmarks("ZoteroLinkCitationTempBookmark" & i).Delete

                Next i

            End If
        End If
    Next aField

ExitTheMacro:

    If notify Then MsgBox "Linked " & iCount & " Zotero citations.", vbInformation, "Finish"

End Sub
