# Oplossingen bij de oefeningen

Dit bestand bevat de complete uitwerkingen van de onvolledige oefencodes uit `README.md`.

---

## Oplossing 1 - Welkom met leeftijdscontrole

```vba
Option Explicit

Sub Oefening1_WelkomMetControle()
    Dim naam As String
    Dim leeftijd As Long
    Dim leeftijdInput As String

    naam = InputBox("Wat is je naam?")
    leeftijdInput = InputBox("Hoe oud ben je?")
    If Not IsNumeric(leeftijdInput) Then
        MsgBox "Geef een geldig getal in voor leeftijd.", vbExclamation
        Exit Sub
    End If
    leeftijd = CLng(leeftijdInput)

    If leeftijd >= 17 Then
        MsgBox "Welkom " & naam & ", jij mag meedoen aan de gevorderde opdracht.", vbInformation
    Else
        MsgBox "Welkom " & naam & ", start met de basisopdracht.", vbInformation
    End If
End Sub
```

---

## Oplossing 2 - Gemiddelde tot laatste rij

```vba
Option Explicit

Sub Oefening2_GemiddeldeTotLaatsteRij()
    Dim i As Long
    Dim laatsteRij As Long
    Dim aantal As Long
    Dim som As Double
    Dim gemiddelde As Double

    som = 0
    aantal = 0
    laatsteRij = Cells(Rows.Count, 1).End(xlUp).Row

    For i = 2 To laatsteRij
        If IsNumeric(Cells(i, 1).Value) Then
            som = som + CDbl(Cells(i, 1).Value)
            aantal = aantal + 1
        End If
    Next i

    If aantal = 0 Then
        MsgBox "Geen numerieke punten gevonden in kolom A.", vbExclamation
        Exit Sub
    End If

    gemiddelde = som / aantal
    Range("B1").Value = gemiddelde

    If gemiddelde >= 5.5 Then
        Range("B1").Interior.Color = RGB(146, 208, 80)
    Else
        Range("B1").Interior.Color = RGB(255, 199, 206)
    End If
End Sub
```

---

## Oplossing 3 - Extra opschonen

```vba
Option Explicit

Sub Oefening3_ExtraOpschonen()
    Dim rij As Long
    Dim tekst As String

    rij = 1

    Do While Cells(rij, 1).Value <> ""
        tekst = Cells(rij, 1).Value
        tekst = Trim(tekst)
        tekst = UCase(tekst)
        tekst = Replace(tekst, "-", "")
        tekst = Replace(tekst, " ", "")

        Cells(rij, 2).Value = tekst
        rij = rij + 1
    Loop
End Sub
```

---

## Oplossing 4 - Word-template met titelopmaak

```vba
Option Explicit

Sub Oefening4_BasisTemplateWord()
    Dim doc As Document
    Dim rng As Range

    Set doc = ActiveDocument
    Set rng = doc.Range(0, 0)

    rng.Text = "Korte opdracht" & vbCrLf & _
               "Naam: ____________________" & vbCrLf & _
               "Datum: " & Format(Date, "dd-mm-yyyy")

    With doc.Paragraphs(1).Range
        .Font.Name = "Calibri"
        .Font.Size = 18
        .Font.Bold = True
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
    End With
End Sub
```

---

## Oplossing 5 - Categorie totalen met Dictionary

```vba
Option Explicit

Sub Oefening5_CategorieTotalen()
    Dim wsBron As Worksheet
    Dim wsRapport As Worksheet
    Dim laatsteRij As Long
    Dim i As Long
    Dim categorie As String
    Dim bedrag As Double
    Dim dict As Object
    Dim sleutel As Variant
    Dim rijRapport As Long

    Set wsBron = ActiveSheet
    laatsteRij = wsBron.Cells(wsBron.Rows.Count, 1).End(xlUp).Row
    Set dict = CreateObject("Scripting.Dictionary")

    For i = 2 To laatsteRij
        categorie = CStr(wsBron.Cells(i, 1).Value)
        bedrag = CDbl(wsBron.Cells(i, 2).Value)

        If dict.Exists(categorie) Then
            dict(categorie) = dict(categorie) + bedrag
        Else
            dict.Add categorie, bedrag
        End If
    Next i

    Set wsRapport = Worksheets.Add
    wsRapport.Name = "Rapport_Oefening"
    wsRapport.Range("A1").Value = "Categorie"
    wsRapport.Range("B1").Value = "Totaal"

    rijRapport = 2
    For Each sleutel In dict.Keys
        wsRapport.Cells(rijRapport, 1).Value = sleutel
        wsRapport.Cells(rijRapport, 2).Value = dict(sleutel)
        rijRapport = rijRapport + 1
    Next sleutel
End Sub
```
