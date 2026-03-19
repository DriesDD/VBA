# VBA - 5 voorbeelden voor Word/Excel 2017

Deze voorbeelden zijn bedoeld voor 17-jarige programmeurs die al logisch kunnen denken in code, maar nog nieuw zijn in Visual Basic for Applications (VBA).

Volgorde: van makkelijk naar moeilijk.

## Hoe gebruik je deze voorbeelden?

1. Open Word 2017 of Excel 2017.
2. Druk op `Alt + F11` om de VBA-editor te openen.
3. Kies **Insert > Module**.
4. Plak de code van een voorbeeld in de module.
5. Run de macro met `F5` (of via het menu in Office).

Extra:
- Na elk voorbeeld staat een oefening met onvolledige code.
- De uitwerkingen staan in `OPLOSSINGEN.md`.

---

## 1) Excel (makkelijk): Welkomstbericht met variabelen

**Wat leer je?**
- Een macro starten met `Sub ... End Sub`
- Variabelen declareren
- Tekst combineren
- `MsgBox` gebruiken

```vba
Option Explicit

Sub WelkomLeerling()
    Dim naam As String
    Dim leeftijd As Long
    Dim leeftijdInput As String
    Dim bericht As String

    naam = InputBox("Wat is je naam?")
    leeftijdInput = InputBox("Hoe oud ben je?")
    If Not IsNumeric(leeftijdInput) Then
        MsgBox "Geef een geldig getal in voor leeftijd.", vbExclamation
        Exit Sub
    End If
    leeftijd = CLng(leeftijdInput)

    bericht = "Welkom, " & naam & "!" & vbCrLf & _
              "Je bent " & leeftijd & " jaar oud."

    MsgBox bericht, vbInformation, "Eerste VBA macro"
End Sub
```

### Oefening 1 (onvolledige code)

Doel: toon een ander bericht voor leerlingen van 17+.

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
        ' TODO: toon hier een bericht voor jongere leerlingen
    End If
End Sub
```

**Idee voor uitbreiding**
- Voeg een `If` toe die controleert of iemand 17 is.

---

## 2) Excel (makkelijk -> gemiddeld): Gemiddelde berekenen en resultaat kleuren

**Wat leer je?**
- Werken met cellen en ranges
- Een `For`-loop
- Rekenwerk met getallen
- Voorwaardelijke opmaak via code

**Situatie**
- In cel `A1` staat de koptekst `Punten`.
- In `A2:A11` staan de 10 punten.
- De macro berekent het gemiddelde en zet dit in `B1`.

```vba
Option Explicit

Sub BerekenGemiddelde()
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
    Range("B1").NumberFormat = "0.00"

    If gemiddelde >= 5.5 Then
        Range("B1").Interior.Color = RGB(146, 208, 80) ' groen
    Else
        Range("B1").Interior.Color = RGB(255, 199, 206) ' rood
    End If
End Sub
```

### Oefening 2 (onvolledige code)

Doel: bereken een gemiddelde over een variabel aantal rijen.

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
    ' TODO: bepaal hier de laatste ingevulde rij in kolom A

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

    ' TODO: kleur B1 groen als gemiddelde >= 5.5, anders rood
End Sub
```

**Idee voor uitbreiding**
- Laat de macro automatisch stoppen bij de laatste ingevulde rij in kolom A.

---

## 3) Excel (gemiddeld): Data opschonen in een kolom

**Wat leer je?**
- `Do While` met dynamische lengte
- String-functies (`Trim`, `UCase`, `Replace`)
- Praktische data cleaning

**Situatie**
- In kolom `A` staat rommelige tekst (spaties, kleine letters, streepjes).
- De macro maakt er nette codes van in kolom `B`.

```vba
Option Explicit

Sub SchoonDataOp()
    Dim rij As Long
    Dim tekst As String

    rij = 1

    Do While Cells(rij, 1).Value <> ""
        tekst = Cells(rij, 1).Value
        tekst = Trim(tekst)            ' spaties voor/achter weg
        tekst = UCase(tekst)           ' alles in hoofdletters
        tekst = Replace(tekst, "-", "") ' streepjes verwijderen

        Cells(rij, 2).Value = tekst
        rij = rij + 1
    Loop

    MsgBox "Data opgeschoond tot rij " & (rij - 1), vbInformation
End Sub
```

### Oefening 3 (onvolledige code)

Doel: schoon data op, en vervang ook spaties midden in de tekst.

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
        ' TODO: verwijder hier streepjes
        ' TODO: verwijder hier ook alle spaties binnen de tekst

        Cells(rij, 2).Value = tekst
        rij = rij + 1
    Loop
End Sub
```

**Idee voor uitbreiding**
- Verwijder ook dubbele records met een extra controle.

---

## 4) Word (gemiddeld -> moeilijk): Automatisch een verslag opmaken

**Wat leer je?**
- Word objectmodel gebruiken
- Tekst invoegen in een document
- Lettertype, grootte en uitlijning aanpassen
- Datums toevoegen

```vba
Option Explicit

Sub MaakVerslagTemplate()
    Dim doc As Document
    Dim rng As Range

    Set doc = ActiveDocument
    Set rng = doc.Range(0, 0)

    rng.Text = "Projectverslag" & vbCrLf & _
               "Naam: ____________________" & vbCrLf & _
               "Klas: ____________________" & vbCrLf & _
               "Datum: " & Format(Date, "dd-mm-yyyy") & vbCrLf & vbCrLf & _
               "Inleiding" & vbCrLf & _
               "Schrijf hier je inleiding..." & vbCrLf & vbCrLf & _
               "Conclusie" & vbCrLf & _
               "Schrijf hier je conclusie..."

    With doc.Paragraphs(1).Range
        .Font.Name = "Calibri"
        .Font.Size = 20
        .Font.Bold = True
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
    End With

    With doc.Range
        .Font.Name = "Calibri"
        .Font.Size = 11
    End With

    MsgBox "Verslagtemplate is aangemaakt.", vbInformation
End Sub
```

### Oefening 4 (onvolledige code)

Doel: maak een eenvoudige Word-template en formatteer de titel.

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
        ' TODO: zet de titel vet
        ' TODO: centreer de titel
    End With
End Sub
```

**Idee voor uitbreiding**
- Voeg automatisch paginanummers toe.

---

## 5) Excel (moeilijk): Rapport per categorie + grafiek genereren

**Wat leer je?**
- Gegevens doorlopen met `For`
- `Dictionary` gebruiken (vergelijkbaar met map/hashmap)
- Nieuwe worksheet maken
- Grafiek automatisch genereren

**Situatie**
- Kolom `A`: categorie (bijv. Games, Boeken, Muziek)
- Kolom `B`: bedrag
- De macro telt totalen per categorie op in een nieuw blad `Rapport`.

```vba
Option Explicit

Sub MaakCategorieRapport()
    Dim wsBron As Worksheet
    Dim wsRapport As Worksheet
    Dim laatsteRij As Long
    Dim i As Long
    Dim categorie As String
    Dim bedrag As Double
    Dim dict As Object
    Dim sleutel As Variant
    Dim rijRapport As Long
    Dim chartObj As ChartObject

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

    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets("Rapport").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    Set wsRapport = Worksheets.Add
    wsRapport.Name = "Rapport"
    wsRapport.Range("A1").Value = "Categorie"
    wsRapport.Range("B1").Value = "Totaal"

    rijRapport = 2
    For Each sleutel In dict.Keys
        wsRapport.Cells(rijRapport, 1).Value = sleutel
        wsRapport.Cells(rijRapport, 2).Value = dict(sleutel)
        rijRapport = rijRapport + 1
    Next sleutel

    wsRapport.Range("A1:B1").Font.Bold = True
    wsRapport.Columns("A:B").AutoFit

    Set chartObj = wsRapport.ChartObjects.Add(Left:=250, Top:=20, Width:=500, Height:=300)
    chartObj.Chart.SetSourceData Source:=wsRapport.Range("A1:B" & (rijRapport - 1))
    chartObj.Chart.ChartType = xlColumnClustered
    chartObj.Chart.ChartTitle.Text = "Totaalbedrag per categorie"

    MsgBox "Rapport en grafiek aangemaakt op blad 'Rapport'.", vbInformation
End Sub
```

### Oefening 5 (onvolledige code)

Doel: tel bedragen op per categorie en schrijf die weg op een rapportblad.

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

        ' TODO: als categorie al bestaat, tel bedrag op
        ' TODO: anders voeg categorie toe aan dictionary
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

**Idee voor uitbreiding**
- Sorteer categorieen op hoogste totaal.
- Laat gebruikers via een `InputBox` kiezen welke kolommen gebruikt worden.

---

## Didactische tip voor de les

Laat leerlingen per voorbeeld steeds deze vragen beantwoorden:
1. Welke input gebruikt de macro?
2. Welke verwerking gebeurt er?
3. Wat is de output?
4. Hoe zou je dit in een andere taal (zoals Python of JavaScript) schrijven?

## Bestanden in deze repository

- `README.md`: de 5 uitgewerkte voorbeelden + oefeningen met onvolledige code
- `OPLOSSINGEN.md`: complete uitwerkingen van alle 5 oefeningen
- `voorbeelden/VBA_voorbeelden.xlsx`: oefenbestand voor Excel-voorbeelden
- `voorbeelden/VBA_voorbeelden_word.docx`: oefenbestand voor Word-voorbeeld
