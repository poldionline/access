Attribute VB_Name = "mod_ERechnung"
Option Compare Database
Option Explicit

' E-Rechnung (CII / EN 16931) - Testversion
' Liest nur Daten, aendert nichts und verschickt nichts.

Public Sub TestERechnung()
    ERechnungXML 25694
End Sub

Public Function ERechnungXML(ByVal reNr As Long, Optional ByVal zielPfad As String = "") As String
    On Error GoTo Fehler
    Dim db As DAO.Database
    Dim re As DAO.Recordset, ku As DAO.Recordset, fi As DAO.Recordset, po As DAO.Recordset
    Dim x As String, zeilen As String, fehlt As String
    Dim satz As Variant, netto As Variant, steuer As Variant, brutto As Variant
    Dim Menge As Variant, gesamt As Variant
    Dim einheit As String, name As String, steuNr As String, kunde As String
    Dim strasse As String, ustKunde As String, Datum As Date, nr As Long, pfad As String

    strasse = "Stra" & ChrW(223) & "e"
    Set db = CurrentDb
    Set re = db.OpenRecordset("SELECT * FROM Rechnungen WHERE Rechnungs_Nr=" & reNr)
    If re.EOF Then MsgBox "Rechnung " & reNr & " nicht gefunden.": Exit Function
    Set ku = db.OpenRecordset("SELECT * FROM Kunden WHERE Kunden_Nr=" & re!Kunden_Nr)
    Set fi = db.OpenRecordset("SELECT * FROM Einstellungen")

    kunde = Txt(ku!Firma)
    If kunde = "" Then kunde = Trim(Txt(ku!Vorname) & " " & Txt(ku!Nachname))

    ' Pflichtangaben pruefen
    fehlt = Pruefe(fi!Firmenname, "Einstellungen: Firmenname") & _
            Pruefe(fi(strasse), "Einstellungen: Strasse") & _
            Pruefe(fi!PLZ, "Einstellungen: PLZ") & _
            Pruefe(fi!Wohnort, "Einstellungen: Wohnort") & _
            Pruefe(fi!Steu_Nr, "Einstellungen: Steu_Nr") & _
            Pruefe(fi!IBAN, "Einstellungen: IBAN") & _
            Pruefe(kunde, "Kunde: Name") & _
            Pruefe(ku!PLZ, "Kunde: PLZ") & _
            Pruefe(ku!Wohnort, "Kunde: Wohnort") & _
            Pruefe(re!Leistungsdatum, "Rechnung: Leistungsdatum")
    Dim xr As Boolean, profil As String
    xr = (Txt(ku!Rechnungsformat) = "XRechnung")
    If xr Then
        fehlt = fehlt & Pruefe(ku!Leitweg_ID, "Kunde: Leitweg_ID") & _
            Pruefe(ku!email, "Kunde: E-Mail") & _
            Pruefe(ku(strasse), "Kunde: Strasse") & _
            Pruefe(fi!Ansprechpartner, "Einstellungen: Ansprechpartner") & _
            Pruefe(fi!Telefon, "Einstellungen: Telefon") & _
            Pruefe(fi!email, "Einstellungen: Email")
        profil = "<ram:BusinessProcessSpecifiedDocumentContextParameter><ram:ID>urn:fdc:peppol.eu:2017:poacc:billing:01:1.0</ram:ID></ram:BusinessProcessSpecifiedDocumentContextParameter>" & _
            "<ram:GuidelineSpecifiedDocumentContextParameter><ram:ID>urn:cen.eu:en16931:2017#compliant#urn:xeinkauf.de:kosit:xrechnung_3.0</ram:ID></ram:GuidelineSpecifiedDocumentContextParameter>"
    Else
        profil = "<ram:GuidelineSpecifiedDocumentContextParameter><ram:ID>urn:cen.eu:en16931:2017</ram:ID></ram:GuidelineSpecifiedDocumentContextParameter>"
    End If
    If fehlt <> "" Then MsgBox "Es fehlt:" & vbCrLf & fehlt: Exit Function

    Datum = Nz(re!Rechnungs_Datum, Date)
    satz = CDec(Mwst_Satz())      ' derselbe Satz wie im Ausdruck
    netto = CDec(0)

    ' Positionen
    Set po = db.OpenRecordset("SELECT * FROM Rechnungs_Artikel WHERE Rechnungs_Nr=" & reNr & _
        " ORDER BY Switch(Leistungs_Typ='Montage',1,Leistungs_Typ='Lackierung',2,Leistungs_Typ='Ersatzteile',3,True,4), ID")
    Dim zeit As Object, satzText As Object, typ As String, k As Variant, hinweis As String
    Set zeit = CreateObject("Scripting.Dictionary")
    Set satzText = CreateObject("Scripting.Dictionary")
    Do Until po.EOF
        nr = nr + 1
        gesamt = R2(Nz(po!Gesamt_Preis, 0))
        If Nz(po!Arbeitszeit, 0) <> 0 Then
            Menge = CDec(po!Arbeitszeit): einheit = IIf(UCase(Left(Txt(po!Arbeitszeit_Art), 2)) = "AW", "C62", "HUR")
        ElseIf Nz(po!Menge, 0) <> 0 Then
            Menge = CDec(po!Menge): einheit = "H87"         ' Stueck
        ElseIf gesamt = 0 And (Txt(po!Leistungs_Typ) = "Montage" Or Txt(po!Leistungs_Typ) = "Lackierung") Then
            Menge = CDec(0): einheit = "HUR"
        Else
            Menge = CDec(IIf(gesamt < 0, -1, 1)): einheit = "C62"   ' pauschal
        End If
        name = Txt(po!Leistungs_Bezeichnung)
        If name = "" Then name = Txt(po!Leistungs_Typ)
        If einheit = "C62" And Nz(po!Arbeitszeit, 0) <> 0 Then name = name & " (" & Txt(po!Arbeitszeit_Art) & ")"

        ' Kategorie wie auf dem Ausdruck
        typ = Txt(po!Leistungs_Typ)
        If Abs(Nz(po!Arbeitszeit, 0)) <> 0 Then
            ' Satz aus der Position mit der groessten Zeit (genaueste Rundung)
            If Abs(Nz(po!Arbeitszeit, 0)) > zeit(typ) Then
                zeit(typ) = Abs(po!Arbeitszeit)
                satzText(typ) = "Arbeitswert " & typ & ": 1 " & Txt(po!Arbeitszeit_Art) & " = " & Format(R2(gesamt / Menge), "0.00") & " EUR"
            End If
        End If
        If typ = "Montage" Then
            name = "Arbeitswerte: " & name
        ElseIf typ <> "" And typ <> name Then
            name = typ & ": " & name
        End If

        zeilen = zeilen & "<ram:IncludedSupplyChainTradeLineItem>" & _
          "<ram:AssociatedDocumentLineDocument>" & Tag("ram:LineID", CStr(nr)) & "</ram:AssociatedDocumentLineDocument>" & _
          "<ram:SpecifiedTradeProduct>" & Tag("ram:SellerAssignedID", Txt(po!Bestell_Nr)) & Tag("ram:Name", name) & "</ram:SpecifiedTradeProduct>" & _
          "<ram:SpecifiedLineTradeAgreement><ram:NetPriceProductTradePrice>" & Tag("ram:ChargeAmount", Zahl(IIf(Menge = 0, Nz(IIf(Txt(po!Leistungs_Typ) = "Lackierung", fi!Lackierlohn, fi!Arbeitslohn), 0), gesamt / IIf(Menge = 0, 1, Menge)), "0.00##")) & "</ram:NetPriceProductTradePrice></ram:SpecifiedLineTradeAgreement>" & _
          "<ram:SpecifiedLineTradeDelivery><ram:BilledQuantity unitCode=""" & einheit & """>" & Zahl(Menge, "0.00##") & "</ram:BilledQuantity></ram:SpecifiedLineTradeDelivery>" & _
          "<ram:SpecifiedLineTradeSettlement><ram:ApplicableTradeTax><ram:TypeCode>VAT</ram:TypeCode><ram:CategoryCode>S</ram:CategoryCode>" & Tag("ram:RateApplicablePercent", Zahl(satz * 100, "0.00")) & "</ram:ApplicableTradeTax>" & _
          "<ram:SpecifiedTradeSettlementLineMonetarySummation>" & Tag("ram:LineTotalAmount", Zahl(gesamt, "0.00")) & "</ram:SpecifiedTradeSettlementLineMonetarySummation></ram:SpecifiedLineTradeSettlement>" & _
          "</ram:IncludedSupplyChainTradeLineItem>" & vbCrLf
        netto = netto + gesamt
        po.MoveNext
    Loop
    If nr = 0 Then MsgBox "Keine Positionen gefunden.": Exit Function

    steuer = R2(netto * satz)
    brutto = netto + steuer
    steuNr = Replace(Txt(fi!Steu_Nr), " ", "")
    ustKunde = Replace(Txt(ku!UStIdNr), " ", "")

    ' Stundenlohn / Arbeitswert als Hinweis
    For Each k In satzText.Keys
        hinweis = hinweis & "<ram:IncludedNote>" & Tag("ram:Content", CStr(satzText(k))) & "</ram:IncludedNote>"
    Next

    ' Kopf
    x = "<?xml version=""1.0"" encoding=""UTF-8""?>" & vbCrLf & _
      "<rsm:CrossIndustryInvoice xmlns:rsm=""urn:un:unece:uncefact:data:standard:CrossIndustryInvoice:100""" & _
      " xmlns:ram=""urn:un:unece:uncefact:data:standard:ReusableAggregateBusinessInformationEntity:100""" & _
      " xmlns:udt=""urn:un:unece:uncefact:data:standard:UnqualifiedDataType:100"">" & vbCrLf & _
      "<rsm:ExchangedDocumentContext>" & profil & "</rsm:ExchangedDocumentContext>" & vbCrLf & _
      "<rsm:ExchangedDocument>" & Tag("ram:ID", CStr(reNr)) & "<ram:TypeCode>" & IIf(IsNull(re!Bezug_Rechnungs_Nr), "380", "384") & "</ram:TypeCode>" & _
      "<ram:IssueDateTime>" & Datum102(Datum) & "</ram:IssueDateTime><ram:IncludedNote>" & _
      Tag("ram:Content", "Fahrzeug: " & Txt(re!Fahrzeug) & ", Kennzeichen: " & Txt(re!Kennzeichen) & ", FIN: " & Txt(re!Fahrgestell_Nr) & ", KM-Stand: " & Txt(re!KM_Stand)) & _
      "</ram:IncludedNote>" & hinweis & "</rsm:ExchangedDocument>" & vbCrLf & _
      "<rsm:SupplyChainTradeTransaction>" & vbCrLf & zeilen

    ' Verkaeufer (ohne USt-IdNr. wird die Steuernummer auch als Kennung eingetragen)
    x = x & "<ram:ApplicableHeaderTradeAgreement>" & Tag("ram:BuyerReference", Txt(ku!Leitweg_ID)) & "<ram:SellerTradeParty>"
    If UCase(Left(steuNr, 2)) <> "DE" Then x = x & Tag("ram:ID", steuNr)
    x = x & Tag("ram:Name", Txt(fi!Firmenname)) & _
      "<ram:DefinedTradeContact>" & Tag("ram:PersonName", Txt(fi!Ansprechpartner)) & _
      "<ram:TelephoneUniversalCommunication>" & Tag("ram:CompleteNumber", Txt(fi!Telefon)) & "</ram:TelephoneUniversalCommunication>" & _
      "<ram:EmailURIUniversalCommunication>" & Tag("ram:URIID", Txt(fi!email)) & "</ram:EmailURIUniversalCommunication></ram:DefinedTradeContact>" & _
      Adresse(Txt(fi!PLZ), Txt(fi(strasse)), Txt(fi!Wohnort)) & Mail(Txt(fi!email)) & _
      "<ram:SpecifiedTaxRegistration><ram:ID schemeID=""" & IIf(UCase(Left(steuNr, 2)) = "DE", "VA", "FC") & """>" & Esc(steuNr) & "</ram:ID></ram:SpecifiedTaxRegistration>" & _
      "</ram:SellerTradeParty>"

    ' Kaeufer
    x = x & "<ram:BuyerTradeParty>" & Tag("ram:Name", kunde) & _
      Adresse(Txt(ku!PLZ), Txt(ku(strasse)), Txt(ku!Wohnort)) & Mail(Txt(ku!email))
    If ustKunde <> "" Then x = x & "<ram:SpecifiedTaxRegistration><ram:ID schemeID=""VA"">" & Esc(ustKunde) & "</ram:ID></ram:SpecifiedTaxRegistration>"
    x = x & "</ram:BuyerTradeParty></ram:ApplicableHeaderTradeAgreement>" & vbCrLf

    ' Lieferung, Zahlung, Summen
    x = x & "<ram:ApplicableHeaderTradeDelivery><ram:ActualDeliverySupplyChainEvent><ram:OccurrenceDateTime>" & Datum102(re!Leistungsdatum) & _
      "</ram:OccurrenceDateTime></ram:ActualDeliverySupplyChainEvent></ram:ApplicableHeaderTradeDelivery>" & vbCrLf & _
      "<ram:ApplicableHeaderTradeSettlement>" & Tag("ram:PaymentReference", CStr(reNr)) & "<ram:InvoiceCurrencyCode>EUR</ram:InvoiceCurrencyCode>" & _
      "<ram:SpecifiedTradeSettlementPaymentMeans><ram:TypeCode>58</ram:TypeCode><ram:PayeePartyCreditorFinancialAccount>" & Tag("ram:IBANID", Replace(Txt(fi!IBAN), " ", "")) & "</ram:PayeePartyCreditorFinancialAccount>"
    If Txt(fi!BIC) <> "" Then x = x & "<ram:PayeeSpecifiedCreditorFinancialInstitution>" & Tag("ram:BICID", Txt(fi!BIC)) & "</ram:PayeeSpecifiedCreditorFinancialInstitution>"
    x = x & "</ram:SpecifiedTradeSettlementPaymentMeans>" & _
      "<ram:ApplicableTradeTax>" & Tag("ram:CalculatedAmount", Zahl(steuer, "0.00")) & "<ram:TypeCode>VAT</ram:TypeCode>" & Tag("ram:BasisAmount", Zahl(netto, "0.00")) & _
      "<ram:CategoryCode>S</ram:CategoryCode>" & Tag("ram:RateApplicablePercent", Zahl(satz * 100, "0.00")) & "</ram:ApplicableTradeTax>" & _
      "<ram:SpecifiedTradePaymentTerms><ram:Description>" & IIf(brutto < 0, "Storno: Betrag wird verrechnet oder erstattet", "Zahlbar sofort ohne Abzug") & "</ram:Description><ram:DueDateDateTime>" & Datum102(Datum) & "</ram:DueDateDateTime></ram:SpecifiedTradePaymentTerms>" & _
      "<ram:SpecifiedTradeSettlementHeaderMonetarySummation>" & Tag("ram:LineTotalAmount", Zahl(netto, "0.00")) & Tag("ram:TaxBasisTotalAmount", Zahl(netto, "0.00")) & _
      "<ram:TaxTotalAmount currencyID=""EUR"">" & Zahl(steuer, "0.00") & "</ram:TaxTotalAmount>" & Tag("ram:GrandTotalAmount", Zahl(brutto, "0.00")) & Tag("ram:DuePayableAmount", Zahl(brutto, "0.00")) & _
      "</ram:SpecifiedTradeSettlementHeaderMonetarySummation>" & IIf(IsNull(re!Bezug_Rechnungs_Nr), "", "<ram:InvoiceReferencedDocument><ram:IssuerAssignedID>" & re!Bezug_Rechnungs_Nr & "</ram:IssuerAssignedID></ram:InvoiceReferencedDocument>") & "</ram:ApplicableHeaderTradeSettlement>" & vbCrLf & _
      "</rsm:SupplyChainTradeTransaction></rsm:CrossIndustryInvoice>"

    ' Als UTF-8 neben der Datenbank speichern
    pfad = zielPfad
    If pfad = "" Then pfad = CurrentProject.Path & "\ERechnung_Test_" & reNr & ".xml"
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .WriteText x
        .SaveToFile pfad, 2
        .Close
    End With
    ERechnungXML = pfad
    Exit Function

Fehler:
    MsgBox "Fehler " & Err.Number & ": " & Err.Description
End Function

Private Function Txt(v As Variant) As String
    Txt = Trim(Nz(v, "") & "")
End Function

Private Function Pruefe(v As Variant, was As String) As String
    If Trim(Nz(v, "") & "") = "" Then Pruefe = "- " & was & vbCrLf
End Function

' Kaufmaennisches Runden auf 2 Stellen
Private Function R2(v As Variant) As Variant
    R2 = Sgn(v) * Int(Abs(CDec(v)) * 100 + CDec(0.5)) / 100
End Function

Private Function Zahl(v As Variant, fmt As String) As String
    Zahl = Replace(Format(v, fmt), ",", ".")
End Function

Private Function Esc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    Esc = s
End Function

Private Function Tag(t As String, wert As String) As String
    If wert <> "" Then Tag = "<" & t & ">" & Esc(wert) & "</" & t & ">"
End Function

Private Function Datum102(d As Variant) As String
    Datum102 = "<udt:DateTimeString format=""102"">" & Format(d, "yyyymmdd") & "</udt:DateTimeString>"
End Function

Private Function Adresse(PLZ As String, str As String, ort As String) As String
    Adresse = "<ram:PostalTradeAddress>" & Tag("ram:PostcodeCode", PLZ) & Tag("ram:LineOne", str) & _
              Tag("ram:CityName", ort) & "<ram:CountryID>DE</ram:CountryID></ram:PostalTradeAddress>"
End Function

Private Function Mail(m As String) As String
    If m <> "" Then Mail = "<ram:URIUniversalCommunication><ram:URIID schemeID=""EM"">" & Esc(m) & "</ram:URIID></ram:URIUniversalCommunication>"
End Function
