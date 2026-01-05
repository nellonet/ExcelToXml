Imports System.Xml
Imports excelToXml
Imports Microsoft.VisualBasic.FileIO
Module Module1
    Private Enum Colonna
        A = 0
        B = 1
        C = 2
        D = 3
        E = 4
        F = 5
        G = 6
        H = 7
        I = 8
        J = 9
        k = 10
        L = 11
        m = 12
        n = 13
        O = 14
        P = 15
        Q = 16
        R = 17
        AH = 33 'saldo contabile
        AO = 40 'quota associativa
    End Enum
    Private Enum TipoXml
        sollecito = 1
        cu = 2
        lettereMav = 3
        lettere = 4
    End Enum
    Private Enum TipoLettera
        italia
        estero
    End Enum

    Public nomefile As String = "LISTA_DOMICILIATI_Eredi"

    Sub Main()
        Dim tfp As New TextFieldParser("C:\xls\" + nomefile + ".csv") With {
            .Delimiters = New String() {";"},
            .TextFieldType = FieldType.Delimited
        }
        Dim id As String = 0
        ' indica il tipo di elaborazione che si deve fare
        Dim tipoxml As TipoXml = TipoXml.lettere
        Dim tipolettera As TipoLettera = TipoLettera.estero
        Dim morosiJob As Boolean = False
        Dim letteraJob As Boolean = False
        Dim DecadenzaJob As Boolean = False

        ' il csv è a base zero
        Dim IndicePosizione As Integer
        Dim indiceProgressivoErede As Integer
        Dim indiceIdCU As Integer
        Dim indiceImporto As Integer
        Dim indiceNome As Integer
        Dim indiceCognome As Integer
        Dim indiceToponimo As Integer
        Dim indiceIndirizzo As Integer
        Dim indiceNumeroCivico As Integer
        Dim indiceTipo As Integer
        Dim indiceCap As Integer
        Dim indiceCitta As Integer
        Dim indiceSiglaProvincia As Integer
        Dim indiceNazione As Integer
        Dim indiceIdmav As Integer
        Dim indiceSaldoContabile As Decimal
        Dim indiceQuotaAssociativa As Decimal

        Dim indice As Integer = 0
        Dim indiceOggetto As Integer = 0
        Dim riga As Integer = 0

        Try
            tfp.ReadLine() ' skip header
#Region "LettereMav"
            If tipoxml = TipoXml.lettereMav Then
                IndicePosizione = Colonna.A
                indiceProgressivoErede = Colonna.B
                indiceImporto = Colonna.m
                indiceCognome = Colonna.E
                indiceNome = Colonna.H
                indiceIndirizzo = Colonna.G
                indiceNumeroCivico = Colonna.m
                indiceTipo = Colonna.n
                indiceCap = Colonna.H
                indiceCitta = Colonna.I
                indiceSiglaProvincia = Colonna.J
                indiceNazione = Colonna.L
                indiceIdmav = Colonna.O

                Dim lettereMav As New List(Of Mav)
                While tfp.EndOfData = False
                    indiceOggetto += 1
                    Dim letteraMav As New Mav
                    Dim fields = tfp.ReadFields()

                    letteraMav.Posizione = fields(IndicePosizione).Trim()
                    id = letteraMav.Posizione

                    letteraMav.ProgressivoErede = String.Format(fields(indiceProgressivoErede)).ToString().PadLeft(2, "0")

                    If fields(indiceTipo).ToUpper() = "A" OrElse fields(indiceTipo).ToUpper() = "AUTORE" Then
                        letteraMav.AssociatoMandante = "Autore"
                    ElseIf fields(indiceTipo).ToUpper() = "EREDE" Then
                        letteraMav.AssociatoMandante = "Iscritto"
                    Else
                        letteraMav.AssociatoMandante = "Editore"
                    End If

                    letteraMav.Data = DateTime.Now.ToShortDateString
                    letteraMav.Nominativo = fields(indiceCognome).Trim() 'fields(indiceNome).Trim() + " "


                    If Not String.IsNullOrEmpty(fields(indiceIndirizzo)) AndAlso fields(indiceIndirizzo) <> "NULL" Then
                        letteraMav.Indirizzo1 = fields(indiceIndirizzo).Trim()
                    End If

                    '  If Not String.IsNullOrEmpty(fields(18)) Then ' per non estero deve esserci per forza il cap
                    If fields(indiceCap) <> "NULL" And fields(indiceCap) <> "0" And fields(indiceCap) <> "00000" And fields(indiceCap) <> "-" Then
                        letteraMav.Cap = String.Format(fields(indiceCap)).ToString().PadLeft(5, "0")
                    Else
                        letteraMav.Cap = "00000"
                    End If

                    If Not String.IsNullOrEmpty(fields(indiceCitta)) Then
                        If fields(indiceCitta) <> "NULL" Then
                            letteraMav.Citta = fields(indiceCitta).Trim()
                        End If
                    End If

                    If fields(indiceSiglaProvincia) <> "NULL" And fields(indiceSiglaProvincia) <> "#N/D" Then
                        letteraMav.SiglaProvincia = fields(indiceSiglaProvincia)
                    Else
                        Continue While
                    End If



                    If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                        If fields(indiceNazione) <> "NULL" Then
                            letteraMav.Nazione = fields(indiceNazione)
                        End If
                    End If

                    'If Not String.IsNullOrEmpty(fields(11)) Then
                    '    Mav.Indirizzo2 = fields(11)
                    '    Mav.Indirizzo3 = Mav.Cap + "  " + Mav.Citta + "  " + Mav.Provincia
                    'Else
                    Dim cap As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.Cap) Then
                        cap = letteraMav.Cap + " "
                    End If

                    Dim citta As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.Citta) Then
                        citta = letteraMav.Citta + " "
                    End If

                    Dim SiglaProvincia As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.SiglaProvincia) Then
                        SiglaProvincia = letteraMav.SiglaProvincia + " "
                    End If

                    Dim nazione As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.Nazione) Then
                        nazione = letteraMav.Nazione
                    End If

                    letteraMav.Indirizzo2 = cap + citta + SiglaProvincia.Trim() '+ nazione

                    If Not fields(indiceImporto).ToString().Contains(",") Then
                        fields(indiceImporto) = fields(indiceImporto).Replace(".", ",")
                    End If
                    letteraMav.Importo = String.Format("{0:n2}", Convert.ToDecimal(fields(indiceImporto)))

                    'letteraMav.Versamento = String.Format("{0:n2}", Convert.ToDecimal(fields(4)))

                    If tipolettera = TipoLettera.italia Then
                        letteraMav.IdMav = fields(indiceIdmav)
                    End If


                    lettereMav.Add(letteraMav)
                    If indiceOggetto = 5000 Then
                        indice += 1
                        ScriviXmlLettereMav(lettereMav, nomefile, indice)
                        lettereMav.Clear()
                        indiceOggetto = 0
                    End If
                End While
                indice += 1
                ScriviXmlLettereMav(lettereMav, nomefile, indice)

#End Region

#Region "lettera"
            ElseIf tipoxml = TipoXml.lettere Then
                IndicePosizione = Colonna.A
                indiceNome = Colonna.B
                indiceIndirizzo = Colonna.C
                indiceCap = Colonna.G
                indiceCitta = Colonna.F
                indiceSiglaProvincia = Colonna.E
                indiceNazione = Colonna.H

                Dim lettere As New List(Of Lettera)
                While tfp.EndOfData = False
                    indiceOggetto += 1
                    Dim lettera As New Lettera
                        Dim fields = tfp.ReadFields()
                        lettera.Posizione = fields(IndicePosizione).Trim()
                        id = lettera.Posizione
                    '  If fields(1) <> "0" OrElse Not fields(1) <> "00" Then
                    'lettera.ProgressivoErede = String.Format(fields(indiceProgressivoErede).ToString().PadLeft(2, "0"))
                    ' End If

                    lettera.Data = DateTime.Now.ToShortDateString
                        lettera.Nominativo = fields(indiceNome).Trim() ' + " " + fields(indiceCognome).Trim()

                    If Not String.IsNullOrEmpty(fields(indiceIndirizzo)) AndAlso fields(indiceIndirizzo) <> "NULL" Then
                            lettera.Indirizzo1 = fields(indiceIndirizzo).Trim()
                        End If

                        '  If Not String.IsNullOrEmpty(fields(18)) Then ' per non estero deve esserci per forza il cap
                        If fields(indiceCap) <> "NULL" And fields(indiceCap) <> "0" And fields(indiceCap) <> "00000" And fields(indiceCap) <> "-" Then
                            lettera.Cap = String.Format(fields(indiceCap)).ToString().PadLeft(5, "0")
                        Else
                            lettera.Cap = "00000"
                        End If

                        If Not String.IsNullOrEmpty(fields(indiceCitta)) Then
                            If fields(indiceCitta) <> "NULL" Then
                                lettera.Citta = fields(indiceCitta).Trim()
                            End If
                        End If

                        '  If Not String.IsNullOrEmpty(fields(16)) Then
                        If fields(indiceSiglaProvincia) <> "NULL" And fields(indiceSiglaProvincia) <> "#N/D" Then
                            lettera.SiglaProvincia = fields(indiceSiglaProvincia)
                            '    Else
                            '         Continue While
                            'End If
                        End If

                        If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                            If fields(indiceNazione) <> "NULL" Then
                                lettera.Nazione = fields(indiceNazione)
                            End If
                        End If

                        'If Not String.IsNullOrEmpty(fields(11)) Then
                        '    Mav.Indirizzo2 = fields(11)
                        '    Mav.Indirizzo3 = Mav.Cap + "  " + Mav.Citta + "  " + Mav.Provincia
                        'Else
                        Dim cap As String = String.Empty
                        If Not String.IsNullOrEmpty(lettera.Cap) Then
                            cap = lettera.Cap + " "
                        End If

                        Dim citta As String = String.Empty
                        If Not String.IsNullOrEmpty(lettera.Citta) Then
                            citta = lettera.Citta + " "
                        End If

                        Dim provincia As String = String.Empty
                        If Not String.IsNullOrEmpty(lettera.SiglaProvincia) Then
                            provincia = lettera.SiglaProvincia + " "
                        End If

                        Dim nazione As String = String.Empty
                        If Not String.IsNullOrEmpty(lettera.Nazione) Then
                            nazione = lettera.Nazione
                        End If

                        lettera.Indirizzo2 = cap + citta + provincia '+ nazione

                    lettere.Add(lettera)
                End While
                ScriviXmlLettere(lettere)
#End Region

#Region "Cancellazioni Morosi"
            ElseIf morosiJob Then
                    Dim morosi As New List(Of Moroso)
                    While tfp.EndOfData = False
                        Dim Moroso As New Moroso
                        Dim fields = tfp.ReadFields()

                        Moroso.Posizione = fields(IndicePosizione).Trim()
                        'id = letteraMav.Posizione
                        '  If fields(1) <> "0" OrElse Not fields(1) <> "00" Then
                        Moroso.ProgressivoErede = 0 'String.Format(fields(1)).ToString().PadLeft(2, "0")
                        ' End If

                        'If fields(IndiceTipo).ToUpper() = "A" OrElse fields(IndiceTipo).ToUpper() = "ASSOCIATO" Then
                        '    Moroso.AssociatoMandante = "A"
                        'Else
                        '    Moroso.AssociatoMandante = "M"
                        'End If

                        Moroso.Data = DateTime.Now.ToShortDateString
                        Moroso.Nominativo = fields(indiceNome).Trim() ' + " " + fields(indiceCognome).Trim()


                        If Not String.IsNullOrEmpty(fields(indiceIndirizzo)) AndAlso fields(indiceIndirizzo) <> "NULL" Then
                            Moroso.Indirizzo1 = fields(indiceIndirizzo).Trim()
                        End If

                        '  If Not String.IsNullOrEmpty(fields(18)) Then ' per non estero deve esserci per forza il cap
                        If fields(indiceCap) <> "NULL" And fields(indiceCap) <> "0" And fields(indiceCap) <> "00000" And fields(indiceCap) <> "-" Then
                            Moroso.Cap = String.Format(fields(indiceCap)).ToString().PadLeft(5, "0")
                        End If

                        If Not String.IsNullOrEmpty(fields(indiceCitta)) Then
                            If fields(indiceCitta) <> "NULL" Then
                                Moroso.Citta = fields(indiceCitta).Trim()
                            End If
                        End If


                        If fields(indiceSiglaProvincia) <> "NULL" And fields(indiceSiglaProvincia) <> "#N/D" Then
                            Moroso.SiglaProvincia = fields(indiceSiglaProvincia)
                        End If

                        If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                            If fields(indiceNazione) <> "NULL" Then
                                Moroso.Nazione = fields(indiceNazione)
                            End If
                        End If

                        'If Not String.IsNullOrEmpty(fields(11)) Then
                        '    Mav.Indirizzo2 = fields(11)
                        '    Mav.Indirizzo3 = Mav.Cap + "  " + Mav.Citta + "  " + Mav.Provincia
                        'Else
                        Dim cap As String = String.Empty
                        If Not String.IsNullOrEmpty(Moroso.Cap) Then
                            cap = Moroso.Cap + " "
                        End If

                        Dim citta As String = String.Empty
                        If Not String.IsNullOrEmpty(Moroso.Citta) Then
                            citta = Moroso.Citta + " "
                        End If

                        Dim provincia As String = String.Empty
                        If Not String.IsNullOrEmpty(Moroso.SiglaProvincia) Then
                            provincia = Moroso.SiglaProvincia + " "
                        End If

                        Dim nazione As String = String.Empty
                        If Not String.IsNullOrEmpty(Moroso.Nazione) Then
                            nazione = Moroso.Nazione
                        End If

                        Moroso.Indirizzo2 = cap + citta + provincia '+ nazione

                        Moroso.Importo = String.Format("{0:n2}", Convert.ToDecimal(fields(indiceImporto)))
                        'Moroso.Versamento = String.Format("{0:n2}", Convert.ToDecimal(fields(14)))

                        morosi.Add(Moroso)
                    End While
                    scriviXmlMorosi(morosi)
#End Region

#Region "Decadenza Morosi"
                ElseIf DecadenzaJob Then
                    Dim decadenze As New List(Of Decadenza)
                tfp.ReadLine()
                While tfp.EndOfData = False
                    Dim dec As New Decadenza
                    Dim fields = tfp.ReadFields()

                    dec.Eredi = False
                    dec.Nominativo = fields(indiceNome).Trim()
                    dec.Posizione = fields(IndicePosizione).Trim()

                    dec.Data = DateTime.Now.ToShortDateString


                    If Not String.IsNullOrEmpty(fields(indiceIndirizzo)) AndAlso fields(indiceIndirizzo) <> "NULL" Then
                        dec.Indirizzo1 = fields(indiceIndirizzo).Trim()
                    End If

                    If fields(indiceCap) <> "NULL" And fields(indiceCap) <> "0" And fields(indiceCap) <> "00000" And fields(indiceCap) <> "-" Then
                        dec.Cap = String.Format(fields(indiceCap)).ToString().PadLeft(5, "0")
                    End If

                    If Not String.IsNullOrEmpty(fields(indiceCitta)) Then
                        If fields(indiceCitta) <> "NULL" Then
                            dec.Citta = fields(indiceCitta).Trim()
                        End If
                    End If

                    If fields(indiceSiglaProvincia) <> "NULL" And fields(indiceSiglaProvincia) <> "#N/D" Then
                        dec.SiglaProvincia = fields(indiceSiglaProvincia)
                    End If

                    If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                        If fields(indiceNazione) <> "NULL" Then
                            dec.Nazione = fields(indiceNazione)
                        End If
                    End If

                    'If Not String.IsNullOrEmpty(fields(11)) Then
                    '    Mav.Indirizzo2 = fields(11)
                    '    Mav.Indirizzo3 = Mav.Cap + "  " + Mav.Citta + "  " + Mav.Provincia
                    'Else
                    Dim cap As String = String.Empty
                    If Not String.IsNullOrEmpty(dec.Cap) Then
                        cap = dec.Cap + " "
                    End If

                    Dim citta As String = String.Empty
                    If Not String.IsNullOrEmpty(dec.Citta) Then
                        citta = dec.Citta + " "
                    End If

                    Dim provincia As String = String.Empty
                    If Not String.IsNullOrEmpty(dec.SiglaProvincia) Then
                        provincia = dec.SiglaProvincia + " "
                    End If

                    Dim nazione As String = String.Empty
                    If Not String.IsNullOrEmpty(dec.Nazione) Then
                        nazione = dec.Nazione
                    End If

                    dec.AnnoCancellazione1 = "2019"
                    dec.AnnoCancellazione2 = "2019"
                    dec.AnnoSuccessivoCancellazione = "2020"
                    dec.Indirizzo2 = cap + citta + provincia
                    dec.Indirizzo3 = ""
                    dec.Indirizzo4 = dec.Nazione

                    dec.ImportoDovuto = String.Format("{0:n2}", Convert.ToDecimal(fields(indiceSaldoContabile)))
                    dec.ImportoComplessivo = String.Format("{0:n2}", Convert.ToDecimal(fields(indiceSaldoContabile)) + Convert.ToDecimal(fields(indiceQuotaAssociativa)))

                    decadenze.Add(dec)
                End While
                ScriviXmlDecadenza(decadenze)
            End If
#End Region

#Region "CU"
            If tipoxml = TipoXml.cu Then

                Dim cus As New List(Of CU2019)
                Dim cusDaScrivere As New List(Of CU2019)

                IndicePosizione = Colonna.A
                indiceProgressivoErede = Colonna.B
                indiceIdCU = Colonna.C
                indiceNome = Colonna.E
                indiceCognome = Colonna.D
                'indiceToponimo = Colonna.C
                indiceIndirizzo = Colonna.G
                'indiceNumeroCivico = Colonna.E
                indiceCap = Colonna.k
                indiceCitta = Colonna.L
                indiceSiglaProvincia = Colonna.n
                indiceNazione = Colonna.O
                Dim ProgressivoCU As Integer = 0

                While tfp.EndOfData = False
                    Dim cu As New CU2019
                    Dim fields = tfp.ReadFields()
                    riga += 1

                    ProgressivoCU += 1
                    cu.Posizione = fields(IndicePosizione) '- 9000000000
                    'cu.Posizione = cu.Posizione.Substring(0, cu.Posizione.Length - 2)
                    cu.ProgressivoErede = String.Format(fields(indiceProgressivoErede)).ToString().PadLeft(2, "0")  '"00"
                    cu.IdCU = fields(indiceIdCU)
                    '  If fields(1) <> "0" OrElse Not fields(1) <> "00" Then
                    'cu.ProgressivoErede = String.Format(Right(fields(indiceProgressivoErede), 2))
                    ' End If

                    cu.Data = "14/03/2024"
                    cu.Nominativo = fields(indiceNome).Trim() + " " + fields(indiceCognome).Trim()

                    If Not String.IsNullOrEmpty(fields(indiceIndirizzo)) AndAlso fields(indiceIndirizzo) <> "NULL" Then
                        'cu.Indirizzo1 = fields(indiceToponimo).Trim() + " " + fields(indiceIndirizzo).Trim() + " " + fields(indiceNumeroCivico)
                        cu.Indirizzo1 = fields(indiceIndirizzo).Trim()
                    End If

                    '  If Not String.IsNullOrEmpty(fields(18)) Then ' per non estero deve esserci per forza il cap
                    If fields(indiceCap) <> "NULL" And fields(indiceCap) <> "0" And fields(indiceCap) <> "00000" And fields(indiceCap) <> "-" Then
                        cu.Cap = String.Format(fields(indiceCap)).ToString().PadLeft(5, "0")
                    Else
                        '         Continue While
                        'End If
                    End If

                    If Not String.IsNullOrEmpty(fields(indiceCitta)) Then
                        If fields(indiceCitta) <> "NULL" Then
                            cu.Citta = fields(indiceCitta).Trim()
                        End If
                    End If

                    If fields(indiceSiglaProvincia) <> "" Then
                        cu.SiglaProvincia = fields(indiceSiglaProvincia).Trim()
                    Else
                        If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                            cu.SiglaProvincia = fields(indiceNazione).Trim()
                        End If
                    End If

                    If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                        If fields(indiceNazione) <> "NULL" Then
                            cu.Nazione = fields(indiceNazione).Trim()
                        End If
                    End If

                    'If Not String.IsNullOrEmpty(fields(11)) Then
                    '    Mav.Indirizzo2 = fields(11)
                    '    Mav.Indirizzo3 = Mav.Cap + "  " + Mav.Citta + "  " + Mav.Provincia
                    'Else
                    Dim cap As String = String.Empty
                    If Not String.IsNullOrEmpty(cu.Cap) Then
                        cap = cu.Cap + " "
                    End If

                    Dim citta As String = String.Empty
                    If Not String.IsNullOrEmpty(cu.Citta) Then
                        citta = cu.Citta + " "
                    End If

                    Dim provincia As String = String.Empty
                    If Not String.IsNullOrEmpty(cu.SiglaProvincia) Then
                        provincia = cu.SiglaProvincia
                    End If

                    Dim nazione As String = String.Empty
                    If Not String.IsNullOrEmpty(cu.Nazione) Then
                        nazione = cu.Nazione
                    End If

                    cu.Indirizzo2 = cap + citta + provincia '+ nazione
                    ' cu.IdCU = fields(indiceIdCU)

                    cus.Add(cu)
                    If ProgressivoCU = 5000 Then
                        indice += 1
                        scriviXmlCU(cus, indice)
                        cus.Clear()
                        ProgressivoCU = 0
                    End If
                End While
                indice += 1
                scriviXmlCU(cus, indice)
            End If
#End Region

#Region "Solleciti"
            If tipoxml = TipoXml.sollecito Then
                IndicePosizione = Colonna.A
                indiceProgressivoErede = Colonna.B
                indiceImporto = Colonna.D
                indiceCognome = Colonna.G
                indiceNome = Colonna.H
                indiceIndirizzo = Colonna.J
                indiceCap = Colonna.n
                indiceCitta = Colonna.O
                indiceSiglaProvincia = Colonna.Q
                indiceNazione = Colonna.R
                indiceIdmav = Colonna.J

                Dim lettereMav As New List(Of Mav)
                While tfp.EndOfData = False
                    indiceOggetto += 1
                    Dim letteraMav As New Mav
                    Dim fields = tfp.ReadFields()

                    letteraMav.Posizione = fields(IndicePosizione).Trim()
                    id = letteraMav.Posizione

                    letteraMav.ProgressivoErede = String.Format(fields(indiceProgressivoErede)).ToString().PadLeft(2, "0")

                    'If fields(IndiceTipo).ToUpper() = "A" OrElse fields(IndiceTipo).ToUpper() = "ASSOCIATO" Then
                    letteraMav.AssociatoMandante = "A"
                    'Else
                    '    letteraMav.AssociatoMandante = "M"
                    'End If

                    letteraMav.Data = DateTime.Now.ToShortDateString
                    letteraMav.Nominativo = fields(indiceNome).Trim() ' + " " + fields(indiceCognome).Trim()


                    If Not String.IsNullOrEmpty(fields(indiceIndirizzo)) AndAlso fields(indiceIndirizzo) <> "NULL" Then
                        letteraMav.Indirizzo1 = fields(indiceIndirizzo).Trim()
                    End If

                    '  If Not String.IsNullOrEmpty(fields(18)) Then ' per non estero deve esserci per forza il cap
                    If fields(indiceCap) <> "NULL" And fields(indiceCap) <> "0" And fields(indiceCap) <> "00000" And fields(indiceCap) <> "-" Then
                        letteraMav.Cap = String.Format(fields(indiceCap)).ToString().PadLeft(5, "0")
                    Else
                        letteraMav.Cap = "00000"
                    End If

                    If Not String.IsNullOrEmpty(fields(indiceCitta)) Then
                        If fields(indiceCitta) <> "NULL" Then
                            letteraMav.Citta = fields(indiceCitta).Trim()
                        End If
                    End If

                    If fields(indiceSiglaProvincia) <> "NULL" And fields(indiceSiglaProvincia) <> "#N/D" Then
                        letteraMav.SiglaProvincia = fields(indiceSiglaProvincia)
                    End If


                    ' metto la nazione nella sigla provincia
                    If Not String.IsNullOrEmpty(fields(indiceNazione)) Then
                        If fields(indiceNazione) <> "NULL" Then
                            letteraMav.Nazione = fields(indiceNazione)
                        End If
                    End If

                    'If Not String.IsNullOrEmpty(fields(11)) Then
                    '    Mav.Indirizzo2 = fields(11)
                    '    Mav.Indirizzo3 = Mav.Cap + "  " + Mav.Citta + "  " + Mav.Provincia
                    'Else
                    Dim cap As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.Cap) Then
                        cap = letteraMav.Cap + " "
                    End If

                    Dim citta As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.Citta) Then
                        citta = letteraMav.Citta + " "
                    End If

                    Dim siglaProvincia As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.SiglaProvincia) Then
                        siglaProvincia = letteraMav.SiglaProvincia + " "
                    End If

                    Dim nazione As String = String.Empty
                    If Not String.IsNullOrEmpty(letteraMav.Nazione) Then
                        nazione = letteraMav.Nazione
                    End If

                    letteraMav.Indirizzo2 = cap + citta + siglaProvincia.Trim() '+ nazione
                    'End If@ò

                    letteraMav.Importo = letteraMav.Importo 'String.Format("{0:n2}", Convert.ToDecimal(fields(indiceImporto)))
                    'letteraMav.Versamento = String.Format("{0:n2}", Convert.ToDecimal(fields(4)))
                    letteraMav.IdMav = fields(indiceIdmav)

                    lettereMav.Add(letteraMav)
                    If indiceOggetto = 5000 Then
                        indice += 1
                        ScriviXmlLettereMav(lettereMav, nomefile, indice)
                        lettereMav.Clear()
                        indiceOggetto = 0
                    End If
                End While
                indice += 1
                ScriviXmlLettereMav(lettereMav, nomefile, indice)
            End If
#End Region

        Catch ex As Exception
            Dim a As String = riga
        End Try
    End Sub
    Private Sub scriviXmlMorosi(morosi As List(Of Moroso))
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            'Using writer As XmlWriter = XmlWriter.Create("C:\Users\aniel\Desktop\informativa\info3570_5678.xml", settings)
            Using writer As XmlWriter = XmlWriter.Create("C:\xls\MorCanIt.xml", settings)

                writer.WriteStartDocument()
                writer.WriteStartElement("Morosi")

                Dim Moroso As Moroso
                For Each Moroso In morosi
                    writer.WriteStartElement("Moroso")
                    writer.WriteElementString("AssociatoMandante", Moroso.AssociatoMandante)
                    writer.WriteElementString("ProgressivoErede", Moroso.ProgressivoErede)
                    writer.WriteElementString("Data", Moroso.Data)
                    writer.WriteElementString("Destinatario", Moroso.Nominativo)
                    writer.WriteElementString("Indirizzo1", Moroso.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", Moroso.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", Moroso.Indirizzo3)
                    '  writer.WriteElementString("EredeEditore", Moroso.Tipo)
                    writer.WriteElementString("Indirizzo4", Moroso.Indirizzo4)
                    writer.WriteElementString("Cap", Moroso.Cap)
                    writer.WriteElementString("Citta", Moroso.Citta)
                    writer.WriteElementString("Provincia", Moroso.SiglaProvincia)
                    writer.WriteElementString("Nazione", Moroso.Nazione)
                    writer.WriteElementString("Posizione", Moroso.Posizione)
                    writer.WriteElementString("Importo", Moroso.Importo)
                    writer.WriteElementString("Versamento", Moroso.Versamento)
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception

        End Try
    End Sub
    Private Sub scriviXml(morosi As List(Of Moroso))
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            'Using writer As XmlWriter = XmlWriter.Create("C:\Users\aniel\Desktop\informativa\info3570_5678.xml", settings)
            Using writer As XmlWriter = XmlWriter.Create("C:\xls\morcancit.xml", settings)

                writer.WriteStartDocument()
                writer.WriteStartElement("Informative")


                Dim Moroso As Moroso
                For Each Moroso In morosi
                    writer.WriteStartElement("Informativa")
                    ' writer.WriteElementString("AssociatoMandante", Moroso.AssociatoMandante)
                    writer.WriteElementString("Posizione", Moroso.Posizione)
                    '   writer.WriteElementString("ProgressivoErede", Moroso.ProgressivoErede)
                    ' writer.WriteElementString("Importo", Moroso.Importo)
                    ' writer.WriteElementString("Data", Moroso.Data)
                    writer.WriteElementString("Destinatario", Moroso.Nominativo)
                    writer.WriteElementString("Indirizzo1", Moroso.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", Moroso.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", Moroso.Indirizzo3)
                    '  writer.WriteElementString("EredeEditore", Moroso.Tipo)

                    ' writer.WriteElementString("Indirizzo4", Moroso.Indirizzo4)
                    writer.WriteElementString("Cap", Moroso.Cap)
                    writer.WriteElementString("Citta", Moroso.Citta)
                    writer.WriteElementString("Provincia", Moroso.SiglaProvincia)
                    writer.WriteElementString("Nazione", Moroso.Nazione)
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception

        End Try
    End Sub
    Private Sub ScriviXmlDecadenza(decadenza As List(Of Decadenza))
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            Using writer As XmlWriter = XmlWriter.Create("C:\xls\mav3.xml", settings)

                writer.WriteStartDocument()
                writer.WriteStartElement("Morosi")

                For Each dec In decadenza
                    writer.WriteStartElement("Moroso")
                    writer.WriteElementString("Eredi", dec.Eredi)
                    writer.WriteElementString("Destinatario", dec.Nominativo)
                    writer.WriteElementString("Posizione", dec.Posizione)
                    writer.WriteElementString("Indirizzo1", dec.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", dec.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", dec.Indirizzo3)
                    writer.WriteElementString("Indirizzo4", dec.Indirizzo4)
                    writer.WriteElementString("ImportoDovuto", dec.ImportoDovuto)
                    writer.WriteElementString("ImportoComplessivo", dec.ImportoComplessivo)
                    writer.WriteElementString("AnnoCancellazione1", dec.AnnoCancellazione1)
                    writer.WriteElementString("AnnoCancellazione2", dec.AnnoCancellazione2)
                    writer.WriteElementString("AnnoSuccessivoCancellazione", dec.AnnoSuccessivoCancellazione)
                    writer.WriteElementString("Data", dec.Data)
                    writer.WriteElementString("Cap", dec.Cap)
                    writer.WriteElementString("Citta", dec.Citta)
                    writer.WriteElementString("Provincia", dec.SiglaProvincia)
                    writer.WriteElementString("Nazione", dec.Nazione)

                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception
        End Try
    End Sub
    Private Sub scriviXmlSollecitiMav(mavs As List(Of Mav))
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            Using writer As XmlWriter = XmlWriter.Create("C:\xls\MIT_01.xml", settings)
                writer.WriteStartDocument()
                writer.WriteStartElement("Solleciti")
                Dim Mav As Mav
                For Each Mav In mavs
                    writer.WriteStartElement("Sollecito")
                    'writer.WriteElementString("AssociatoMandante", Mav.AssociatoMandante)
                    writer.WriteElementString("Posizione", Mav.Posizione)
                    writer.WriteElementString("ProgressivoErede", Mav.ProgressivoErede)
                    writer.WriteElementString("Importo", Mav.Importo)
                    'writer.WriteElementString("IdMav", Mav.IdMav)
                    'writer.WriteElementString("Data", Mav.Data)
                    writer.WriteElementString("Destinatario", Mav.Nominativo)
                    writer.WriteElementString("Indirizzo1", Mav.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", Mav.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", Mav.Indirizzo3)
                    writer.WriteElementString("Indirizzo4", Mav.Indirizzo4)
                    writer.WriteElementString("Cap", Mav.Cap)
                    writer.WriteElementString("Citta", Mav.Citta)
                    writer.WriteElementString("Provincia", Mav.SiglaProvincia)
                    writer.WriteElementString("Nazione", Mav.Nazione)
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception

        End Try
    End Sub
    Private Sub ScriviXmlLettereMav(mavs As List(Of Mav), nomefile As String, indice As Integer)
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            Dim path = "C:\xls\" + nomefile + "_" + indice.ToString + ".xml"
            Using writer As XmlWriter = XmlWriter.Create(path, settings)

                writer.WriteStartDocument()
                writer.WriteStartElement("LettereMav")

                Dim Mav As Mav
                For Each Mav In mavs
                    writer.WriteStartElement("LetteraMav")
                    writer.WriteElementString("AssociatoMandante", Mav.AssociatoMandante)
                    writer.WriteElementString("Posizione", Mav.Posizione)
                    writer.WriteElementString("ProgressivoErede", Mav.ProgressivoErede)
                    writer.WriteElementString("Importo", Mav.Importo)
                    writer.WriteElementString("IdMav", Mav.IdMav)
                    writer.WriteElementString("Data", Mav.Data)
                    writer.WriteElementString("Destinatario", Mav.Nominativo)
                    writer.WriteElementString("Indirizzo1", Mav.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", Mav.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", Mav.Indirizzo3)
                    writer.WriteElementString("Indirizzo4", Mav.Indirizzo4)
                    writer.WriteElementString("Cap", Mav.Cap)
                    writer.WriteElementString("Citta", Mav.Citta)
                    writer.WriteElementString("Provincia", Mav.SiglaProvincia)
                    writer.WriteElementString("Nazione", Mav.Nazione)
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception

        End Try
    End Sub
    Private Sub ScriviXmlLettere(lettere As List(Of Lettera))
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            Using writer As XmlWriter = XmlWriter.Create("C:\xls\lettere.xml", settings)

                writer.WriteStartDocument()
                writer.WriteStartElement("Lettere")

                Dim lettera As Lettera
                For Each lettera In lettere
                    writer.WriteStartElement("Lettera")
                    writer.WriteElementString("Posizione", lettera.Posizione)
                    writer.WriteElementString("ProgressivoErede", lettera.ProgressivoErede)
                    writer.WriteElementString("Data", lettera.Data)
                    writer.WriteElementString("Destinatario", lettera.Nominativo)
                    writer.WriteElementString("Indirizzo1", lettera.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", lettera.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", lettera.Indirizzo3)
                    writer.WriteElementString("Indirizzo4", lettera.Indirizzo4)
                    writer.WriteElementString("Cap", lettera.Cap)
                    writer.WriteElementString("Citta", lettera.Citta)
                    writer.WriteElementString("Provincia", lettera.SiglaProvincia)
                    writer.WriteElementString("Nazione", lettera.Nazione)
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception

        End Try
    End Sub
    Private Sub scriviXmlCU(cus As List(Of CU2019), indice As Integer)
        Dim settings As XmlWriterSettings = New XmlWriterSettings()
        settings.Indent = True
        Try
            Dim path = "C:\xls\" + nomefile + "_" + indice.ToString + ".xml"
            Using writer As XmlWriter = XmlWriter.Create(path, settings)

                writer.WriteStartDocument()
                writer.WriteStartElement("CertificazioniUniche")

                Dim cu As CU2019
                For Each cu In cus
                    writer.WriteStartElement("CertificazioneUnica")
                    writer.WriteElementString("Posizione", cu.Posizione)
                    writer.WriteElementString("ProgressivoErede", cu.ProgressivoErede)
                    writer.WriteElementString("IdCU", cu.IdCU)
                    writer.WriteElementString("Data", cu.Data)
                    writer.WriteElementString("Destinatario", cu.Nominativo)
                    writer.WriteElementString("Indirizzo1", cu.Indirizzo1)
                    writer.WriteElementString("Indirizzo2", cu.Indirizzo2)
                    writer.WriteElementString("Indirizzo3", cu.Indirizzo3)
                    writer.WriteElementString("Indirizzo4", cu.Indirizzo4)
                    writer.WriteElementString("Cap", cu.Cap)
                    writer.WriteElementString("Citta", cu.Citta)
                    writer.WriteElementString("Provincia", cu.SiglaProvincia)
                    writer.WriteElementString("Nazione", cu.Nazione)
                    writer.WriteEndElement()
                Next
                writer.WriteEndElement()
                writer.WriteEndDocument()
            End Using
        Catch ex As Exception

        End Try
    End Sub

#Region "classi"
    Public Class Moroso
        Public Property Posizione As String
        Public Property ProgressivoErede As String
        Public Property AssociatoMandante As String
        Public Property Data As String
        Public Property Importo As String
        Public Property Versamento As String
        Public Property Nominativo As String
        Public Property Indirizzo1 As String
        Public Property Indirizzo2 As String
        Public Property Indirizzo3 As String
        Public Property Indirizzo4 As String
        Public Property SiglaProvincia As String
        Public Property Citta As String
        Public Property Cap As String
        Public Property Nazione As String
    End Class
    Public Class Decadenza
        Public Property Eredi As String
        Public Property Posizione As String
        Public Property ImportoDovuto As String
        Public Property ImportoComplessivo As String
        Public Property AnnoCancellazione1 As String
        Public Property AnnoCancellazione2 As String
        Public Property AnnoSuccessivoCancellazione As String
        Public Property Data As String
        Public Property Nominativo As String
        Public Property Indirizzo1 As String
        Public Property Indirizzo2 As String
        Public Property Indirizzo3 As String
        Public Property Indirizzo4 As String
        Public Property SiglaProvincia As String
        Public Property Citta As String
        Public Property Cap As String
        Public Property Nazione As String
    End Class
    Public Class Mav
        Public Property Posizione As String
        Public Property ProgressivoErede As String
        Public Property AssociatoMandante As String
        Public Property Data As String
        Public Property Importo As String
        Public Property IdMav As String
        Public Property Versamento As String
        Public Property Nominativo As String
        Public Property Indirizzo1 As String
        Public Property Indirizzo2 As String
        Public Property Indirizzo3 As String
        Public Property Indirizzo4 As String
        Public Property SiglaProvincia As String
        Public Property Citta As String
        Public Property Cap As String
        Public Property Nazione As String

    End Class
    Public Class Lettera
        Public Property Posizione As String
        Public Property ProgressivoErede As String
        Public Property Data As String
        Public Property Nominativo As String
        Public Property Indirizzo1 As String
        Public Property Indirizzo2 As String
        Public Property Indirizzo3 As String
        Public Property Indirizzo4 As String
        Public Property SiglaProvincia As String
        Public Property Citta As String
        Public Property Cap As String
        Public Property Nazione As String
    End Class
    Public Class CU2019
        Public Property Posizione As String
        Public Property ProgressivoErede As String
        Public Property IdCU As String
        Public Property Data As String
        Public Property Nominativo As String
        Public Property Indirizzo1 As String
        Public Property Indirizzo2 As String
        Public Property Indirizzo3 As String
        Public Property Indirizzo4 As String
        Public Property SiglaProvincia As String
        Public Property Citta As String
        Public Property Cap As String
        Public Property Nazione As String

    End Class
#End Region
End Module