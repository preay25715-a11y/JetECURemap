' ============================================================================
'  EcuDatabase.vb  -  ตารางรุ่น / Part Code / ตำแหน่ง Checksum / ตำแหน่งเริ่มเขียน
'
'  ที่มา (โอเพนซอร์ส HondaECU, สัญญาอนุญาต GPL):
'    1) src/ecmids.py      ตาราง ECM_IDs   49 รหัส (ECM ID 5 ไบต์ -> รุ่น/ปี/Part/checksum/ที่อยู่ในไฟล์)
'    2) README.md          ตาราง "Checksums" 36 แถว (รุ่น/ปี/ขนาด ROM/Part/ตำแหน่ง checksum/ตำแหน่งเริ่มเขียน/CPU)
'  แถวที่ Part Code ตรงกันถูกรวมเป็นแถวเดียว (ecmids+README) เหลือ 80 แถว
'
'  ความหมายของช่อง (ตามซอร์ส HondaECU)
'    Checksum    : ตำแหน่งไบต์ checksum ในไฟล์ BIN  (ผลรวมทุกไบต์ mod 256 ต้องเป็น 0)
'                  ค่า 0 = ตารางระบุ 0 (HondaECU ไม่แก้ไบต์ที่ 0 ให้ — ตรวจผลรวมอย่างเดียว)
'    StartOffset : ตำแหน่งเริ่มเขียนลงแฟลช (เฉพาะรุ่น M16C 48/64 KB เช่น MSX125 / Z125M / CRF110F)
'    EcmIdAddr / KeihinAddr : ตำแหน่งในไฟล์ที่เก็บ ECM ID / รหัส Keihin (ข้อมูลอ้างอิง ยังไม่ได้ใช้ตัดสินใจ)
'  ค่าว่าง = ซอร์สไม่ได้ระบุ
' ============================================================================
Option Explicit On
Option Strict Off

Imports System.Collections.Generic
Imports System.Globalization

Public Class EcuRow
    Public Key As String = ""              ' ECM ID 5 ไบต์ hex 10 ตัวพิมพ์ใหญ่ (ว่าง = แถวจาก README ที่ไม่มีรหัส ECM)
    Public Model As String = ""
    Public Year As String = ""
    Public Part As String = ""             ' เช่น 38770-MEL-D21
    Public Checksum As Integer = -1        ' -1 = ไม่ทราบ
    Public StartOffset As Integer = -1     ' -1 = ไม่ทราบ (ใช้ค่าอัตโนมัติ)
    Public EcmIdAddr As Integer = -1
    Public KeihinAddr As Integer = -1
    Public RomKB As Integer = 0
    Public Cpu As String = ""
    Public Source As String = ""

    Public Function ModelText() As String
        Return Model & If(Year <> "", " (" & Year & ")", "")
    End Function
End Class

Public NotInheritable Class EcuDatabase

    Private Sub New()
    End Sub

    Public Shared ReadOnly Rows As New List(Of EcuRow)

    Public Shared Function HexText(v As Integer) As String
        Return If(v < 0, "", v.ToString("X"))
    End Function

    Private Shared Function HexOrNeg(s As String) As Integer
        s = s.Trim()
        If s = "" Then Return -1
        Dim v As Integer
        If Integer.TryParse(s, NumberStyles.HexNumber, CultureInfo.InvariantCulture, v) Then Return v
        Return -1
    End Function

    Shared Sub New()
        For Each ln In Data
            Dim p = ln.Split("|"c)
            If p.Length < 11 Then Continue For
            Dim kb As Integer = 0
            Integer.TryParse(p(8), kb)
            Rows.Add(New EcuRow With {.Key = p(0).ToUpperInvariant(), .Model = p(1), .Year = p(2), .Part = p(3),
                                      .Checksum = HexOrNeg(p(4)), .StartOffset = HexOrNeg(p(5)),
                                      .EcmIdAddr = HexOrNeg(p(6)), .KeihinAddr = HexOrNeg(p(7)),
                                      .RomKB = kb, .Cpu = p(9), .Source = p(10)})
        Next
    End Sub

    ''' <summary>แปลงเป็นตารางค้นหาตาม ECM ID: [Part, รุ่น(ปี), Checksum hex, เริ่มเขียน hex, ECM ID addr hex, Keihin addr hex]</summary>
    Public Shared Function ToEcmDictionary() As Dictionary(Of String, String())
        Dim d As New Dictionary(Of String, String())
        For Each r In Rows
            If r.Key = "" OrElse d.ContainsKey(r.Key) Then Continue For
            d(r.Key) = New String() {r.Part, r.ModelText(), HexText(r.Checksum), HexText(r.StartOffset), HexText(r.EcmIdAddr), HexText(r.KeihinAddr)}
        Next
        Return d
    End Function

    ' แถวข้อมูล: ECMID|รุ่น|ปี|Part|Checksum|เริ่มเขียน|ECMIDaddr|Keihinaddr|ROM KB|CPU|ที่มา  (ตัวเลขเป็น hex ไม่มี 0x)
    Private Shared ReadOnly Data As String() = {
        "0100AA0102|VFR 1200 F|2010-2011|38770-MGE-D02|7FFF8||7FF5C||1024||ecmids+README",
        "01002B0101|CBR 1000 RR|2006-2007|38770-MEL-D21|3FFF8||23381|3FFDE|||ecmids",
        "01002B0301|CBR 1000 RR|2006-2007|38770-MEL-F21|3FFF8||23381|3FFDE|||ecmids",
        "01002B0401|CBR 1000 RR|2006|38770-MEL-A21|3FFF8||23381|3FFDE|||ecmids",
        "01002B0402|CBR 1000 RR|2007|38770-MEL-A22|3FFF8||23381|3FFDE|||ecmids",
        "01002B0502|CBR 1000 RR|2007|38770-MEL-L22|3FFF8||23381|3FFDE|||ecmids",
        "01005E0301|CBR 1000 RR|2008|38770-MFL-622|3FFF8||||||ecmids",
        "01005E0103|CBR 1000 RR|2008|38770-MFL-644|3FFF8||||||ecmids",
        "01005E0401|CBR 1000 RR|2008|38770-MFL-671|3FFF8||||||ecmids",
        "0100B00301|CBR 1000 RR|2009|38770-MFL-741|3FFF8||||||ecmids",
        "0100B00102|CBR 1000 RR|2009|38770-MFL-761|3FFF8||||||ecmids",
        "0100B70401|CBR 1000 RR|2010-2011|38770-MFL-A21|3FFF8||||||ecmids",
        "0100B70101|CBR 1000 RR|2010-2011|38770-MFL-D21|3FFF8||||||ecmids",
        "0100F30101|CBR 1000 RR|2012-2013|38770-MGP-D01|3FFF8||||||ecmids",
        "0100F30301|CBR 1000 RR|2012-2013|38770-MGP-F01|3FFF8||||||ecmids",
        "0100F30401|CBR 1000 RR|2012-2013|38770-MGP-A01|3FFF8||||||ecmids",
        "0100F30501|CBR 1000 RR|2012-2013|38770-MGP-L01|3FFF8||||||ecmids",
        "0101830101|CBR 1000 RR|2014-2016|38770-MGP-D62|3FFF8||||||ecmids",
        "0101830302|CBR 1000 RR|2014-2016|38770-MGP-F63|3FFF8||||||ecmids",
        "0101830401|CBR 1000 RR|2014-2016|38770-MGP-A92|3FFF8||||||ecmids",
        "0102490101|CBR 1000 RR|2017-2018|38770-MKF-D43|FFFF8||||||ecmids",
        "0102490501|CBR 1000 RR|2017-2018|38770-MKF-L13|FFFF8||||||ecmids",
        "01006A0301|CB 1000 R|2008-2017|38770-MNF-F01|3FFF8||21C92|3FFDE|||ecmids",
        "01006A0101|CB 1000 R|2008-2017|38770-MNF-D01|3FFF8||21C92|3FFDE|||ecmids",
        "01019C1201|CB 650 F|2014-2016|38770-MJE-G52|3FFF8||15F72|37B98|||ecmids",
        "01019C0101|CB 650 F|2014-2016|38770-MJE-D41|3FFF8||15F72|37B98|||ecmids",
        "01014E1201|CBR 650 F|2014-2016|38770-MJE-G12|3FFF8||15F72|37B98|||ecmids",
        "0100E00101|CBR 600 F|2011-2012|38770-MGM-D11|3FFF8||2290F|3FFDE|||ecmids",
        "0100330103|CBR 600 RR|2007-2008|38770-MFJ-D04|3FFF8||280B5|3FFDE|||ecmids",
        "0100330302|CBR 600 RR|2007-2008|38770-MFJ-F03|3FFF8||280B5|3FFDE|||ecmids",
        "01007C0102|CBR 600 RR|2009-2012|38770-MFJ-D42|3FFF8||25439|3FFDE|||ecmids",
        "0101250501|CB 500 F / CBR 500 R|2013-2016|38770-MGZ-A03|3FFF8||17FC7|32D80|||ecmids",
        "0101250B01|CB 500 F / CBR 500 R|2013-2016|38770-MGZ-C02|3FFF8||17FC7|32D80|||ecmids",
        "0101250B02|CB 500 F / CBR 500 R|2013-2016|38770-MGZ-C03|3FFF8||17FC7|32D80|||ecmids",
        "0101250101|CB 500 F / CBR 500 R|2013-2016|38770-MGZ-D02|3FFF8||17FC7|32D80|||ecmids",
        "0102F20511|CBR 500 R|2017-2018|38770-MJW-AQ1|3FFF8||18BB7|3FA70|||ecmids",
        "0102E80501|CRF 450 R|2019|38770-MKE-A71|||||||ecmids",
        "0103160801|CRF 250 F|2019|38770-K99-B02|||||||ecmids",
        "0100B80502|CBR 250 R|2011-2014|38770-KYJ-922|DFEF||C3EE|DFF0|||ecmids",
        "0102890101|CRF 250 R|2019|38770-K95-A41|||||||ecmids",
        "0100FA1001|CBR 150 R|2010-2014|38770-KPP-N02|||||||ecmids",
        "0100C50D02|CBR 150 R / CS 150 R|2014-2017|38770-KPP-T03|||||||ecmids",
        "0102320F01|CRF150L|2017|38770-K84-901|||||||ecmids",
        "0101350501|MSX 125|2013-2015|38770-K26-911|0|4000|97CD|7601|48|M16C; 10,1,30|ecmids+README",
        "0101350101|MSX 125|2013-2015|38770-K26-931|0|4000|97CD|7601|||ecmids",
        "0102130501|MSX 125|2016-2019|38770-K26-B13|0|8000|23B8|1|64|M16C; 10,1,30|ecmids+README",
        "0102570501|MSX 125|2016-2019|38770-K26-C31|0|8000|260C|1|||ecmids",
        "0102CA0501|Z 125|2018-2019|38770-K0F-A01|0|8000|||92|M16C; 10,1,30|ecmids+README",
        "0102DE0501|CRF 110|2019|38770-KYK-D12|0|8000|||64|M16C; 10,1,30|ecmids+README",
        "|CBR250R|2012|38770-KYJ-971|DFEF||||56||README",
        "|CBR250R HRC|2014|38770-K33-R51|18FFE||||256||README",
        "|CBR250RR HRC|2017|38770-K64-R02|7FFF8||||1024||README",
        "|CRF250R|2011|38770-KRN-E52|1FFFA||||256||README",
        "|CRF250R|2013|38770-KRN-E73|18FFE||||256||README",
        "|CRF250R|2014|38770-KRN-E82|19FFE||||256||README",
        "|CRF250R|2015|38770-KRN-E92|19FFE||||256||README",
        "|NSF250R|2013|38770-NX7-033|18FFE||||256||README",
        "|VTR250|2015|38770-KFK-632|3FFF8||||256||README",
        "|CBR300R HRC|2014|38770-K33-R01|18FFE||||256||README",
        "|CB300|2008-2012|38770-KVK-xxx|DFEF||||56||README",
        "|SH300|2009|38770-KTW-901|DFEF||||56||README",
        "|XRE 300|2009-2012|38770-KWT-xxx|DFEF||||56||README",
        "|CRF450R|2009|38770-MEN-E21|1FFFA||||256||README",
        "|CRF450R|2011|38770-MEN-E52|1FFFA||||256||README",
        "|CRF450R|2014|38770-MEN-A73|19FFE||||256||README",
        "|CB500R|2014|38770-MGZ-B01|3FFF8||||256|PPC; 12,23,25|README",
        "|CBR600RR|2007-2016|38770-Mxx-xxx|3FFF8||||256|M32R|README",
        "|CB600F|2010|38770-MGM-B11|3FFF8||||256||README",
        "|CB650F|2015|38770-MJE-B41|3FFF8||||256||README",
        "|CB600F/R|2010-2011|38770-MFG-Bxx-|3FFF8||||256||README",
        "|Transalp700|2013|38770-MFF-B01|3FFF8||||256||README",
        "|Shadow 750|2009|38770-MGE-B21|3FFF8||||256||README",
        "|NC750X|2015|38770-Mxx-xxx|3FFF8||||256||README",
        "|NC750S|2016|38770-MJL-D72|7FFF8||||512||README",
        "|VFR800F|2015|38770-MJM-J13|7FFF8||||512||README",
        "|CB1000R|2008-2016|38770-Mxx-xxx|3FFF8||||256||README",
        "|CBR1000RR|2004-2005|38770-MEL-xxx|3FFFC||||256|M32R|README",
        "|CBR1000RR|2006-2016|38770-Mxx-xxx|3FFF8||||256|M32R|README",
        "|CBR1000RR|2017|38770-MKFA-D72|FFFF8||||1024||README",
        "|GL1800|2015|38770-MJK-J21|3FFF8||||256||README"
    }

End Class
