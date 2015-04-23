    Public Function pubfnccryRPT(ByVal strREPORTSOURCE As String) As ReportDocument
        Dim connection As New ConnectionInfo()

        Dim cryRpt As New ReportDocument
        Dim crtableLogoninfos As New TableLogOnInfos
        Dim crtableLogoninfo As New TableLogOnInfo
        Dim crConnectionInfo As New ConnectionInfo
        Dim CrTables As Tables
        Dim CrTable As Table

        cryRpt.Load(strREPORTSOURCE)

        With crConnectionInfo
            .ServerName = dbSERVER
            .DatabaseName = dbDATABASE
            .UserID = dbUSERNAME
            .Password = dbPASSWORD
        End With

        CrTables = cryRpt.Database.Tables
        For Each CrTable In CrTables
            crtableLogoninfo = CrTable.LogOnInfo
            crtableLogoninfo.ConnectionInfo = crConnectionInfo
            CrTable.ApplyLogOnInfo(crtableLogoninfo)
        Next

        Return cryRpt
    End Function