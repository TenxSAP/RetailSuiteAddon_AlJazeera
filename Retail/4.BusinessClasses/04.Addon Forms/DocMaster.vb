Public Class DocMaster

#Region "       Declaration             "
    Public objForm As SAPbouiCOM.Form
    Dim oDBs_Head As SAPbouiCOM.DBDataSource
    Public rs As SAPbobsCOM.Recordset
    Dim objMatrix As SAPbouiCOM.Matrix
    Dim objComboBox As SAPbouiCOM.ComboBox
#End Region

#Region "       Create Form             "
    Sub CreateForm()
        Try
            objMain.objUtilities.LoadForm("DocumentMaster.xml", "SBO_DOC", ResourceType.Embeded)
            objForm = objMain.objApplication.Forms.GetForm("SBO_DOC", objMain.objApplication.Forms.ActiveForm.TypeCount)
            objForm.Freeze(True)

            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOC")
            objMatrix = objForm.Items.Item("Mtx").Specific

            Me.DocMatrixLoad(objForm.UniqueID)
            objMatrix.AutoResizeColumns()

            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText("Successfully initialized, Please proceed...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)
        Catch ex As Exception
            If objForm IsNot Nothing Then
                Try : objForm.Freeze(False) : Catch : End Try
            End If
            objMain.objApplication.StatusBar.SetText("Loading Form is not completed: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub
#End Region

#Region "       Matrix Load & New Line  "
    Public Sub DocMatrixLoad(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOC")
            objMatrix = objForm.Items.Item("Mtx").Specific

            objForm.EnableMenu("1281", False)
            objForm.EnableMenu("1282", False)
            objForm.EnableMenu("1292", True)
            objForm.EnableMenu("1293", True)

            Dim strQuery As String = "SELECT ""DocEntry"", ""DocNum"", ""U_Name"", ""U_DocName"", ""U_DocType"", ""U_Status"" FROM ""@SBO_DOC"" ORDER BY ""DocEntry"""
            Dim ors1 As SAPbobsCOM.Recordset = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            ors1.DoQuery(strQuery)

            If ors1.RecordCount > 0 Then
                objMatrix.Clear()
                oDBs_Head.Clear()
                For j As Integer = 1 To ors1.RecordCount
                    If oDBs_Head.Size < j Then
                        oDBs_Head.InsertRecord(oDBs_Head.Size)
                    End If
                    oDBs_Head.Offset = oDBs_Head.Size - 1
                    objMatrix.AddRow()
                    oDBs_Head.SetValue("DocEntry", oDBs_Head.Offset, objMatrix.VisualRowCount.ToString())
                    oDBs_Head.SetValue("DocNum", oDBs_Head.Offset, ors1.Fields.Item("DocNum").Value.ToString())
                    oDBs_Head.SetValue("U_Name", oDBs_Head.Offset, ors1.Fields.Item("U_Name").Value.ToString())
                    oDBs_Head.SetValue("U_DocName", oDBs_Head.Offset, ors1.Fields.Item("U_DocName").Value.ToString())
                    oDBs_Head.SetValue("U_DocType", oDBs_Head.Offset, ors1.Fields.Item("U_DocType").Value.ToString())
                    oDBs_Head.SetValue("U_Status", oDBs_Head.Offset, ors1.Fields.Item("U_Status").Value.ToString())
                    objMatrix.SetLineData(objMatrix.VisualRowCount)
                    ors1.MoveNext()
                Next
                objMatrix.FlushToDataSource()
                objForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            Else
                objMatrix.Clear()
                oDBs_Head.Clear()
                Me.SetNewLine(objForm.UniqueID)
                If objForm.Mode <> SAPbouiCOM.BoFormMode.fm_ADD_MODE Then
                    objForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE
                End If
            End If
            System.Runtime.InteropServices.Marshal.ReleaseComObject(ors1)
        Catch ex As Exception
            If objForm IsNot Nothing Then
                Try : objForm.Freeze(False) : Catch : End Try
            End If
            objMain.objApplication.StatusBar.SetText(ex.Message & "   Page Load  Events", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Sub SetNewLine(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOC")
            objMatrix = objForm.Items.Item("Mtx").Specific

            If oDBs_Head.Size = 0 Then
                oDBs_Head.InsertRecord(0)
            End If
            oDBs_Head.Offset = oDBs_Head.Size - 1
            objMatrix.AddRow()
            oDBs_Head.SetValue("DocEntry", oDBs_Head.Offset, objMatrix.VisualRowCount.ToString())
            oDBs_Head.SetValue("DocNum", oDBs_Head.Offset, "")
            oDBs_Head.SetValue("U_DocType", oDBs_Head.Offset, "")
            oDBs_Head.SetValue("U_DocName", oDBs_Head.Offset, "")
            oDBs_Head.SetValue("U_Name", oDBs_Head.Offset, "")
            oDBs_Head.SetValue("U_Status", oDBs_Head.Offset, "N")
            objMatrix.SetLineData(objMatrix.VisualRowCount)
            objMatrix.FlushToDataSource()
            objMatrix.AutoResizeColumns()
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Public Function GetNextDocNum() As Integer
        Dim Str As String
        Dim oRs As SAPbobsCOM.Recordset
        Dim DocNum As Integer = 1
        oRs = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        If objMain.objCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB Then
            Str = "SELECT " + IsNull + "(MAX(TO_INTEGER(""DocNum"")),0)+1 FROM ""@SBO_DOC"""
        Else
            Str = "SELECT ISNULL(MAX(CAST(""DocNum"" AS int)),0)+1 FROM ""@SBO_DOC"""
        End If
        Try
            oRs.DoQuery(Str)
            oRs.MoveFirst()
            If oRs.RecordCount > 0 Then
                DocNum = oRs.Fields.Item(0).Value
            End If
            If DocNum = 0 Then DocNum = 1
            Return DocNum
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            Return 1
        End Try
    End Function
#End Region

#Region "       Events                  "
    Sub ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_DATASOURCE_LOAD
                    If pVal.BeforeAction = True AndAlso pVal.FormMode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE Then
                        objForm = objMain.objApplication.Forms.Item(FormUID)
                        If objForm.Items.Count = 0 Then Exit Sub
                        oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOC")
                        objMatrix = objForm.Items.Item("Mtx").Specific
                        If objMatrix.VisualRowCount > 0 AndAlso
                           objMatrix.Columns.Item("Code").Cells.Item(objMatrix.VisualRowCount).Specific.Value.ToString().Trim() = "" AndAlso
                           objMatrix.Columns.Item("Name").Cells.Item(objMatrix.VisualRowCount).Specific.Value.ToString().Trim() = "" AndAlso
                           objMatrix.Columns.Item("DocName").Cells.Item(objMatrix.VisualRowCount).Specific.Value.ToString().Trim() = "" Then
                            oDBs_Head.RemoveRecord(oDBs_Head.Size - 1)
                            objMatrix.DeleteRow(objMatrix.VisualRowCount)
                        End If
                    End If

                Case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED
                    If pVal.ItemUID = "1" Then
                        If pVal.BeforeAction = True AndAlso (pVal.FormMode = SAPbouiCOM.BoFormMode.fm_ADD_MODE OrElse pVal.FormMode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                            objForm = objMain.objApplication.Forms.Item(FormUID)
                            If Me.Validate(objForm.UniqueID) = False Then
                                BubbleEvent = False
                            End If
                        ElseIf pVal.BeforeAction = False AndAlso pVal.ActionSuccess = True AndAlso (pVal.FormMode = SAPbouiCOM.BoFormMode.fm_ADD_MODE OrElse pVal.FormMode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                            objForm = objMain.objApplication.Forms.Item(FormUID)
                            Me.DocMatrixLoad(objForm.UniqueID)
                        End If
                    End If
            End Select
        Catch ex As Exception
            If objForm IsNot Nothing Then
                Try : objForm.Freeze(False) : Catch : End Try
            End If
            objMain.objApplication.StatusBar.SetText(ex.Message & "   Handle Form Events", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Public Sub FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByRef BubbleEvent As Boolean)
        Try
            If BusinessObjectInfo.EventType = SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD AndAlso BusinessObjectInfo.BeforeAction = False AndAlso BusinessObjectInfo.ActionSuccess = True Then
                objForm = objMain.objApplication.Forms.Item(BusinessObjectInfo.FormUID)
                objMatrix = objForm.Items.Item("Mtx").Specific
                objMatrix.AutoResizeColumns()
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Sub MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Try
            If pVal.MenuUID = "SBO_DOC" Then
                If pVal.BeforeAction = False Then
                    Me.CreateForm()
                End If
                Exit Sub
            End If

            objForm = objMain.objApplication.Forms.ActiveForm
            If objForm Is Nothing OrElse objForm.TypeEx <> "SBO_DOC" Then Exit Sub
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOC")
            objMatrix = objForm.Items.Item("Mtx").Specific

            Select Case pVal.BeforeAction
                Case True
                    Select Case pVal.MenuUID
                        Case "1293", "Delete Row"
                            If objMatrix.VisualRowCount > 0 AndAlso
                               objMatrix.Columns.Item("Code").Cells.Item(objMatrix.VisualRowCount).Specific.Value.ToString().Trim() = "" AndAlso
                               objMatrix.Columns.Item("Name").Cells.Item(objMatrix.VisualRowCount).Specific.Value.ToString().Trim() = "" AndAlso
                               objMatrix.Columns.Item("DocName").Cells.Item(objMatrix.VisualRowCount).Specific.Value.ToString().Trim() = "" Then
                                oDBs_Head.RemoveRecord(objMatrix.VisualRowCount - 1)
                                objMatrix.DeleteRow(objMatrix.VisualRowCount)
                                objMatrix.FlushToDataSource()
                                BubbleEvent = False
                            Else
                                objMain.objApplication.StatusBar.SetText("Cannot Delete Records", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                                BubbleEvent = False
                            End If
                    End Select

                Case False
                    Select Case pVal.MenuUID
                        Case "1292"
                            Try
                                objForm.Freeze(True)
                                oDBs_Head.InsertRecord(oDBs_Head.Size)
                                oDBs_Head.Offset = oDBs_Head.Size - 1
                                objMatrix.AddRow(1)
                                Dim lastRow As Integer = objMatrix.VisualRowCount
                                oDBs_Head.SetValue("DocEntry", oDBs_Head.Offset, lastRow.ToString())
                                oDBs_Head.SetValue("DocNum", oDBs_Head.Offset, "")
                                oDBs_Head.SetValue("U_DocType", oDBs_Head.Offset, "")
                                oDBs_Head.SetValue("U_DocName", oDBs_Head.Offset, "")
                                oDBs_Head.SetValue("U_Name", oDBs_Head.Offset, "")
                                oDBs_Head.SetValue("U_Status", oDBs_Head.Offset, "N")
                                oDBs_Head.SetValue("Object", oDBs_Head.Offset, "SBO_DOCUDO")
                                oDBs_Head.SetValue("CreateTime", oDBs_Head.Offset, Date.Now.ToString("HHmm"))

                                rs = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                                rs.DoQuery("SELECT ""USERID"" AS ""UserSign"" FROM ""OUSR"" WHERE ""USER_CODE"" = '" & objMain.objCompany.UserName & "'")
                                If rs.RecordCount > 0 Then
                                    oDBs_Head.SetValue("UserSign", oDBs_Head.Offset, rs.Fields.Item("UserSign").Value.ToString())
                                End If
                                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
                                objMatrix.SetLineData(lastRow)
                                objMatrix.Columns.Item("Code").Cells.Item(lastRow).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                                objForm.Freeze(False)
                            Catch ex As Exception
                                Try : objForm.Freeze(False) : Catch : End Try
                                objMain.objApplication.StatusBar.SetText("Unable to complete Add Operation: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                            End Try
                    End Select
            End Select
        Catch ex As Exception
            Try : objForm.Freeze(False) : Catch : End Try
            objMain.objApplication.StatusBar.SetText(ex.Message & "   Handle Menu Events", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Public Sub RightClickEvent(ByRef eventInfo As SAPbouiCOM.ContextMenuInfo, ByRef BubbleEvent As Boolean)
        Try
            If eventInfo.BeforeAction = True Then
                Dim oMenuItem As SAPbouiCOM.MenuItem
                Dim oMenus As SAPbouiCOM.Menus
                Dim oCreationPackage As SAPbouiCOM.MenuCreationParams = objMain.objApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)
                oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING
                objForm = objMain.objApplication.Forms.Item(eventInfo.FormUID)

                objForm.EnableMenu("1292", True)
                If objForm.Mode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE AndAlso objForm.Mode <> SAPbouiCOM.BoFormMode.fm_VIEW_MODE Then
                    If eventInfo.ItemUID = "Mtx" AndAlso eventInfo.ColUID = "No" Then
                        oMenuItem = objMain.objApplication.Menus.Item("1280")
                        oMenus = oMenuItem.SubMenus
                        If Not oMenus.Exists("Delete Row") Then
                            oCreationPackage.UniqueID = "Delete Row"
                            oCreationPackage.String = "Delete Row"
                            oCreationPackage.Enabled = True
                            oMenus.AddEx(oCreationPackage)
                        End If
                    Else
                        oMenuItem = objMain.objApplication.Menus.Item("1280")
                        oMenus = oMenuItem.SubMenus
                        If oMenus.Exists("Delete Row") Then
                            objMain.objApplication.Menus.RemoveEx("Delete Row")
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub
#End Region

#Region "       Validation              "
    Private Function Validate(ByVal FormUID As String) As Boolean
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            objMatrix = objForm.Items.Item("Mtx").Specific
            objMatrix.AutoResizeColumns()

            If objMatrix.RowCount = 0 Then
                objMain.objApplication.StatusBar.SetText("Please Enter the Code", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If

            If objMatrix.Columns.Item("Code").Cells.Item(1).Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please Enter the Code", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If objMatrix.Columns.Item("Name").Cells.Item(1).Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please Enter the Name", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If objMatrix.Columns.Item("DocType").Cells.Item(1).Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please Enter the Doctype", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If objMatrix.Columns.Item("DocName").Cells.Item(1).Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please Enter the DocName", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If

            Dim statusCell As Object = objMatrix.Columns.Item("Status").Cells.Item(1).Specific
            If Not (TypeOf statusCell Is SAPbouiCOM.CheckBox) Then
                If statusCell.Value.ToString().Trim() = "" Then
                    objMain.objApplication.StatusBar.SetText("Please Enter the Status", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                    Return False
                End If
            End If
            Return True
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            Return False
        End Try
    End Function
#End Region

End Class
