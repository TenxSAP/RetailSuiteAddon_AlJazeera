Public Class CompanyDocuments

#Region "       Declaration             "
    Public objForm As SAPbouiCOM.Form
    Dim oDBs_Head, oDBs_Details1, oDBs_Details2 As SAPbouiCOM.DBDataSource
    Dim objMatrix, objMatrix2 As SAPbouiCOM.Matrix
    Dim objComboBox As SAPbouiCOM.ComboBox
    Public rs As SAPbobsCOM.Recordset
    Dim MATRIXS As String = ""
    Dim isBrowsingAttachment As Boolean = False
#End Region

#Region "       Create Form             "
    Sub CreateForm()
        Try
            objMain.objUtilities.LoadForm("CompanyDocuments.xml", "SBO_DOCS", ResourceType.Embeded)
            Dim batchResults As String = objMain.objApplication.GetLastBatchResults()
            objForm = objMain.objApplication.Forms.GetForm("SBO_DOCS", objMain.objApplication.Forms.ActiveForm.TypeCount)
            objForm.Freeze(True)

            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOCS")
            oDBs_Details1 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C0")
            oDBs_Details2 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C1")

            Try
                objMatrix = objForm.Items.Item("Mtx").Specific
                objMatrix2 = objForm.Items.Item("Mtx2").Specific
            Catch exItem As Exception
                objMain.objUtilities.Write_Log("CompanyDocuments BatchResults: " & batchResults)
                objMain.objApplication.MessageBox("CompanyDocuments form XML error: " & exItem.Message & Environment.NewLine & batchResults)
                Throw
            End Try

            objForm.DataBrowser.BrowseBy = "DocNum"
            objForm.EnableMenu("1282", True)
            objForm.EnableMenu("1292", True)
            objForm.EnableMenu("1293", True)

            Me.AttachDocTypeCFL(objForm.UniqueID)
            Me.CellsMasking(objForm.UniqueID)
            Me.SetDefault(objForm.UniqueID)

            objForm.Freeze(False)
            objMain.objApplication.StatusBar.SetText("Successfully initialized, Please proceed...", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)
        Catch ex As Exception
            Try : objForm.Freeze(False) : Catch : End Try
            objMain.objApplication.StatusBar.SetText("Loading Form is not completed: " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub
#End Region

#Region "       Cells Masking           "
    Sub CellsMasking(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)

            objForm.Items.Item("DocNum").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, -1, SAPbouiCOM.BoModeVisualBehavior.mvb_False)
            objForm.Items.Item("DocNum").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, 4, SAPbouiCOM.BoModeVisualBehavior.mvb_True)
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub
#End Region

#Region "       Set Default             "
    Sub SetDefault(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            objForm.Freeze(True)

            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOCS")
            oDBs_Details1 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C0")
            oDBs_Details2 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C1")

            objMatrix = objForm.Items.Item("Mtx").Specific
            objMatrix2 = objForm.Items.Item("Mtx2").Specific

            oDBs_Head.SetValue("DocNum", oDBs_Head.Offset, Me.GetNextDocNum())
            oDBs_Head.SetValue("U_Date", oDBs_Head.Offset, DateTime.Now.ToString("yyyyMMdd"))

            objMatrix.Clear()
            oDBs_Details1.Clear()
            objMatrix.FlushToDataSource()
            Me.SetNewLine(objForm.UniqueID)

            objMatrix2.Clear()
            oDBs_Details2.Clear()
            objMatrix2.FlushToDataSource()
            Me.SetNewLine2(objForm.UniqueID)

            objForm.Items.Item("Delete").Enabled = False
            objForm.PaneLevel = 1
            objForm.Items.Item("Item_13").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            objForm.Freeze(False)
        Catch ex As Exception
            Try : objForm.Freeze(False) : Catch : End Try
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Public Function GetNextDocNum() As Integer
        Dim Str As String
        Dim oRs As SAPbobsCOM.Recordset
        Dim DocNum As Integer = 1
        oRs = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        If objMain.objCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB Then
            Str = "SELECT " + IsNull + "(MAX(TO_INTEGER(""DocNum"")),0)+1 FROM ""@SBO_DOCS"""
        Else
            Str = "SELECT ISNULL(MAX(CAST(""DocNum"" AS int)),0)+1 FROM ""@SBO_DOCS"""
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

#Region "       Set New Line            "
    Sub SetNewLine(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Details1 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C0")
            objMatrix = objForm.Items.Item("Mtx").Specific

            objMatrix.AddRow()
            oDBs_Details1.SetValue("LineId", oDBs_Details1.Offset, objMatrix.VisualRowCount)
            oDBs_Details1.SetValue("U_DocType", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_DocName", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_LcNo", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_MemNo", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_CompName", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_TrName", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_Year", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_Reg", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_MemSince", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_IssDate", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_CIssDate", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_ExpDate", oDBs_Details1.Offset, "")
            oDBs_Details1.SetValue("U_Rmks", oDBs_Details1.Offset, "")
            objMatrix.SetLineData(objMatrix.VisualRowCount)
            objMatrix.AutoResizeColumns()
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Sub SetNewLine2(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Details2 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C1")
            objMatrix2 = objForm.Items.Item("Mtx2").Specific

            objMatrix2.AddRow()
            oDBs_Details2.SetValue("LineId", oDBs_Details2.Offset, objMatrix2.VisualRowCount)
            oDBs_Details2.SetValue("U_TP", oDBs_Details2.Offset, "")
            oDBs_Details2.SetValue("U_AtchDate", oDBs_Details2.Offset, "")
            oDBs_Details2.SetValue("U_FreeText", oDBs_Details2.Offset, "")
            oDBs_Details2.SetValue("U_FName", oDBs_Details2.Offset, "")
            objMatrix2.SetLineData(objMatrix2.VisualRowCount)
            objMatrix2.FlushToDataSource()
            objMatrix2.AutoResizeColumns()
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub
#End Region

#Region "       Events                  "
    Sub MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Try
            If pVal.MenuUID = "SBO_DOCS" And pVal.BeforeAction = False Then
                Me.CreateForm()

            ElseIf pVal.MenuUID = "1281" And pVal.BeforeAction = False Then
                objForm = objMain.objApplication.Forms.ActiveForm
                objForm.Items.Item("Delete").Enabled = False

            ElseIf pVal.MenuUID = "1282" And pVal.BeforeAction = False Then
                objForm = objMain.objApplication.Forms.ActiveForm
                Me.SetDefault(objForm.UniqueID)

            ElseIf pVal.MenuUID = "1292" And pVal.BeforeAction = False Then
                objForm = objMain.objApplication.Forms.ActiveForm
                If MATRIXS = "Mtx2" OrElse objForm.PaneLevel = 2 Then
                    Me.SetNewLine2(objForm.UniqueID)
                Else
                    Me.SetNewLine(objForm.UniqueID)
                End If

            ElseIf (pVal.MenuUID = "1293" OrElse pVal.MenuUID = "Delete Row") And pVal.BeforeAction = False Then
                objForm = objMain.objApplication.Forms.ActiveForm
                If MATRIXS = "Mtx2" OrElse objForm.PaneLevel = 2 Then
                    Me.DeleteSelectedRows(objForm.UniqueID, "Mtx2", "@SBO_DOCS_C1")
                    Me.DisableDeleteButton(objForm)
                Else
                    Me.DeleteSelectedRows(objForm.UniqueID, "Mtx", "@SBO_DOCS_C0")
                End If
            End If
        Catch ex As Exception
            Try : objForm.Freeze(False) : Catch : End Try
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Sub ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Try
            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS,
                     SAPbouiCOM.BoEventTypes.et_CLICK,
                     SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST,
                     SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK,
                     SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED
                Case Else
                    Exit Sub
            End Select

            objForm = objMain.objApplication.Forms.Item(FormUID)
            If objForm.Items.Count = 0 Then Exit Sub
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOCS")
            oDBs_Details1 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C0")
            oDBs_Details2 = objForm.DataSources.DBDataSources.Item("@SBO_DOCS_C1")
            objMatrix = objForm.Items.Item("Mtx").Specific
            objMatrix2 = objForm.Items.Item("Mtx2").Specific

            Select Case pVal.EventType
                Case SAPbouiCOM.BoEventTypes.et_LOST_FOCUS
                    If pVal.BeforeAction = False AndAlso pVal.FormMode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE Then
                        If pVal.ItemUID = "Mtx" AndAlso pVal.ColUID = "DocType" Then
                            If pVal.Row = objMatrix.VisualRowCount AndAlso objMatrix.Columns.Item("DocType").Cells.Item(pVal.Row).Specific.Value.ToString().Trim() <> "" Then
                                Me.SetNewLine(FormUID)
                            End If
                        End If
                        If pVal.ItemUID = "Mtx2" AndAlso (pVal.ColUID = "TP" OrElse pVal.ColUID = "Col_3") Then
                            If pVal.Row > 0 AndAlso pVal.Row <= objMatrix2.VisualRowCount AndAlso pVal.FormMode <> SAPbouiCOM.BoFormMode.fm_VIEW_MODE Then
                                If pVal.Row = objMatrix2.VisualRowCount AndAlso objMatrix2.Columns.Item(pVal.ColUID).Cells.Item(pVal.Row).Specific.Value.ToString().Trim() <> "" Then
                                    Me.SetNewLine2(FormUID)
                                End If
                            End If
                        End If
                    End If

                Case SAPbouiCOM.BoEventTypes.et_CLICK
                    If pVal.BeforeAction = False Then
                        If pVal.ItemUID = "Mtx" OrElse pVal.ItemUID = "Mtx2" Then
                            MATRIXS = pVal.ItemUID
                        End If

                        If pVal.ItemUID = "Mtx2" Then
                            Dim hasSelection As Boolean = False
                            If objForm.Mode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE AndAlso objForm.Mode <> SAPbouiCOM.BoFormMode.fm_VIEW_MODE Then
                                For k As Integer = 1 To objMatrix2.RowCount
                                    If objMatrix2.IsRowSelected(k) Then
                                        hasSelection = True
                                        Exit For
                                    End If
                                Next
                            End If
                            If hasSelection Then
                                objForm.Items.Item("Delete").Enabled = True
                            Else
                                Me.DisableDeleteButton(objForm)
                            End If
                        End If
                    End If

                Case SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST
                    Dim oCFL As SAPbouiCOM.ChooseFromList
                    Dim CFLEvent As SAPbouiCOM.IChooseFromListEvent = pVal
                    Dim CFL_Id As String = CFLEvent.ChooseFromListUID
                    oCFL = objForm.ChooseFromLists.Item(CFL_Id)
                    Dim oDT As SAPbouiCOM.DataTable = CFLEvent.SelectedObjects

                    If Not (oDT Is Nothing) AndAlso pVal.FormMode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE AndAlso pVal.BeforeAction = False Then
                        If pVal.FormMode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
                            objForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
                        End If

                        If oCFL.UniqueID = "CFL_BR" Then
                            oDBs_Head.SetValue("U_Branch", 0, oDT.GetValue("BPLName", 0).ToString())
                        End If

                        If oCFL.UniqueID = "CFL_DOC" Then
                            Try
                                oDBs_Details1.SetValue("LineId", oDBs_Details1.Offset, pVal.Row)
                                oDBs_Details1.SetValue("U_DocType", oDBs_Details1.Offset, oDT.GetValue("U_DocType", 0).ToString())
                                oDBs_Details1.SetValue("U_DocName", oDBs_Details1.Offset, oDT.GetValue("U_DocName", 0).ToString())
                                oDBs_Details1.SetValue("U_LcNo", oDBs_Details1.Offset, objMatrix.Columns.Item("LcNo").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_MemNo", oDBs_Details1.Offset, objMatrix.Columns.Item("MemNo").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_CompName", oDBs_Details1.Offset, objMatrix.Columns.Item("CompName").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_TrName", oDBs_Details1.Offset, objMatrix.Columns.Item("TrName").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_Year", oDBs_Details1.Offset, objMatrix.Columns.Item("Year").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_Reg", oDBs_Details1.Offset, objMatrix.Columns.Item("Reg").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_MemSince", oDBs_Details1.Offset, objMatrix.Columns.Item("MemSince").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_IssDate", oDBs_Details1.Offset, objMatrix.Columns.Item("IssDate").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_CIssDate", oDBs_Details1.Offset, objMatrix.Columns.Item("CIssDate").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_ExpDate", oDBs_Details1.Offset, objMatrix.Columns.Item("ExpDate").Cells.Item(pVal.Row).Specific.Value.ToString())
                                oDBs_Details1.SetValue("U_Rmks", oDBs_Details1.Offset, objMatrix.Columns.Item("Rmks").Cells.Item(pVal.Row).Specific.Value.ToString())
                                objMatrix.SetLineData(pVal.Row)
                                If pVal.Row = objMatrix.VisualRowCount Then
                                    Me.SetNewLine(FormUID)
                                End If
                            Catch ex As Exception
                                objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                            End Try
                        End If
                    End If

                Case SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK
                    If pVal.ItemUID = "Mtx2" AndAlso pVal.ColUID = "TP" AndAlso pVal.BeforeAction = True Then
                        ' Suppress SAP Business One's built-in st_Link file browser so only one dialog opens.
                        BubbleEvent = False
                        If Not isBrowsingAttachment AndAlso pVal.FormMode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE AndAlso pVal.FormMode <> SAPbouiCOM.BoFormMode.fm_VIEW_MODE Then
                            If pVal.Row > 0 AndAlso pVal.Row <= objMatrix2.VisualRowCount Then
                                isBrowsingAttachment = True
                                Try
                                    Dim fullPath As String = Me.SelectAttachmentFile()
                                    If fullPath <> "" Then
                                        If fullPath.Length > 250 Then
                                            objMain.objApplication.StatusBar.SetText("Target path exceeds maximum length (250 characters).", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                                            Exit Select
                                        End If

                                        Dim filename As String = System.IO.Path.GetFileName(fullPath)
                                        If filename.Length > 50 Then
                                            filename = filename.Substring(0, 50)
                                        End If

                                        objForm.Freeze(True)
                                        Try
                                            objMatrix2.GetLineData(pVal.Row)
                                            oDBs_Details2.SetValue("LineId", oDBs_Details2.Offset, pVal.Row.ToString())
                                            oDBs_Details2.SetValue("U_TP", oDBs_Details2.Offset, fullPath)
                                            oDBs_Details2.SetValue("U_FName", oDBs_Details2.Offset, filename)
                                            oDBs_Details2.SetValue("U_AtchDate", oDBs_Details2.Offset, DateTime.Now.ToString("yyyyMMdd"))
                                            oDBs_Details2.SetValue("U_FreeText", oDBs_Details2.Offset, objMatrix2.Columns.Item("Col_3").Cells.Item(pVal.Row).Specific.Value.ToString())
                                            objMatrix2.SetLineData(pVal.Row)
                                            objMatrix2.FlushToDataSource()

                                            If objForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
                                                objForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
                                            End If
                                            If pVal.Row = objMatrix2.VisualRowCount Then
                                                Me.SetNewLine2(FormUID)
                                            Else
                                                objMatrix2.AutoResizeColumns()
                                            End If
                                        Finally
                                            objForm.Freeze(False)
                                        End Try
                                    End If
                                Finally
                                    isBrowsingAttachment = False
                                End Try
                            End If
                        End If
                    End If

                Case SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED
                    If pVal.ItemUID = "Item_13" AndAlso pVal.BeforeAction = False Then
                        MATRIXS = "Mtx"
                        objForm.PaneLevel = 1
                        objMatrix.AutoResizeColumns()
                    End If

                    If pVal.ItemUID = "Item_14" AndAlso pVal.BeforeAction = False Then
                        MATRIXS = "Mtx2"
                        objForm.PaneLevel = 2
                        objMatrix2.AutoResizeColumns()
                    End If

                    If pVal.ItemUID = "Delete" AndAlso pVal.BeforeAction = False Then
                        If objForm.Mode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE AndAlso objForm.Mode <> SAPbouiCOM.BoFormMode.fm_VIEW_MODE Then
                            Me.DeleteSelectedRows(FormUID, "Mtx2", "@SBO_DOCS_C1")
                            Me.DisableDeleteButton(objForm)
                        End If
                    End If

                    If pVal.ItemUID = "1" AndAlso pVal.BeforeAction = True AndAlso (objForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE OrElse objForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE) Then
                        Try
                            If Me.Validate(objForm.UniqueID) = False Then
                                BubbleEvent = False
                            End If
                        Catch ex As Exception
                            BubbleEvent = False
                            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                        End Try
                    End If

                    If pVal.ItemUID = "1" AndAlso pVal.BeforeAction = False AndAlso pVal.ActionSuccess = True AndAlso pVal.FormMode = SAPbouiCOM.BoFormMode.fm_ADD_MODE Then
                        Dim Query As String = "SELECT MAX(""DocNum"") FROM ""@SBO_DOCS"""
                        rs = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                        rs.DoQuery(Query)
                        If rs.RecordCount > 0 Then
                            objForm.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                            objForm.Items.Item("DocNum").Specific.Value = rs.Fields.Item(0).Value
                            objForm.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                        End If
                    End If
            End Select
        Catch ex As Exception
            Try : objForm.Freeze(False) : Catch : End Try
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Public Sub FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByRef BubbleEvent As Boolean)
        Try
            If BusinessObjectInfo.EventType = SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD AndAlso BusinessObjectInfo.BeforeAction = False AndAlso BusinessObjectInfo.ActionSuccess = True Then
                objForm = objMain.objApplication.Forms.Item(BusinessObjectInfo.FormUID)
                objMatrix = objForm.Items.Item("Mtx").Specific
                objMatrix2 = objForm.Items.Item("Mtx2").Specific
                objMatrix.AutoResizeColumns()
                objMatrix2.AutoResizeColumns()
                objForm.Items.Item("Delete").Enabled = False
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Public Sub RightClickEvent(ByRef eventInfo As SAPbouiCOM.ContextMenuInfo, ByRef BubbleEvent As Boolean)
        Try
            If eventInfo.BeforeAction = True Then
                objForm = objMain.objApplication.Forms.Item(eventInfo.FormUID)

                If eventInfo.ItemUID = "Mtx" OrElse eventInfo.ItemUID = "Mtx2" Then
                    MATRIXS = eventInfo.ItemUID
                End If

                Dim allowRowEdit As Boolean = (objForm.Mode <> SAPbouiCOM.BoFormMode.fm_FIND_MODE AndAlso objForm.Mode <> SAPbouiCOM.BoFormMode.fm_VIEW_MODE)
                objForm.EnableMenu("1292", allowRowEdit)
                objForm.EnableMenu("1293", allowRowEdit)

                ' Remove any lingering custom "Delete Row" menu item so only built-in menu 1293 is shown.
                Dim oMenuItem As SAPbouiCOM.MenuItem = objMain.objApplication.Menus.Item("1280")
                Dim oMenus As SAPbouiCOM.Menus = oMenuItem.SubMenus
                If oMenus.Exists("Delete Row") Then
                    Try
                        oMenus.RemoveEx("Delete Row")
                    Catch
                        Try : objMain.objApplication.Menus.RemoveEx("Delete Row") : Catch : End Try
                    End Try
                End If
            End If
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub
#End Region

#Region "       Helpers & Validation    "
    Private Sub AttachDocTypeCFL(ByVal FormUID As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            Dim oRsCFL As SAPbobsCOM.Recordset = objMain.objCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            oRsCFL.DoQuery("SELECT ""Code"" FROM ""OUDO"" WHERE ""Code"" = 'SBO_DOCUDO'")
            If oRsCFL.RecordCount > 0 Then
                Dim oCFLs As SAPbouiCOM.ChooseFromListCollection = objForm.ChooseFromLists
                Dim oCFLCreationParams As SAPbouiCOM.ChooseFromListCreationParams = objMain.objApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams)
                oCFLCreationParams.MultiSelection = False
                oCFLCreationParams.ObjectType = "SBO_DOCUDO"
                oCFLCreationParams.UniqueID = "CFL_DOC"
                oCFLs.Add(oCFLCreationParams)

                objMatrix = objForm.Items.Item("Mtx").Specific
                Dim oCol As SAPbouiCOM.Column = objMatrix.Columns.Item("DocType")
                oCol.ChooseFromListUID = "CFL_DOC"
                oCol.ChooseFromListAlias = "DocType"
            End If
        Catch ex As Exception
        End Try
    End Sub
    ''' <summary>
    ''' Opens a file selection dialog on a dedicated STA thread using a same-thread hidden owner form
    ''' so the dialog appears in front of SAP Business One without cross-process modal deadlocks.
    ''' </summary>
    Private Function SelectAttachmentFile() As String
        Dim selectedPath As String = ""
        Dim dialogError As Exception = Nothing

        Dim browserThread As New Threading.Thread(
            Sub()
                Try
                    Using ownerForm As New System.Windows.Forms.Form()
                        ownerForm.TopMost = True
                        ownerForm.ShowInTaskbar = False
                        ownerForm.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None
                        ownerForm.Opacity = 0
                        ownerForm.Size = New System.Drawing.Size(1, 1)
                        ownerForm.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
                        ownerForm.Show()
                        ownerForm.Activate()

                        Using openFile As New System.Windows.Forms.OpenFileDialog()
                            openFile.Multiselect = False
                            openFile.Filter = "All files (*.*)|*.*"
                            openFile.FilterIndex = 1
                            openFile.RestoreDirectory = True
                            openFile.Title = "Select Attachment File"

                            If openFile.ShowDialog(ownerForm) = System.Windows.Forms.DialogResult.OK Then
                                selectedPath = openFile.FileName
                            End If
                        End Using
                    End Using
                Catch ex As Exception
                    dialogError = ex
                End Try
            End Sub)

        browserThread.IsBackground = True
        browserThread.SetApartmentState(Threading.ApartmentState.STA)
        browserThread.Start()
        browserThread.Join()

        If dialogError IsNot Nothing Then
            objMain.objApplication.StatusBar.SetText(dialogError.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            Return ""
        End If

        Return selectedPath
    End Function

    ''' <summary>
    ''' Moves focus off the Delete button if needed before disabling it so SAP UI API does not reject disabling a focused item.
    ''' </summary>
    Private Sub DisableDeleteButton(ByVal Form As SAPbouiCOM.Form)
        Try
            Dim oMtx2 As SAPbouiCOM.Matrix = Form.Items.Item("Mtx2").Specific
            If Form.ActiveItem = "Delete" AndAlso oMtx2.VisualRowCount > 0 Then
                oMtx2.Columns.Item("Col_3").Cells.Item(1).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            End If
        Catch
        End Try
        Try
            Form.Items.Item("Delete").Enabled = False
        Catch
        End Try
    End Sub

    Private Function IsDataSourceRowEmpty(ByVal oDBSource As SAPbouiCOM.DBDataSource, ByVal index As Integer, ByVal MatrixUID As String) As Boolean
        Dim fields As String()
        If MatrixUID = "Mtx2" Then
            fields = New String() {"U_TP", "U_FName", "U_AtchDate", "U_FreeText"}
        Else
            fields = New String() {"U_DocType", "U_DocName", "U_LcNo", "U_MemNo", "U_CompName", "U_TrName", "U_Year", "U_Reg", "U_MemSince", "U_IssDate", "U_CIssDate", "U_ExpDate", "U_Rmks"}
        End If

        For Each fieldName As String In fields
            If oDBSource.GetValue(fieldName, index).Trim() <> "" Then
                Return False
            End If
        Next
        Return True
    End Function

    Private Function HasDuplicateTrailingEmptyRows(ByVal oMatrix As SAPbouiCOM.Matrix, ByVal MatrixUID As String) As Boolean
        If oMatrix.VisualRowCount < 2 Then Return False
        Dim cols As String()
        If MatrixUID = "Mtx2" Then
            cols = New String() {"TP", "FName", "AtchDate", "Col_3"}
        Else
            cols = New String() {"DocType", "DocName", "LcNo", "MemNo", "CompName", "TrName", "Year", "Reg", "MemSince", "IssDate", "CIssDate", "ExpDate", "Rmks"}
        End If

        For r As Integer = oMatrix.VisualRowCount - 1 To oMatrix.VisualRowCount
            For Each colUID As String In cols
                If oMatrix.Columns.Item(colUID).Cells.Item(r).Specific.Value.ToString().Trim() <> "" Then
                    Return False
                End If
            Next
        Next
        Return True
    End Function

    Private Sub DeleteSelectedRows(ByVal FormUID As String, ByVal MatrixUID As String, ByVal TableName As String)
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            Dim oMatrix As SAPbouiCOM.Matrix = objForm.Items.Item(MatrixUID).Specific
            Dim oDBSource As SAPbouiCOM.DBDataSource = objForm.DataSources.DBDataSources.Item(TableName)

            objForm.Freeze(True)
            Try
                Dim hasDeleted As Boolean = False
                For k As Integer = oMatrix.RowCount To 1 Step -1
                    If oMatrix.IsRowSelected(k) Then
                        oMatrix.DeleteRow(k)
                        hasDeleted = True
                    End If
                Next

                ' Built-in menu 1293 may have already deleted the row before BeforeAction = False, leaving LineId gaps.
                Dim needsLineIdRefresh As Boolean = False
                If oMatrix.VisualRowCount > 0 Then
                    For r As Integer = 1 To oMatrix.VisualRowCount
                        If oMatrix.Columns.Item("#").Cells.Item(r).Specific.Value.ToString().Trim() <> r.ToString() Then
                            needsLineIdRefresh = True
                            Exit For
                        End If
                    Next
                End If

                Dim hasExtraEmptyRows As Boolean = Me.HasDuplicateTrailingEmptyRows(oMatrix, MatrixUID)

                If hasDeleted OrElse oMatrix.VisualRowCount = 0 OrElse needsLineIdRefresh OrElse hasExtraEmptyRows Then
                    If oMatrix.VisualRowCount = 0 Then
                        oDBSource.Clear()
                        If MatrixUID = "Mtx2" Then
                            Me.SetNewLine2(FormUID)
                        Else
                            Me.SetNewLine(FormUID)
                        End If
                    Else
                        oMatrix.FlushToDataSource()
                        While oDBSource.Size > 1 AndAlso Me.IsDataSourceRowEmpty(oDBSource, oDBSource.Size - 1, MatrixUID) AndAlso Me.IsDataSourceRowEmpty(oDBSource, oDBSource.Size - 2, MatrixUID)
                            oDBSource.RemoveRecord(oDBSource.Size - 1)
                        End While
                        For k As Integer = 0 To oDBSource.Size - 1
                            oDBSource.SetValue("LineId", k, (k + 1).ToString())
                        Next
                        oMatrix.LoadFromDataSource()
                    End If

                    If objForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
                        objForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
                    End If
                End If
            Finally
                objForm.Freeze(False)
            End Try
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        End Try
    End Sub

    Private Function Validate(ByVal FormUID As String) As Boolean
        Try
            objForm = objMain.objApplication.Forms.Item(FormUID)
            oDBs_Head = objForm.DataSources.DBDataSources.Item("@SBO_DOCS")
            objMatrix = objForm.Items.Item("Mtx").Specific
            objMatrix.AutoResizeColumns()
            objMatrix2 = objForm.Items.Item("Mtx2").Specific
            objMatrix2.AutoResizeColumns()

            If objMatrix.RowCount = 0 OrElse objMatrix.Columns.Item("DocType").Cells.Item(1).Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please Enter the Content Table", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If objForm.Items.Item("Code").Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please enter the Code", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If objForm.Items.Item("Name").Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please Enter the name", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If objForm.Items.Item("Branch").Specific.Value.ToString().Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please enter the branch", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If oDBs_Head.GetValue("U_Date", oDBs_Head.Offset).Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please enter the Date", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            If oDBs_Head.GetValue("U_Status", oDBs_Head.Offset).Trim() = "" Then
                objMain.objApplication.StatusBar.SetText("Please enter the status", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
                Return False
            End If
            Return True
        Catch ex As Exception
            objMain.objApplication.StatusBar.SetText(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            Return False
        End Try
    End Function
#End Region

End Class
