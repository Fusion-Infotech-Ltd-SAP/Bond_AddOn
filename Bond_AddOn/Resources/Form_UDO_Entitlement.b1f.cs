using Bond_AddOn.Helper;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Bond_AddOn.Resources
{
    [FormAttribute("FIL_FRM_MH_ENTITLEM", "Resources/Form_UDO_Entitlement.b1f")]
    class Form_UDO_Entitlement : UserFormBase
    {
        public Form_UDO_Entitlement()
        {
        }

        public override void OnInitializeFormEvents()
        {
            this.DataLoadAfter += new DataLoadAfterHandler(this.Form_DataLoadAfter);

        }

        private void OnCustomInitialize()
        {

        }

        private SAPbouiCOM.StaticText STFROMDATE, STBPLID, STTODATE, STBNDLCNSE, STDOCNUM, STISUEDATE, STSTATUS;
        private SAPbouiCOM.EditText ETFROMDATE, ETTODATE, ETBNDLCNSE, ETDOCNUM, ETISUEDATE, ETDOCENTRY;
        private SAPbouiCOM.ComboBox CBBPLID, CBSTATUS;
        private SAPbouiCOM.Matrix MTX01;
        private SAPbouiCOM.Button Add, Cancel;

        public override void OnInitializeComponent()
        {
            this.STFROMDATE = ((SAPbouiCOM.StaticText)(this.GetItem("STFROMDATE").Specific));
            this.STBPLID = ((SAPbouiCOM.StaticText)(this.GetItem("STBPLID").Specific));
            this.STTODATE = ((SAPbouiCOM.StaticText)(this.GetItem("STTODATE").Specific));
            this.STBNDLCNSE = ((SAPbouiCOM.StaticText)(this.GetItem("STBNDLCNSE").Specific));
            this.ETFROMDATE = ((SAPbouiCOM.EditText)(this.GetItem("ETFROMDATE").Specific));
            this.ETTODATE = ((SAPbouiCOM.EditText)(this.GetItem("ETTODATE").Specific));
            this.CBBPLID = ((SAPbouiCOM.ComboBox)(this.GetItem("CBBPLID").Specific));
            this.ETBNDLCNSE = ((SAPbouiCOM.EditText)(this.GetItem("ETBNDLCNSE").Specific));
            this.STDOCNUM = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCNUM").Specific));
            this.STISUEDATE = ((SAPbouiCOM.StaticText)(this.GetItem("STISUEDATE").Specific));
            this.STSTATUS = ((SAPbouiCOM.StaticText)(this.GetItem("STSTATUS").Specific));
            this.ETDOCNUM = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCNUM").Specific));
            this.ETISUEDATE = ((SAPbouiCOM.EditText)(this.GetItem("ETISUEDATE").Specific));
            this.CBSTATUS = ((SAPbouiCOM.ComboBox)(this.GetItem("CBSTATUS").Specific));
            this.ETDOCENTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCENTRY").Specific));
            this.MTX01 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX01").Specific));
            this.MTX01.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.MTX01_ChooseFromListAfter);
            this.Add = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Add.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Add_PressedBefore);
            this.Add.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.Add_PressedAfter);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }

        private void MTX01_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

                if (cflArg.SelectedObjects == null || cflArg.SelectedObjects.Rows.Count == 0)
                    return;
                {
                    SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX01").Specific;
                    SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;

                    if (cflArg.ItemUID == "MTX01" && cflArg.SelectedObjects.UniqueID == "CFLITEM")
                    {
                        string Code = dt.GetValue("Code", 0).ToString().Trim();
                        string Name = dt.GetValue("U_ITEMNAME", 0).ToString().Trim();

                        oMatrix.SetCellWithoutValidation(pVal.Row, "CLITEMCODE", Code);
                        oMatrix.SetCellWithoutValidation(pVal.Row, "CLITEMNAME", Name);

                        SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_MR_ENTITLEM");
                        int lastRow = oMatrix.RowCount;
                        SAPbouiCOM.EditText etItemNo = (SAPbouiCOM.EditText)oMatrix.Columns.Item("CLITEMCODE").Cells.Item(lastRow).Specific;

                        string itemNo = etItemNo.Value.Trim();

                        if (!string.IsNullOrEmpty(itemNo))
                        {
                            Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                        }

                        if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;

                        oMatrix.AutoResizeColumns();
                    }
                }
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError("Error: " + ex.Message);
            }

        }

        private void Add_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal,out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                bool hasItemCode = false;
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
                string fromDate = oform.DataSources.DBDataSources.Item("@FIL_MH_ENTITLEM").GetValue("U_FROMDATE", 0);
                string toDate = oform.DataSources.DBDataSources.Item("@FIL_MH_ENTITLEM").GetValue("U_TODATE", 0);

                for (int row = 1; row <= MTX01.RowCount; row++)
                {
                    string itemCode = ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLITEMCODE").Cells.Item(row).Specific).Value.Trim();

                    if (!string.IsNullOrEmpty(itemCode))
                    {
                        hasItemCode = true;
                        break;
                    }
                }


                if (string.IsNullOrWhiteSpace(fromDate)) 
                { 
                    Global.GFunc.ShowError("Please select From Date.");
                    oform.ActiveItem = "ETFROMDATE";
                    BubbleEvent = false; 
                    return; }

                if (string.IsNullOrWhiteSpace(toDate))
                { 
                    Global.GFunc.ShowError("Please select To Date.");
                    oform.ActiveItem = "ETTODATE"; 
                    BubbleEvent = false; 
                    return; }

                if (!hasItemCode)
                {
                    Global.GFunc.ShowError("Please enter at least one Bond Item Code.");
                    BubbleEvent = false;
                    return;
                }

                if (oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
                {
                    try
                    {
                        oform.Freeze(true);

                        SAPbouiCOM.DBDataSource oDB = oform.DataSources.DBDataSources.Item("@FIL_MR_ENTITLEM");
                        int rowCount = MTX01.VisualRowCount;

                        if (rowCount > 0)
                        {
                            MTX01.FlushToDataSource();

                            string lastItemCode = oDB.GetValue("U_ITEMCODE", rowCount - 1).Trim();

                            if (string.IsNullOrEmpty(lastItemCode))
                            {
                                MTX01.DeleteRow(rowCount);
                                oDB.RemoveRecord(rowCount - 1);
                            }
                        }
                    }
                    finally
                    {
                        oform.Freeze(false);
                    }
                }
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError(ex.Message);
                BubbleEvent = false;
            }
        }

        private void Add_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForm = null;

            try
            {
                oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                {
                    oForm.Freeze(true);
                    Menu objMenu = new Menu();
                    objMenu.LoadEntitlementFormData(oForm);
                    oForm.Freeze(false);
                }
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError("Entitlement row add error: " + ex.Message);
            }
            finally
            {
                if (oForm != null)
                    oForm.Freeze(false);
            }
        }

        private void Form_DataLoadAfter(ref SAPbouiCOM.BusinessObjectInfo pVal)
        {
            SAPbouiCOM.Form oForm = null;

            try
            {
                oForm = Global.G_UI_Application.Forms.Item(pVal.FormUID);
                oForm.Freeze(true);

                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX01").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_MR_ENTITLEM");

                int lastRow = oMatrix.RowCount;

                if (lastRow == 0)
                {
                    Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, 1, "");
                    return;
                }

                string lastValue = DBDataSourceLine.GetValue("U_ITEMCODE", lastRow - 1).Trim();

                if (!string.IsNullOrEmpty(lastValue))
                {
                    Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                    oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE;
                }
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError("Entitlement data load error: " + ex.Message);
            }
            finally
            {
                if (oForm != null)
                    oForm.Freeze(false);
            }
        }

    }
}
