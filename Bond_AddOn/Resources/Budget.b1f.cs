using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using Bond_AddOn.Helper;

namespace Bond_AddOn.Resources
{
    [FormAttribute("Bond_AddOn.Resources.Budget", "Resources/Budget.b1f")]
    class Budget : UserFormBase
    {
        public Budget()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("STFISYER").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("ETFISYER").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCNUM").Specific));
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("CBSERIES").Specific));
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCNUM").Specific));
            this.EditText2 = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCENTRY").Specific));
            this.Matrix0 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX_01").Specific));
            this.Matrix0.LostFocusAfter += new SAPbouiCOM._IMatrixEvents_LostFocusAfterEventHandler(this.Matrix0_LostFocusAfter);
            this.Matrix0.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.Matrix0_ChooseFromListAfter);
            this.Matrix0.ComboSelectAfter += new SAPbouiCOM._IMatrixEvents_ComboSelectAfterEventHandler(this.Matrix0_ComboSelectAfter);
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Button0.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Button0_PressedBefore);
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
            this.DataLoadAfter += new DataLoadAfterHandler(this.Form_DataLoadAfter);

        }

        private SAPbouiCOM.StaticText StaticText0;

        private void OnCustomInitialize()
        {

        }

        private SAPbouiCOM.EditText EditText0;
        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.EditText EditText1;
        private SAPbouiCOM.EditText EditText2;
        private SAPbouiCOM.Matrix Matrix0;
        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.Button Button1;

        private void Matrix0_ComboSelectAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item("FIL_FRM_DH_BUDGET");
            SAPbouiCOM.Matrix oMatrix =
                (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_01").Specific;

            int row = pVal.Row;
            SAPbouiCOM.DBDataSource oDBR = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");
            if (pVal.ItemUID == "MTX_01" && pVal.ColUID == "CLMONTHB")
            {


                SAPbouiCOM.ComboBox oCombo =
                    (SAPbouiCOM.ComboBox)oMatrix.Columns.Item("CLMONTHB")
                        .Cells.Item(row).Specific;

                string selValue = oCombo.Selected.Value;
                oForm.Items.Item("ETFISYER").Click();

                // Enable / Disable fields
                SAPbouiCOM.CommonSetting common = oMatrix.CommonSetting;

                if (selValue == "Y")
                {
                    common.SetCellEditable(row, oMatrix.Columns.Count - 15, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 14, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 13, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 12, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 11, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 10, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 9, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 8, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 7, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 6, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 5, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 4, true);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 3, false);
                }
                else if (selValue == "N")
                {
                    common.SetCellEditable(row, oMatrix.Columns.Count - 15, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 14, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 13, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 12, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 11, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 10, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 9, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 8, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 7, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 6, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 5, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 4, false);
                    common.SetCellEditable(row, oMatrix.Columns.Count - 3, true);
                }
            }
            else if (pVal.ItemUID == "MTX_01" && pVal.ColUID == "CLBDGTIR")
            {
                AddRow_Item(oForm);
                //Global.GFunc.SetNewLine(oMatrix, oDBR, 1, "");
            }

        }
        //private static void AddRow_Item(SAPbouiCOM.Form pForm)
        //{
        //    //oForm.Freeze(true);
        //    pForm.Freeze(true);
        //    SAPbouiCOM.DBDataSource oDataSource = (SAPbouiCOM.DBDataSource)pForm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");
        //    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX_01").Specific;
        //    oMatrix.FlushToDataSource();
        //    oDataSource.InsertRecord(oDataSource.Size);
        //    if (oDataSource.Size > 1)
        //        for (int i = oDataSource.Size - 2; i >= 0; i--)
        //        {
        //            if (oDataSource.GetValue("U_BDGTLDGR", i) == "")
        //                oDataSource.RemoveRecord(i);
        //            else
        //                break;
        //        }
        //    for (int i = 0; i < oDataSource.Size; i++)
        //    {
        //        oDataSource.SetValue("LineId", i, (i + 1).ToString());
        //    }
        //    oMatrix.Clear();
        //    oMatrix.LoadFromDataSource();
        //    //oForm.Freeze(false);
        //    pForm.Freeze(false);
        //}

        private static void AddRow_Item(SAPbouiCOM.Form pForm)
        {
            try
            {
                pForm.Freeze(true);

                SAPbouiCOM.DBDataSource oDataSource =
                    pForm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");

                SAPbouiCOM.Matrix oMatrix =
                    (SAPbouiCOM.Matrix)pForm.Items.Item("MTX_01").Specific;

                oMatrix.FlushToDataSource();

                // Remove blank rows from bottom
                for (int i = oDataSource.Size - 1; i >= 0; i--)
                {
                    string ledger = oDataSource.GetValue("U_BDGTLDGR", i).Trim();

                    if (string.IsNullOrWhiteSpace(ledger))
                        oDataSource.RemoveRecord(i);
                    else
                        break;
                }

                // Add one new blank row
                oDataSource.InsertRecord(oDataSource.Size);

                // Reset LineId
                for (int i = 0; i < oDataSource.Size; i++)
                {
                    oDataSource.SetValue("LineId", i, (i + 1).ToString());
                }

                oMatrix.LoadFromDataSource();
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText(
                    "AddRow_Item Error: " + ex.Message,
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    SAPbouiCOM.BoStatusBarMessageType.smt_Error
                );
            }
            finally
            {
                try
                {
                    pForm.Freeze(false);
                }
                catch { }
            }
        }


        private void Button0_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            //SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
            //if (oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
            //{
            //    ValidateForm(ref oform, ref BubbleEvent);
            //}
            //ClearBlankRow(ref oform);

            SAPbouiCOM.Form oForm = null;

            try
            {
                oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                {
                    ValidateForm(ref oForm, ref BubbleEvent);

                    if (BubbleEvent == false)
                        return;
                }

                ClearBlankRow(ref oForm);
            }
            catch (Exception ex)
            {
                BubbleEvent = false;

                Application.SBO_Application.SetStatusBarMessage(
                    "Save Before Error: " + ex.Message,
                    SAPbouiCOM.BoMessageTime.bmt_Short,
                    true
                );
            }
        }
        private bool ValidateForm(ref SAPbouiCOM.Form pForm, ref bool BubbleEvent)
        {
            if (pForm.DataSources.DBDataSources.Item("@FIL_DH_BUDGET").GetValue("U_FISCLYER", 0).ToString() == "")
            {
                Application.SBO_Application.SetStatusBarMessage("Error :Fiscal Year is mandatory", SAPbouiCOM.BoMessageTime.bmt_Short, true);
                BubbleEvent = false;
                return BubbleEvent;
            }
            string FISCLYER = pForm.DataSources.DBDataSources.Item("@FIL_DH_BUDGET").GetValue("U_FISCLYER", 0).ToString();
            string sqlCus = string.Format("SELECT {0}U_FISCLYER{0} FROM {0}@FIL_DH_BUDGET{0} WHERE {0}U_FISCLYER{0} = '" + FISCLYER + "'", '"');
            SAPbobsCOM.Recordset rSetCus = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            rSetCus.DoQuery(sqlCus);
            if (rSetCus.RecordCount > 0)
            {
                if (FISCLYER == rSetCus.Fields.Item("U_FISCLYER").Value.ToString().Trim())
                {
                    Application.SBO_Application.SetStatusBarMessage("Error :Duplicate Budget Not Allowe in Same Fiscal Year", SAPbouiCOM.BoMessageTime.bmt_Short, true);
                    BubbleEvent = false;
                    return BubbleEvent;
                }
            }

            return BubbleEvent;
        }
        //private static void ClearBlankRow(ref SAPbouiCOM.Form pForm)
        //{

        //    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX_01").Specific;
        //    for (int i = oMatrix.RowCount; i >= 1; i--)
        //    {
        //        string cCombo = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("LineId").Cells.Item(i).Specific).Value;
        //        if (((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLBDULDR").Cells.Item(i).Specific).Value == "")
        //            oMatrix.DeleteRow(i);
        //        else
        //            break;
        //    }

        //}
        private static void ClearBlankRow(ref SAPbouiCOM.Form pForm)
        {
            SAPbouiCOM.Matrix oMatrix =
                (SAPbouiCOM.Matrix)pForm.Items.Item("MTX_01").Specific;

            oMatrix.FlushToDataSource();

            for (int i = oMatrix.RowCount; i >= 1; i--)
            {
                string budgetLedger =
                    ((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLBDULDR")
                    .Cells.Item(i).Specific).Value.Trim();

                if (string.IsNullOrWhiteSpace(budgetLedger))
                {
                    oMatrix.DeleteRow(i);
                }
                else
                {
                    break;
                }
            }
        }

        private void Matrix0_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                if (pVal.ItemUID == "MTX_01" && pVal.ColUID == "CLCOSTCD")
                {
                    SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
                    if (cflArg.SelectedObjects == null || cflArg.SelectedObjects.Rows.Count == 0)
                        return;
                    SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;
                    string PrcCode = dt.GetValue("PrcCode", 0).ToString();
                    SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_01").Specific;
                    SAPbouiCOM.DBDataSource oDBL = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");
                    SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string query = string.Format("select {0}PrcCode{0},{0}PrcName{0},{0}DimCode{0},{0}CCTypeCode{0} from {0}OPRC{0} where {0}PrcCode{0} = '" + PrcCode + "' ", '"');
                    oRS.DoQuery(query);

                    SAPbouiCOM.EditText oCLCOSTCD = (SAPbouiCOM.EditText)oMatrix.Columns.Item("CLCOSTCD").Cells.Item(pVal.Row).Specific;
                    SAPbouiCOM.EditText oCLCOSTDC = (SAPbouiCOM.EditText)oMatrix.Columns.Item("CLCOSTDC").Cells.Item(pVal.Row).Specific;
                    SAPbouiCOM.EditText oCLDIMCOD = (SAPbouiCOM.EditText)oMatrix.Columns.Item("CLDIMCOD").Cells.Item(pVal.Row).Specific;
                    SAPbouiCOM.EditText oCLDIMDES = (SAPbouiCOM.EditText)oMatrix.Columns.Item("CLDIMDES").Cells.Item(pVal.Row).Specific;

                    oCLCOSTCD.Value = oRS.Fields.Item("PrcCode").Value.ToString();
                    oCLCOSTDC.Value = oRS.Fields.Item("PrcName").Value.ToString();
                    oCLDIMCOD.Value = oRS.Fields.Item("DimCode").Value.ToString();
                    oCLDIMDES.Value = oRS.Fields.Item("CCTypeCode").Value.ToString();
                    // oMatrix.FlushToDataSource();

                    //oMatrix.SetCellWithoutValidation(pVal.Row, "CLCOSTCD", oRS.Fields.Item("PrcCode").Value.ToString());
                    //oMatrix.SetCellWithoutValidation(pVal.Row, "CLCOSTDC", oRS.Fields.Item("PrcName").Value.ToString());
                    //oMatrix.SetCellWithoutValidation(pVal.Row, "CLDIMCOD", oRS.Fields.Item("DimCode").Value.ToString());
                    //oMatrix.SetCellWithoutValidation(pVal.Row, "CLDIMDES", oRS.Fields.Item("CCTypeCode").Value.ToString());
                    //oDBL.SetValue("U_COSTCODE", pVal.Row, oRS.Fields.Item("PrcCode").Value.ToString());
                    //oDBL.SetValue("U_COSTDESC", pVal.Row, oRS.Fields.Item("PrcName").Value.ToString());
                    //oDBL.SetValue("U_DIMCODE", pVal.Row, oRS.Fields.Item("DimCode").Value.ToString());
                    //oDBL.SetValue("U_DIMDESC", pVal.Row, oRS.Fields.Item("CCTypeCode").Value.ToString());
                    //oMatrix.LoadFromDataSource();
                }

            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }

        private void Form_DataLoadAfter(ref SAPbouiCOM.BusinessObjectInfo pVal)
        {
            //throw new System.NotImplementedException();
            SAPbouiCOM.Form oForm = Global.G_UI_Application.Forms.Item(pVal.FormUID);
            MatrixEnable(oForm);
            AddRow_Item(oForm);
        }
        private static void MatrixEnable(SAPbouiCOM.Form pForm)
        {
            try
            {
                pForm.Freeze(true);
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX_01").Specific;
                for (int row = 1; row <= oMatrix.VisualRowCount; row++)
                {
                    SAPbouiCOM.ComboBox oCombo =
                        (SAPbouiCOM.ComboBox)oMatrix.Columns.Item("CLMONTHB")
                            .Cells.Item(row).Specific;

                    string selValue = oCombo.Selected.Value;
                    // Enable / Disable fields
                    SAPbouiCOM.CommonSetting common = oMatrix.CommonSetting;

                    if (selValue == "Y")
                    {
                        common.SetCellEditable(row, oMatrix.Columns.Count - 15, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 14, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 13, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 12, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 11, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 10, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 9, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 8, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 7, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 6, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 5, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 4, true);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 3, false);
                    }
                    else if (selValue == "N")
                    {
                        common.SetCellEditable(row, oMatrix.Columns.Count - 15, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 14, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 13, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 12, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 11, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 10, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 9, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 8, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 7, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 6, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 5, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 4, false);
                        common.SetCellEditable(row, oMatrix.Columns.Count - 3, true);
                    }

                }
                pForm.Freeze(false);
            }
            catch (Exception ex)
            {
                pForm.Freeze(false);
            }
        }

        private void Matrix0_LostFocusAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForm = Global.G_UI_Application.Forms.Item(pVal.FormUID);
            try
            {
                oForm.Freeze(true);
                SAPbouiCOM.DBDataSource oDBL = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");
                SAPbouiCOM.Matrix omat;
                double dbSjul = 0.0; double dbSaug = 0.0; double dbSsep = 0.0; double dbSoct = 0.0;
                double dbSnov = 0.0; double dbSdec = 0.0; double dbSjan = 0.0; double dbSfeb = 0.0;
                double dbSmar = 0.0; double dbSapr = 0.0; double dbSmay = 0.0; double dbSjun = 0.0;
                double dbStotal = 0.0;


                omat = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_01").Specific; //assign /define a matrix
                //Total Sales CLTOTAL
                if (pVal.ColUID == "CLJULY" || pVal.ColUID == "CLAUGUST" || pVal.ColUID == "CLSEPBER" || pVal.ColUID == "CLOCTBER" || pVal.ColUID == "CLNOVBER" || pVal.ColUID == "CLDECBER" || pVal.ColUID == "CLJANURY" || pVal.ColUID == "CLFEBARY" || pVal.ColUID == "CLMARCH" || pVal.ColUID == "CLAPRIL" || pVal.ColUID == "CLMAY" || pVal.ColUID == "CLJUNE")
                {

                    omat.FlushToDataSource();
                    //Get the value from Quantity
                    dbSjul = Convert.ToDouble(oDBL.GetValue("U_JULY", pVal.Row - 1).ToString());
                    dbSaug = Convert.ToDouble(oDBL.GetValue("U_AUGUST", pVal.Row - 1).ToString());
                    dbSsep = Convert.ToDouble(oDBL.GetValue("U_SEPTEMBER", pVal.Row - 1).ToString());
                    dbSoct = Convert.ToDouble(oDBL.GetValue("U_OCTOBER", pVal.Row - 1).ToString());

                    dbSnov = Convert.ToDouble(oDBL.GetValue("U_NOVEMBER", pVal.Row - 1).ToString());
                    dbSdec = Convert.ToDouble(oDBL.GetValue("U_DECEMBER", pVal.Row - 1).ToString());
                    dbSjan = Convert.ToDouble(oDBL.GetValue("U_JANUARY", pVal.Row - 1).ToString());
                    dbSfeb = Convert.ToDouble(oDBL.GetValue("U_FEBRUARY", pVal.Row - 1).ToString());

                    dbSmar = Convert.ToDouble(oDBL.GetValue("U_MARCH", pVal.Row - 1).ToString());
                    dbSapr = Convert.ToDouble(oDBL.GetValue("U_APRIL", pVal.Row - 1).ToString());
                    dbSmay = Convert.ToDouble(oDBL.GetValue("U_MAY", pVal.Row - 1).ToString());
                    dbSjun = Convert.ToDouble(oDBL.GetValue("U_JUNE", pVal.Row - 1).ToString());
                    dbStotal = dbSjul + dbSaug + dbSsep + dbSoct + dbSnov + dbSdec + dbSjan + dbSfeb + dbSmar + dbSapr + dbSmay + dbSjun;
                    oDBL.SetValue("U_TOTAL", pVal.Row - 1, dbStotal.ToString()); // seting the data or value using 
                    omat.LoadFromDataSource();
                }

                oForm.Freeze(false);
            }
            catch (Exception ex)
            {
                oForm.Freeze(false);
            }

        }
    }
}
