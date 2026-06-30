using Bond_AddOn.Helper;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Bond_AddOn.Resources
{
    [FormAttribute("Bond_AddOn.Resources.BondItmRecp", "Resources/BondItmRecp.b1f")]
    class BondItmRecp : UserFormBase
    {
        public BondItmRecp()
        {
        }

        private SAPbouiCOM.StaticText STBPLID, STBINNUM, STDOCNUM, STDOCDAT, STREMARK;

        private SAPbouiCOM.EditText   ETDOCTRY, ETBINNUM, ETDOCNUM, ETDOCDAT, ETREMARK;

        private SAPbouiCOM.Button     ADDButton, CancelButton;

        private SAPbouiCOM.ComboBox   CBSERIES, CBBPLID;

        private SAPbouiCOM.Matrix     MTX_DTL;

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.STBPLID = ((SAPbouiCOM.StaticText)(this.GetItem("STBPLID").Specific));
            this.STBINNUM = ((SAPbouiCOM.StaticText)(this.GetItem("STBINNUM").Specific));
            this.STDOCNUM = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCNUM").Specific));
            this.STDOCDAT = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCDAT").Specific));
            this.STREMARK = ((SAPbouiCOM.StaticText)(this.GetItem("STREMARK").Specific));
            this.ETDOCTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCTRY").Specific));
            this.ETBINNUM = ((SAPbouiCOM.EditText)(this.GetItem("ETBINNUM").Specific));
            this.ETDOCNUM = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCNUM").Specific));
            this.ETDOCDAT = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCDAT").Specific));
            this.ETREMARK = ((SAPbouiCOM.EditText)(this.GetItem("ETREMARK").Specific));
            this.CBSERIES = ((SAPbouiCOM.ComboBox)(this.GetItem("CBSERIES").Specific));
            this.CBBPLID = ((SAPbouiCOM.ComboBox)(this.GetItem("CBBPLID").Specific));
            this.MTX_DTL = ((SAPbouiCOM.Matrix)(this.GetItem("MTX_DTL").Specific));
            this.MTX_DTL.ChooseFromListBefore += new SAPbouiCOM._IMatrixEvents_ChooseFromListBeforeEventHandler(this.MTX_DTL_ChooseFromListBefore);
            this.MTX_DTL.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.MTX_DTL_ChooseFromListAfter);
            this.ADDButton = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.ADDButton.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.ADDButton_PressedBefore);
            this.ADDButton.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.ADDButton_PressedAfter);
            this.CancelButton = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private void OnCustomInitialize()
        {

        }


        private void MTX_DTL_ChooseFromListBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item("CFLITEM");
            SAPbouiCOM.Conditions oConds = new SAPbouiCOM.Conditions();
            SAPbouiCOM.Condition oCond = oConds.Add();

            oCond.Alias = "U_ACTIVE";
            oCond.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
            oCond.CondVal = "Y";

            oCFL.SetConditions(oConds);
        }

        private void MTX_DTL_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

                if (cflArg.SelectedObjects == null || cflArg.SelectedObjects.Rows.Count == 0)
                    return;
                {
                    SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                    SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;

                    if (cflArg.ItemUID == "MTX_DTL" && cflArg.SelectedObjects.UniqueID == "CFLITEM")
                    {
                        string Code = dt.GetValue("Code", 0).ToString().Trim();
                        string Name = dt.GetValue("U_ITEMNAME", 0).ToString().Trim();

                        oMatrix.SetCellWithoutValidation(pVal.Row, "CLBITMCD", Code);
                        oMatrix.SetCellWithoutValidation(pVal.Row, "CLBITMNM", Name);

                        //
                        SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMRCT");
                        int lastRow = oMatrix.RowCount;
                        SAPbouiCOM.EditText etItemNo = (SAPbouiCOM.EditText)oMatrix.
                                                        Columns.Item("CLBITMCD").Cells.Item(lastRow).Specific;

                        string itemNo = etItemNo.Value.Trim();

                        if (!string.IsNullOrEmpty(itemNo))
                        {
                            Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, 1, "");
                        }
                        //
                        oMatrix.AutoResizeColumns();
                    }
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText("Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
        }

        private void ADDButton_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE ||
                oForm.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                var validations = new List<(string ItemUID, string FieldName)>
            {
             ("CBBPLID",  "Company"),
             ("ETDOCNUM", "Document Number"),
             ("CBSERIES", "Series"),
             ("ETDOCDAT", "Posting Date")
            };

                foreach (var v in validations)
                {
                    SAPbouiCOM.Item item = oForm.Items.Item(v.ItemUID);

                    string value = string.Empty;

                    if (item.Specific is SAPbouiCOM.EditText)
                        value = ((SAPbouiCOM.EditText)item.Specific).Value.Trim();

                    else if (item.Specific is SAPbouiCOM.ComboBox)
                        value = ((SAPbouiCOM.ComboBox)item.Specific).Value.Trim();

                    if (string.IsNullOrEmpty(value))
                    {
                        Application.SBO_Application.StatusBar.SetText(
                            $"Fill out {v.FieldName}!",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                        oForm.Items.Item(v.ItemUID).Click();
                        BubbleEvent = false;
                        return;
                    }
                }

                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                if (BubbleEvent == true)
                {
                    if (oMatrix.RowCount > 1)
                    {
                        var columnValidations = new Dictionary<string, string>
                            {
                              { "CLLCNUM",  "L/C No" },
                              { "CLLCDATE", "LC Date" },
                              { "CLBENUM",  "B/E No" },
                              { "CLBEDATE", "BE Date" },
                              { "CLBITMCD", "Qty(Kgs)" },
                              { "CLVALUE",  "Value" },
                              { "CLBITMCD", "Item No" }
                            };

                        for (int i = 1; i < oMatrix.RowCount; i++)
                        {
                            foreach (var col in columnValidations)
                            {
                                string value = ((SAPbouiCOM.EditText)
                                    oMatrix.GetCellSpecific(col.Key, i)).Value.Trim();

                                if (string.IsNullOrEmpty(value))
                                {
                                    oMatrix.SelectRow(i, true, false);   // Highlight row
                                    oMatrix.Columns.Item(col.Key).Cells.Item(i).Click();

                                    Application.SBO_Application.StatusBar.SetText(
                                        $"Fill out {col.Value}!",
                                        SAPbouiCOM.BoMessageTime.bmt_Short,
                                        SAPbouiCOM.BoStatusBarMessageType.smt_Error);

                                    BubbleEvent = false;
                                    return;
                                }
                            }
                        }
                    }
                    else
                    {
                        oMatrix.SelectRow(1, true, false);
                        oMatrix.Columns.Item("CLBITMCD").Cells.Item(1).Click();

                        Application.SBO_Application.StatusBar.SetText(
                            $"No Details Data Found",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                        BubbleEvent = false;
                        return;
                    }
                }

                oForm.Freeze(true);

                if (BubbleEvent == true)
                {

                    SAPbouiCOM.DBDataSource oDB = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMRCT");
                    int rowCount = oMatrix.VisualRowCount;

                    if (rowCount > 0)
                    {
                        string lastValue = oDB.GetValue("U_BITMCODE", rowCount - 1).Trim();

                        if (string.IsNullOrEmpty(lastValue) || lastValue.Equals("0.0"))
                        {
                            oMatrix.DeleteRow(rowCount);
                            oDB.RemoveRecord(rowCount - 1);
                        }
                    }
                }
            }
        }

        private void ADDButton_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {

            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
            {
                //Series Initialization
                SAPbouiCOM.DBDataSource oDBH = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DH_BNDITMRCT");   //DEFINE  DATASOURCES.
                    SAPbouiCOM.ComboBox ocmb = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBSERIES").Specific; //assign/define a combo box                                                                              //1 step do generate series:
                    Global.GFunc.LoadComboBoxSeries(ocmb, "FIL_D_BNDITMRCT");  //Object Type
                    string ocmbvalue = ocmb.Selected.Value;
                    long docno = oForm.BusinessObject.GetNextSerialNumber(ocmbvalue, "FIL_D_BNDITMRCT"); // TO GENERATE A VALUE OF DOCNUM BASED ON SERIES                                                                        //SET THE VALUE TO DOCNUM FIELD
                    oDBH.SetValue("DocNum", 0, docno.ToString()); // only set the value in string.
                //Series Initialization
            }

            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE ||
                oForm.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
            {
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMRCT");
                int lastRow = oMatrix.RowCount;
                Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");

            }
            oForm.Freeze(false);
        }

    }
}
