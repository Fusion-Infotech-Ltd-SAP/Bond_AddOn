using Bond_AddOn.Helper;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;


namespace Bond_AddOn.Resources
{
    [FormAttribute("Bond_AddOn.Resources.BondConsumption", "Resources/BondConsumption.b1f")]
    class BondConsumption : UserFormBase
    {
        public BondConsumption()
        {
        }

        private SAPbouiCOM.StaticText STBPLID, STBINNUM, STUPNO, STEPNO, STEPDAT, STEXPNO,
                                      STDOCNUM, STCUST, STSONO, STDELNO, STINVNO, STREMARK,
                                      STCPTEXT;

        private SAPbouiCOM.EditText   ETDOCTRY, ETBINNUM, ETUPNO, ETEPNO, ETEPDAT, ETEXPNO, ETCUSTCD,
                                      ETSONO, ETDELNO, ETINVNO, ETDOCNUM, ETCUSTNM, ETREMARK,
                                      ETSONOX, ETDELNOX, ETINVNOX;

        private SAPbouiCOM.ComboBox   CBBPLID, CBSERIES;

        private SAPbouiCOM.Button     ADDButton, CancelButton;

        private SAPbouiCOM.Matrix     MTX_DTL;

        private SAPbouiCOM.LinkedButton LINKCUST, LINKSO, LINKDEL, LINKINV;

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.ADDButton = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.ADDButton.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.ADDButton_PressedAfter);
            this.ADDButton.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.ADDButton_PressedBefore);
            this.CancelButton = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.STBPLID = ((SAPbouiCOM.StaticText)(this.GetItem("STBPLID").Specific));
            this.STBINNUM = ((SAPbouiCOM.StaticText)(this.GetItem("STBINNUM").Specific));
            this.STUPNO = ((SAPbouiCOM.StaticText)(this.GetItem("STUPNO").Specific));
            this.STEPNO = ((SAPbouiCOM.StaticText)(this.GetItem("STEPNO").Specific));
            this.STEPDAT = ((SAPbouiCOM.StaticText)(this.GetItem("STEPDAT").Specific));
            this.STEXPNO = ((SAPbouiCOM.StaticText)(this.GetItem("STEXPNO").Specific));
            this.STDOCNUM = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCNUM").Specific));
            this.STCUST = ((SAPbouiCOM.StaticText)(this.GetItem("STCUST").Specific));
            this.STSONO = ((SAPbouiCOM.StaticText)(this.GetItem("STSONO").Specific));
            this.STDELNO = ((SAPbouiCOM.StaticText)(this.GetItem("STDELNO").Specific));
            this.STINVNO = ((SAPbouiCOM.StaticText)(this.GetItem("STINVNO").Specific));
            this.STREMARK = ((SAPbouiCOM.StaticText)(this.GetItem("STREMARK").Specific));
            this.STCPTEXT = ((SAPbouiCOM.StaticText)(this.GetItem("STCPTEXT").Specific));
            this.ETDOCTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCTRY").Specific));
            this.ETBINNUM = ((SAPbouiCOM.EditText)(this.GetItem("ETBINNUM").Specific));
            this.ETUPNO = ((SAPbouiCOM.EditText)(this.GetItem("ETUPNO").Specific));
            this.ETEPNO = ((SAPbouiCOM.EditText)(this.GetItem("ETEPNO").Specific));
            this.ETEPDAT = ((SAPbouiCOM.EditText)(this.GetItem("ETEPDAT").Specific));
            this.ETEXPNO = ((SAPbouiCOM.EditText)(this.GetItem("ETEXPNO").Specific));
            this.ETCUSTCD = ((SAPbouiCOM.EditText)(this.GetItem("ETCUSTCD").Specific));
            this.ETCUSTCD.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETCUSTCD_ChooseFromListAfter);
            this.ETSONO = ((SAPbouiCOM.EditText)(this.GetItem("ETSONO").Specific));
            this.ETSONO.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ChooseFromListAfter);
            this.ETDELNO = ((SAPbouiCOM.EditText)(this.GetItem("ETDELNO").Specific));
            this.ETDELNO.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ChooseFromListAfter);
            this.ETINVNO = ((SAPbouiCOM.EditText)(this.GetItem("ETINVNO").Specific));
            this.ETINVNO.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ChooseFromListAfter);
            this.ETDOCNUM = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCNUM").Specific));
            this.ETCUSTNM = ((SAPbouiCOM.EditText)(this.GetItem("ETCUSTNM").Specific));
            this.ETREMARK = ((SAPbouiCOM.EditText)(this.GetItem("ETREMARK").Specific));
            this.CBBPLID = ((SAPbouiCOM.ComboBox)(this.GetItem("CBBPLID").Specific));
            this.CBSERIES = ((SAPbouiCOM.ComboBox)(this.GetItem("CBSERIES").Specific));
            this.MTX_DTL = ((SAPbouiCOM.Matrix)(this.GetItem("MTX_DTL").Specific));
            this.MTX_DTL.LostFocusAfter += new SAPbouiCOM._IMatrixEvents_LostFocusAfterEventHandler(this.MTX_DTL_LostFocusAfter);
            this.MTX_DTL.ChooseFromListBefore += new SAPbouiCOM._IMatrixEvents_ChooseFromListBeforeEventHandler(this.MTX_DTL_ChooseFromListBefore);
            this.MTX_DTL.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.MTX_DTL_ChooseFromListAfter);
            //Link Btn
            this.LINKCUST = ((SAPbouiCOM.LinkedButton)(this.GetItem("LINKCUST").Specific));
            this.LINKSO   = ((SAPbouiCOM.LinkedButton)(this.GetItem("LINKSO").Specific));
            this.LINKDEL  = ((SAPbouiCOM.LinkedButton)(this.GetItem("LINKDEL").Specific));
            this.LINKINV  = ((SAPbouiCOM.LinkedButton)(this.GetItem("LINKINV").Specific));
            //Hidden
            this.ETSONOX = ((SAPbouiCOM.EditText)(this.GetItem("ETSONOX").Specific));
            this.ETDELNOX = ((SAPbouiCOM.EditText)(this.GetItem("ETDELNOX").Specific));
            this.ETINVNOX = ((SAPbouiCOM.EditText)(this.GetItem("ETINVNOX").Specific));
            //Hidden
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
            this.DataAddAfter += new SAPbouiCOM.Framework.FormBase.DataAddAfterHandler(this.Form_DataAddUpdateAfter);
            this.DataUpdateAfter += new DataUpdateAfterHandler(this.Form_DataAddUpdateAfter);

        }

        private void OnCustomInitialize()
        {

        }

        private void MTX_DTL_ChooseFromListBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

            if (pVal.ColUID == "CLBITMCD")
            {
                //////BE NO Wise Item--start
                SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item("CFLITEM");
                string BENO = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBENUM", pVal.Row)).Value;

                string sql = $"Select DISTINCT \"U_BITMCODE\" As \"Code\" FROM \"@FIL_DR_BNDITMRCT\" WHERE \"U_BENUM\" = '" + BENO + "' ORDER BY \"Code\" ASC;";
                oRS.DoQuery(sql);

                List<string> allowedCodes = new List<string> { };

                while (!oRS.EoF)
                {
                    string colourCode = oRS.Fields.Item("Code").Value.ToString();

                    //Only showing - Item Has Stock
                    SAPbobsCOM.Recordset oRS2 = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                    string sqlCKStock = $"SELECT (SELECT IFNULL(SUM(\"U_QTY\"), 0) FROM \"@FIL_DR_BNDITMRCT\"" +
                                               $" WHERE \"U_BENUM\"  = '" + BENO + "'" +
                                               $" AND \"U_BITMCODE\" = '" + colourCode + "' )" +
                                               $" - IFNULL(SUM(T1.\"U_COMQTY\"), 0) AS \"PREV_QTY\"" +
                                               $" FROM \"@FIL_DR_BNDITMRCT\" T0" +
                                               $" LEFT JOIN \"@FIL_DR_BNDITMISU\" T1" +
                                               $" ON T0.\"U_BENUM\" = T1.\"U_BENUM\"" +
                                               $" AND T0.\"U_BITMCODE\" = T1.\"U_BITMCODE\"" +
                                               $" WHERE T0.\"U_BENUM\" = '" + BENO + "'" +
                                               $" AND T0.\"U_BITMCODE\" = '" + colourCode + "';";
                    oRS2.DoQuery(sqlCKStock);

                    string PreviousQtyST = oRS2.Fields.Item("PREV_QTY").Value.ToString().Trim();

                    double previousQty = 0;

                    double.TryParse(PreviousQtyST,out previousQty);

                    if (previousQty > 0)
                    {
                        allowedCodes.Add(colourCode);
                    }
                    //Only showing - Item Has Stock

                    oRS.MoveNext();
                }

                SAPbouiCOM.Conditions oCons = new SAPbouiCOM.Conditions();

                if (allowedCodes.Count == 0)
                {
                    SAPbouiCOM.Condition oCon = oCons.Add();
                    oCon.Alias = "Code";
                    oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    oCon.CondVal = "-1";
                }
                else
                {
                    for (int i = 0; i < allowedCodes.Count; i++)
                    {
                        SAPbouiCOM.Condition oCon = oCons.Add();
                        oCon.Alias = "Code";
                        oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCon.CondVal = allowedCodes[i];

                        // Relationship must be set on the previous condition
                        if (i > 0)
                            oCons.Item(i - 1).Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
                    }
                }
                oCFL.SetConditions(oCons);
                //////BE NO Wise Item--End//



            }
        }

        private void MTX_DTL_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

            if (cflArg.SelectedObjects == null || cflArg.SelectedObjects.Rows.Count == 0)
                return;
            {
                SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;

                if (cflArg.SelectedObjects.UniqueID == "CFLITEM")
                {
                    SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;

                    string Code = dt.GetValue("Code", 0).ToString().Trim();
                    string Name = dt.GetValue("U_ITEMNAME", 0).ToString().Trim();

                    oMatrix.SetCellWithoutValidation(pVal.Row, "CLBITMCD", Code);
                    oMatrix.SetCellWithoutValidation(pVal.Row, "CLBITMNM", Name);

                    string BENO = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBENUM", pVal.Row)).Value;
                    string BITMCD = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBITMCD", pVal.Row)).Value;

                    //Duplicate Check
                    int currentRow = pVal.Row;
                    for (int i = 1; i <= oMatrix.RowCount; i++)
                    {
                        if (i == currentRow)
                            continue;

                        string clbeNum = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBENUM", i)).Value.Trim();
                        string clbitmCd = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBITMCD", i)).Value.Trim();

                        if (clbeNum == BENO && clbitmCd == BITMCD)
                        {

                            oMatrix.SetCellWithoutValidation(pVal.Row, "CLBENUM", "");
                            oMatrix.SetCellWithoutValidation(pVal.Row, "CLBITMCD", "");
                            oMatrix.SetCellWithoutValidation(pVal.Row, "CLBITMNM", "");

                            SAPbouiCOM.Framework.Application.SBO_Application.StatusBar.SetText(
                                "This B/E No + Bonded Item already exists!",
                                SAPbouiCOM.BoMessageTime.bmt_Short,
                                SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            return;
                        }
                    }
                    //Duplicate Check


                    ////previous Quantity
                    SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                    string sql = $"SELECT (SELECT IFNULL(SUM(\"U_QTY\"), 0) FROM \"@FIL_DR_BNDITMRCT\"" +
                                               $" WHERE \"U_BENUM\"  = '" + BENO + "'" +
                                               $" AND \"U_BITMCODE\" = '" + BITMCD + "' )" +
                                               $" - IFNULL(SUM(T1.\"U_COMQTY\"), 0) AS \"PREV_QTY\"" +
                                               $" FROM \"@FIL_DR_BNDITMRCT\" T0" +
                                               $" LEFT JOIN \"@FIL_DR_BNDITMISU\" T1" +
                                               $" ON T0.\"U_BENUM\" = T1.\"U_BENUM\"" +
                                               $" AND T0.\"U_BITMCODE\" = T1.\"U_BITMCODE\"" +
                                               $" WHERE T0.\"U_BENUM\" = '" + BENO + "'" +
                                               $" AND T0.\"U_BITMCODE\" = '" + BITMCD + "';";
                    oRS.DoQuery(sql);

                    string PreviousQty = oRS.Fields.Item("PREV_QTY").Value.ToString().Trim();
                    oMatrix.SetCellWithoutValidation(pVal.Row, "CLPREQTY", PreviousQty);
                    ///Previous Quantity

                    //
                    SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMISU");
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

        private void MTX_DTL_LostFocusAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;

            if (pVal.ColUID == "CLCOMQTY")
            {
                double preQty = 0;
                double comQty = 0;
                double.TryParse(((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLPREQTY", pVal.Row)).Value, out preQty);
                double.TryParse(((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLCOMQTY", pVal.Row)).Value, out comQty);
                double balQty = preQty - comQty;

                oMatrix.SetCellWithoutValidation(pVal.Row, "CLBLQTY", balQty.ToString());
            }

        }

        private void ETCUSTCD_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
             SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
             SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;
             if (dt == null || dt.Rows.Count == 0)
                 return;

                string Code = dt.GetValue("CardCode", 0).ToString().Trim();
                string Name = dt.GetValue("CardName", 0).ToString().Trim();

                ETCUSTCD.Value = Code;
                ETCUSTNM.Value = Name;

            //Filter SalesOrder based On Customer
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item("CFLSO");
            SAPbouiCOM.Conditions oCons = new SAPbouiCOM.Conditions();
            SAPbouiCOM.Condition oCon;

            oCon = oCons.Add();
            oCon.Alias = "CardCode";
            oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
            oCon.CondVal = Code;
            oCFL.SetConditions(oCons);
            //Filter SalesOrder based On Customer
        }

        private void ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            SAPbouiCOM.ISBOChooseFromListEventArg cflArg = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
            SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;
            if (dt == null || dt.Rows.Count == 0)
                return;

            string Code = dt.GetValue("DocNum", 0).ToString();
            string DocEntry = dt.GetValue("DocEntry", 0).ToString();

            ((SAPbouiCOM.EditText)oForm.Items.Item(pVal.ItemUID).Specific).Value = Code;
            ((SAPbouiCOM.EditText)oForm.Items.Item(pVal.ItemUID + "X").Specific).Value = DocEntry; //For Hidden Field

            //Delivery Filter

            if (pVal.ItemUID == "ETSONO")
            {
                SAPbouiCOM.ChooseFromList oCFL = oForm.ChooseFromLists.Item("CFLDEL");
                SAPbouiCOM.Conditions oCons = new SAPbouiCOM.Conditions();
                //SAPbouiCOM.Condition  oCon;
                SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                string sql = $"SELECT DISTINCT T0.\"DocNum\"  AS \"SalesOrderNo\", T2.\"DocNum\"  AS \"DeliveryNo\" FROM \"ORDR\" T0" +
                             $" INNER JOIN \"DLN1\" T1 ON  T1.\"BaseEntry\" = T0.\"DocEntry\"" +
                             $" AND T1.\"BaseType\" = T0.\"ObjType\"" +
                             $" INNER JOIN \"ODLN\" T2 ON  T2.\"DocEntry\" = T1.\"DocEntry\"" +
                             $" WHERE T0.\"DocNum\" = '" + Code + "' ORDER BY \"DeliveryNo\"; ";
                oRS.DoQuery(sql);

                List<string> allowedCodes = new List<string> { };

                while (!oRS.EoF)
                {
                   string DeliveryNo = oRS.Fields.Item("DeliveryNo").Value.ToString();
                   allowedCodes.Add(DeliveryNo);
                   oRS.MoveNext();
                }

                if (allowedCodes.Count == 0)
                {
                    SAPbouiCOM.Condition oCon = oCons.Add();
                    oCon.Alias     = "DocNum";
                    oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    oCon.CondVal   = "-1";
                }
                else
                {
                    for (int i = 0; i < allowedCodes.Count; i++)
                    {
                        SAPbouiCOM.Condition oCon = oCons.Add();
                        oCon.Alias     = "DocNum";
                        oCon.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                        oCon.CondVal   = allowedCodes[i];

                        // Relationship must be set on the previous condition
                        if (i > 0)
                            oCons.Item(i - 1).Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
                    }
                }
                oCFL.SetConditions(oCons);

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
             //("ETBINNUM", "Bin Number"),
             //("ETUPNO",   "UP Number"),
             //("ETEPNO",   "EP Number"),
             //("ETEPDAT",  "EP Date"),
             //("ETEXPNO",  "EXP Number"),
             ("CBSERIES", "Series"),
             ("ETDOCNUM", "Document No"),
             ("ETCUSTCD", "Customer"),
             ("ETSONO",   "SO Number"),
             ("ETDELNO",  "Delivery Number")
             //("ETINVNO",  "Invoice Number")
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
                              { "CLBENUM",  "B/E No" },
                              { "CLBITMCD", "Bonded Item Code" },
                              //{ "CLIPNUM",  "IP NO (AEPZ)" },
                              { "CLLCNUM",  "LC Number" },
                              //{ "CLBONDNM", "Bond Number" },
                              { "CLBERDT",  "BE RECEIVED DT" },
                              { "CLCOMQTY", "Consumed Qty (Kgs)" },
                              { "CLVALUE",  "Value" }
                              //{ "CLCUSTOM",  "Customs Station" },
                              //{ "CLHSCODE",  "H.S Code" },
                              //{ "CLREGINO",  "Regi No" },
                              //{ "CLBRPAGE",  "BR Page #" }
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

                    SAPbouiCOM.DBDataSource oDB = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMISU");
                    int rowCount = oMatrix.VisualRowCount;

                    if (rowCount > 0)
                    {
                        string lastValue = oDB.GetValue("U_BENUM", rowCount - 1).Trim();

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
            SAPbouiCOM.DBDataSource oDBH = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DH_BNDITMISU");   //DEFINE  DATASOURCES.

            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
            {
                SAPbouiCOM.ComboBox ocmb = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBSERIES").Specific; //assign/define a combo box                                                                              //1 step do generate series:
                Global.GFunc.LoadComboBoxSeries(ocmb, "FIL_D_BNDITMISU");  //Object Type
                string ocmbvalue = ocmb.Selected.Value;
                long docno = oForm.BusinessObject.GetNextSerialNumber(ocmbvalue, "FIL_D_BNDITMISU"); // TO GENERATE A VALUE OF DOCNUM BASED ON SERIES
                                                                                                     //SET THE VALUE TO DOCNUM FIELD
                oDBH.SetValue("DocNum", 0, docno.ToString()); // only set the value in string.
            }

            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE ||
                oForm.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
            {
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMISU");
                int lastRow = oMatrix.RowCount;
                Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
            }
            oForm.Freeze(false);
        }

        private void Form_DataAddUpdateAfter(ref SAPbouiCOM.BusinessObjectInfo pVal)
        {
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
            oForm.Freeze(true);
            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE ||
                oForm.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;

                //Update on Bond Item Receipt Form
                SAPbobsCOM.Recordset oRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                for (int i = 1; i <= oMatrix.RowCount; i++)
                {
                    string BENO = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBENUM", i)).Value.Trim();
                    string BITMCD = ((SAPbouiCOM.EditText)oMatrix.GetCellSpecific("CLBITMCD", i)).Value.Trim();

                    if (string.IsNullOrEmpty(BENO) && string.IsNullOrEmpty(BITMCD))
                        continue;

                    string sql = $"SELECT IFNULL(SUM(T1.\"U_COMQTY\"), 0) AS \"CONSUME_QTY\"," +
                                               $" ( SELECT IFNULL(SUM(\"U_QTY\"), 0)" +
                                               $" FROM \"@FIL_DR_BNDITMRCT\"" +
                                               $" WHERE \"U_BENUM\"  = '" + BENO + "'" +
                                               $" AND \"U_BITMCODE\" = '" + BITMCD + "' )" +
                                               $"- IFNULL(SUM(T1.\"U_COMQTY\"), 0) AS \"REM_QTY\"" +
                                               $" FROM \"@FIL_DR_BNDITMRCT\" T0" +
                                               $" LEFT JOIN \"@FIL_DR_BNDITMISU\" T1" +
                                               $" ON T0.\"U_BENUM\" = T1.\"U_BENUM\"" +
                                               $" AND T0.\"U_BITMCODE\" = T1.\"U_BITMCODE\"" +
                                               $" WHERE T0.\"U_BENUM\"  = '" + BENO + "'" +
                                               $" AND T0.\"U_BITMCODE\" = '" + BITMCD + "';";
                    oRS.DoQuery(sql);

                    string CONSUME_QTY = oRS.Fields.Item("CONSUME_QTY").Value.ToString().Trim();
                    string REM_QTY = oRS.Fields.Item("REM_QTY").Value.ToString().Trim();

                    SAPbobsCOM.Recordset UpdateoRS = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string UpdateSql = $"UPDATE \"@FIL_DR_BNDITMRCT\" SET \"U_COMQTY\" = {CONSUME_QTY} , \"U_REMQTY\" = {REM_QTY} " +
                                         $" WHERE \"U_BENUM\" = '{BENO}' AND U_BITMCODE = '{BITMCD}' ";

                    UpdateoRS.DoQuery(UpdateSql);
                }
                //Update on Bond Item Receipt Form
            }
            oForm.Freeze(false);
        }

    }
}
