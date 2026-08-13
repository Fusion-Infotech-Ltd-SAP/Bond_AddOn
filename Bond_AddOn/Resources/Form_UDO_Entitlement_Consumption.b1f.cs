using Bond_AddOn.Helper;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace Bond_AddOn.Resources
{
    [FormAttribute("FIL_FRM_MH_ENTLCONS", "Resources/Form_UDO_Entitlement_Consumption.b1f")]
    class Form_UDO_Entitlement_Consumption : UserFormBase
    {
        public Form_UDO_Entitlement_Consumption()
        {
        }

        public override void OnInitializeFormEvents()
        {
            this.DataLoadAfter += new DataLoadAfterHandler(this.Form_DataLoadAfter);

        }

        private void OnCustomInitialize()
        {

        }

        private SAPbouiCOM.StaticText STBPLID, STENTLPRD, STDOCNUM, STSERIES, STDOCDATE;
        private SAPbouiCOM.EditText ETDOCNUM, ETDOCDATE, ETDOCENTRY;
        private SAPbouiCOM.ComboBox CBBPLID, CBENTLPRD, CBSERIES;
        private SAPbouiCOM.Button Add, Cancel;

        private SAPbouiCOM.Matrix MTX01;

        public override void OnInitializeComponent()
        {
            this.STBPLID = ((SAPbouiCOM.StaticText)(this.GetItem("STBPLID").Specific));
            this.STENTLPRD = ((SAPbouiCOM.StaticText)(this.GetItem("STENTLPRD").Specific));
            this.STDOCNUM = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCNUM").Specific));
            this.STSERIES = ((SAPbouiCOM.StaticText)(this.GetItem("STSERIES").Specific));
            this.STDOCDATE = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCDATE").Specific));
            this.CBBPLID = ((SAPbouiCOM.ComboBox)(this.GetItem("CBBPLID").Specific));
            this.CBENTLPRD = ((SAPbouiCOM.ComboBox)(this.GetItem("CBENTLPRD").Specific));
            this.CBSERIES = ((SAPbouiCOM.ComboBox)(this.GetItem("CBSERIES").Specific));
            this.ETDOCNUM = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCNUM").Specific));
            this.ETDOCDATE = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCDATE").Specific));
            this.Add = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Add.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.Add_PressedAfter);
            this.Add.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Add_PressedBefore);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.ETDOCENTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCENTRY").Specific));
            this.MTX01 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX01").Specific));
            this.MTX01.LostFocusAfter += new SAPbouiCOM._IMatrixEvents_LostFocusAfterEventHandler(this.MTX01_LostFocusAfter);
            this.MTX01.ChooseFromListBefore += new SAPbouiCOM._IMatrixEvents_ChooseFromListBeforeEventHandler(this.MTX01_ChooseFromListBefore);
            this.MTX01.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.MTX01_ChooseFromListAfter);
            this.OnCustomInitialize();

        }

        private void MTX01_ChooseFromListBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal,out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbobsCOM.Recordset rset = null;

            try
            {
                SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

                if (pVal.ItemUID != "MTX01" || pVal.ColUID != "CLITEMCODE")
                    return;

                string code =((SAPbouiCOM.ComboBox)oForm.Items.Item("CBENTLPRD").Specific).Value.Trim();

                if (string.IsNullOrEmpty(code))
                {
                    Global.GFunc.ShowError("Please select Entitlement Period first.");
                    BubbleEvent = false;
                    return;
                }

                rset = (SAPbobsCOM.Recordset) Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                string query =
                    "SELECT DISTINCT \"U_ITEMCODE\" " +
                    "FROM \"@FIL_MR_ENTITLEM\" " +
                    "WHERE \"Code\" = '" + code.Replace("'", "''") + "'";

                rset.DoQuery(query);

                SAPbouiCOM.ChooseFromList cfl =oForm.ChooseFromLists.Item("CFLITEM");
                SAPbouiCOM.Conditions conditions = new SAPbouiCOM.Conditions();

                while (!rset.EoF)
                {
                    string itemCode = rset.Fields.Item("U_ITEMCODE").Value.ToString().Trim();
                    SAPbouiCOM.Condition con = conditions.Add();

                    con.Alias = "Code";
                    con.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL;
                    con.CondVal = itemCode;
                    rset.MoveNext();

                    if (!rset.EoF)
                        con.Relationship = SAPbouiCOM.BoConditionRelationship.cr_OR;
                }

                if (conditions.Count > 0)
                    cfl.SetConditions(conditions);
                else
                {
                    Global.GFunc.ShowError("No item found.");
                    BubbleEvent = false;
                }
            }
            catch (Exception ex)
            {
                BubbleEvent = false;
                Global.GFunc.ShowError(ex.Message);
            }
            finally
            {
                if (rset != null)
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rset);
            }
        }

        private void MTX01_ChooseFromListAfter(object sboObject,SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbobsCOM.Recordset rset = null;

            try
            {
                SAPbouiCOM.ISBOChooseFromListEventArg cflArg =(SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

                if (cflArg.SelectedObjects == null ||cflArg.SelectedObjects.Rows.Count == 0)
                    return;

                SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                SAPbouiCOM.Matrix oMatrix =(SAPbouiCOM.Matrix)oForm.Items.Item("MTX01").Specific;
                SAPbouiCOM.DataTable dt = cflArg.SelectedObjects;

                if (pVal.ItemUID == "MTX01" && cflArg.ChooseFromListUID == "CFLITEM")
                {
                    string itemCode =  dt.GetValue("Code", 0).ToString().Trim();



                    // Date from form
                    SAPbouiCOM.ComboBox cmbEntPeriod =(SAPbouiCOM.ComboBox)oForm.Items.Item("CBENTLPRD").Specific;

                    string code = cmbEntPeriod.Value.Trim();

                    if (string.IsNullOrEmpty(code))
                    {
                        Global.GFunc.ShowError("Please select Entitlement Date first.");
                        return;
                    }

                    // Recordset
                    rset = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    string safeItemCode = itemCode.Replace("'", "''");


                    string query = "SELECT TOP 1 " +
                                   "R.\"U_HSCODE\" AS \"HSCode\", " +
                                   "R.\"U_IMPRMQTY\" AS \"Quantity\" " +
                                   "FROM \"@FIL_MH_ENTITLEM\" H " +
                                   "INNER JOIN \"@FIL_MR_ENTITLEM\" R " +
                                   "ON H.\"Code\" = R.\"Code\" " +
                                   "WHERE H.\"Code\" = '" + code + "' " +
                                   "AND R.\"U_ITEMCODE\" = '" + safeItemCode + "'";

                    rset.DoQuery(query);

                    if (!rset.EoF)
                    {
                        string hsCode = rset.Fields.Item("HSCode").Value.ToString().Trim();
                        string quantity = rset.Fields.Item("Quantity").Value.ToString().Trim();

                        // Item Code fill
                        oMatrix.SetCellWithoutValidation( pVal.Row,"CLITEMCODE",itemCode);
                        // HS Code fill
                        oMatrix.SetCellWithoutValidation(pVal.Row,"CLHSCODE",hsCode);

                        // Quantity fill
                        oMatrix.SetCellWithoutValidation( pVal.Row, "CLENTLDQTY", quantity);
                    }
                    else
                    {
                        Global.GFunc.ShowError("No entitlement found for this Item and Date.");
                    }

                    SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_ENTLCONS");
                    int lastRow = oMatrix.RowCount;
                    SAPbouiCOM.EditText etItemNo = (SAPbouiCOM.EditText)oMatrix.Columns.Item("CLITEMCODE").Cells.Item(lastRow).Specific;

                    string itemNo = etItemNo.Value.Trim();

                    if (!string.IsNullOrEmpty(itemNo))
                    {
                        Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                    }

                }

                else if (pVal.ItemUID == "MTX01" &&  cflArg.ChooseFromListUID == "CFL_OCRD")
                {
                    try
                    {
                        if (dt == null || dt.Rows.Count == 0)
                            return;

                        string cardCode = dt.GetValue("CardCode", 0).ToString().Trim();
                        string cardName = dt.GetValue("CardName", 0).ToString().Trim();

                        if (string.IsNullOrEmpty(cardCode))
                            return;

                        oMatrix.SetCellWithoutValidation( pVal.Row, "CLCARDCODE", cardCode);
                        oMatrix.SetCellWithoutValidation(pVal.Row, "CLCARDNAME", cardName);
                    }
                    catch (Exception ex)
                    {
                        Global.GFunc.ShowError("Error while selecting Business Partner: " + ex.Message);
                    }
                }


                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_OK_MODE)
                    oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE;


                oMatrix.AutoResizeColumns();
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError("Error: " + ex.Message);
            }
            finally
            {
                if (rset != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(rset);
                    rset = null;
                }

                GC.Collect();
            }
        }

        private void Add_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
            try
            {
                if (oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
                {
                    try
                    {
                        oform.Freeze(true);

                        SAPbouiCOM.DBDataSource oDB = oform.DataSources.DBDataSources.Item("@FIL_DR_ENTLCONS");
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
                oform.Freeze(false);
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
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_ENTLCONS");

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

        private void MTX01_LostFocusAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

            try
            {
                if (pVal.ColUID != "CLSHPMTQTY" || pVal.Row <= 0)
                    return;

                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)sboObject;
                oForm.Freeze(true);

                int currentRow = pVal.Row;

                string shipmentQtyValue = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLSHPMTQTY").Cells.Item(currentRow).Specific).Value.Trim();

                double shipmentQty = 0;

                if (double.TryParse(shipmentQtyValue, out shipmentQty))
                {
                    if (shipmentQty > 0)
                    {
                        ((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLAPRXQTY").Cells.Item(currentRow).Specific).Value = shipmentQtyValue;
                    }
                }
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError( "Approx. Qty update error: " + ex.Message);
            }
            finally
            {
                if (oForm != null)
                {
                    oForm.Freeze(false);
                }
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
                    objMenu.LoadEntitlementConsumptionFormData(oForm);
                    oForm.Freeze(false);
                }
            }
            catch (Exception ex)
            {
                Global.GFunc.ShowError("Entitlement Consumption row add error: " + ex.Message);
            }
            finally
            {
                if (oForm != null)
                    oForm.Freeze(false);
            }
        }
    }
}

