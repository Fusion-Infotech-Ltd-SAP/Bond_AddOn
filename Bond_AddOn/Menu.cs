using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Text;
using Bond_AddOn.Helper;
using Bond_AddOn.Resources;

namespace Bond_AddOn
{
    class Menu
    {
        public void BasicStart()
        {
            string _AddonId = "2001";
            if (CompanyConnection(_AddonId))
            {
                CreateMainMenu("10496", "Budget", "Custom Budget", 0, 1, false);
                CreateMainMenu("43520", "BOND", "Bond", 22, 2, false);
                CreateMainMenu("BOND", "FIL_BOND_BNDITMST", "Bonded Item Master", 0, 1, false);
                CreateMainMenu("BOND", "FIL_BOND_BNDITMRCT", "Bond Item Receipt", 1, 1, false);
                CreateMainMenu("BOND", "FIL_BOND_BNDITMISU", "Consumption Entry", 2, 1, false);
                CreateMainMenu("BOND", "FIL_BOND_ENTITLEM", "Entitlement Entry", 3, 1, false);
                CreateMainMenu("BOND", "FIL_BOND_ENTLCONS", "Entitlement Consumption Entry", 4, 1, false);
                //CreateMainMenu("BOND", "FIL_FRM_MH_ENTITLEM", "Consumption Entry", 2, 1, false);


                CreateMainMenu("BOND", "FIL_BOND_REPORT"   , "Report", 5, 2, false);

                CreateMainMenu("FIL_BOND_REPORT", "FIL_BOND_STOCK_REP" , "Bonded Item Stock Report" , 0, 1, false);
            }
        }

        public void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                if (pVal.BeforeAction && pVal.MenuUID == "Budget")
                {
                    Budget activeForm = new Budget();
                    activeForm.Show();
                    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_DH_BUDGET");
                    string ocmbvalue;
                    SAPbouiCOM.ComboBox ocmb;
                    SAPbouiCOM.DBDataSource oDBH = (SAPbouiCOM.DBDataSource)ofrm.DataSources.DBDataSources.Item("@FIL_DH_BUDGET");
                    SAPbouiCOM.DBDataSource oDBR = (SAPbouiCOM.DBDataSource)ofrm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");
                    if (ofrm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                    {
                        ocmb = (SAPbouiCOM.ComboBox)ofrm.Items.Item("CBSERIES").Specific;
                        Global.GFunc.LoadComboBoxSeries(ocmb, "FIL_D_BUDGET");
                        ocmbvalue = ocmb.Selected.Value;
                        long docno = ofrm.BusinessObject.GetNextSerialNumber(ocmbvalue, "FIL_D_BUDGET");
                        oDBH.SetValue("DocNum", 0, docno.ToString());
                    }
                    //ofrm.Items.Item("ETDOCENTRY").Enabled = false;
                    SAPbouiCOM.Matrix MTX_01 = (SAPbouiCOM.Matrix)ofrm.Items.Item("MTX_01").Specific;
                    Global.GFunc.SetNewLine(MTX_01, oDBR, 1, "");
                }

                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_BOND_BNDITMST")
                {
                    string formUID = "FIL_FRM_BNDITMST"; // Unique ID for the form
                                                         // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form already opened once.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }

                    ItemMasterBond activeForm = new ItemMasterBond();
                    activeForm.Show();
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(formUID);

                    try
                    {
                        SAPbouiCOM.CheckBox chk = (SAPbouiCOM.CheckBox)oForm.Items.Item("CHKACTVE").Specific;
                        chk.Checked = true;
                        InitializeBondItemMST(oForm);
                    }
                    catch (Exception e)
                    {
                        oForm.Freeze(false);
                        Application.SBO_Application.MessageBox("Error Found : " + e.Message);
                    }
                }

                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_BOND_BNDITMRCT")
                {
                    string formUID = "FIL_FRM_BNDITMRCT"; // Unique ID for the form
                                                          // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form already opened once.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }

                    BondItmRecp activeForm = new BondItmRecp();
                    activeForm.Show();
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(formUID);

                    try
                    {
                        //Series Initialization
                        SAPbouiCOM.DBDataSource oDBH = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DH_BNDITMRCT");   //DEFINE  DATASOURCES.
                        if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                        {
                            SAPbouiCOM.ComboBox ocmb = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBSERIES").Specific; //assign/define a combo box                                                                              //1 step do generate series:
                            Global.GFunc.LoadComboBoxSeries(ocmb, "FIL_D_BNDITMRCT");  //Object Type
                            string ocmbvalue = ocmb.Selected.Value;
                            long docno = oForm.BusinessObject.GetNextSerialNumber(ocmbvalue, "FIL_D_BNDITMRCT"); // TO GENERATE A VALUE OF DOCNUM BASED ON SERIES
                                                                                                                 //SET THE VALUE TO DOCNUM FIELD
                            oDBH.SetValue("DocNum", 0, docno.ToString()); // only set the value in string.
                        }
                        // Series Initialization

                        //-->For Combobox (Company)
                        string sqlQuerybpl = string.Format("SELECT {0}BPLId{0} AS {0}Code{0} , {0}BPLName{0} AS {0}Name{0} FROM {0}OBPL{0};", '"');
                        SAPbouiCOM.ComboBox CBBPLID = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBBPLID").Specific;   //object defining- Define a combo box
                        Global.GFunc.setComboBoxValue(CBBPLID, sqlQuerybpl);
                        //-->For Combobox (Company)

                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                        SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMRCT");
                        int lastRow = oMatrix.RowCount;
                        if (lastRow == 0)
                        {
                            Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, 1, "");
                        }
                    }
                    catch (Exception e)
                    {
                        oForm.Freeze(false);
                        Application.SBO_Application.MessageBox("Error Found : " + e.Message);
                    }
                }

                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_BOND_BNDITMISU")
                {
                    string formUID = "FIL_FRM_BNDCONSUMTION"; // Unique ID for the form
                                                              // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form already opened once.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }

                    BondConsumption activeForm = new BondConsumption();
                    activeForm.Show();
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(formUID);

                    try
                    {
                        //Series Initialization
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
                        // Series Initialization

                        //-->For Combobox (Company)
                        string sqlQuerybpl = string.Format("SELECT {0}BPLId{0} AS {0}Code{0} , {0}BPLName{0} AS {0}Name{0} FROM {0}OBPL{0};", '"');
                        SAPbouiCOM.ComboBox CBBPLID = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBBPLID").Specific;   //object defining- Define a combo box
                        Global.GFunc.setComboBoxValue(CBBPLID, sqlQuerybpl);
                        //-->For Combobox (Company)

                        SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                        SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMISU");
                        int lastRow = oMatrix.RowCount;
                        if (lastRow == 0)
                        {
                            Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, 1, "");
                        }
                        oMatrix.AutoResizeColumns();
                    }
                    catch (Exception e)
                    {
                        oForm.Freeze(false);
                        Application.SBO_Application.MessageBox("Error Found : " + e.Message);
                    }
                }

                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_BOND_STOCK_REP")
                {
                    string menuUID = "55041";

                    if (Application.SBO_Application.Menus.Exists(menuUID))
                    {
                        Application.SBO_Application.Menus.Item(menuUID).Activate();
                    }
                    else
                    {
                        Application.SBO_Application.StatusBar.SetText(
                            "Bonded Item Stock Report not found! (Menu Id : 55041)",
                            SAPbouiCOM.BoMessageTime.bmt_Short,
                            SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    }

                }
                //Start 
                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_BOND_ENTITLEM")
                {
                    string formUID = "FIL_FRM_MH_ENTITLEM"; // Unique ID for the form
                                                         // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form already opened once.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }

                    Form_UDO_Entitlement activeForm = new Form_UDO_Entitlement();
                    activeForm.Show();
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(formUID);

                    try
                    {
                        oForm.EnableMenu("5890", true);
                        LoadEntitlementFormData(oForm);
                    }
                    catch (Exception e)
                    {
                        Global.GFunc.ShowError("Error Found : " + e.Message);
                    }
                }

                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_BOND_ENTLCONS")
                {
                    string formUID = "FIL_FRM_MH_ENTLCONS"; // Unique ID for the form
                                                            // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form already opened once.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }

                    Form_UDO_Entitlement_Consumption activeForm = new Form_UDO_Entitlement_Consumption();
                    activeForm.Show();
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(formUID);

                    try
                    {
                        oForm.EnableMenu("5890", true);
                        LoadEntitlementConsumptionFormData(oForm);
                    }
                    catch (Exception e)
                    {
                        Global.GFunc.ShowError("Error Found : " + e.Message);
                    }
                }

                //------------------------------------------------------------------------------------------------------------------------------------------
                //Add Form Mode Menu
                else if (!pVal.BeforeAction && pVal.MenuUID == "1282")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();
                    switch (formtype)
                    {
                        case "FIL_FRM_BNDITMST":
                            {
                                try
                                {
                                    SAPbouiCOM.CheckBox chk = (SAPbouiCOM.CheckBox)oForm.Items.Item("CHKACTVE").Specific;
                                    chk.Checked = true;
                                    InitializeBondItemMST(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDITMRCT":
                            {
                                try
                                {
                                    InitializeBondItemRECPT(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDCONSUMTION": //FHR
                            {
                                try
                                {
                                    InitializeBondConsumtion(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_MH_ENTITLEM":
                            {

                                try
                                {
                                    oForm.EnableMenu("5890", true);
                                    LoadEntitlementFormData(oForm);
                                }
                                catch (Exception e)
                                {
                                    oForm.Freeze(false); 
                                }
                                break;
                            }
                        case "FIL_FRM_MH_ENTLCONS":
                            {

                                try
                                {
                                    oForm.EnableMenu("5890", true);
                                    LoadEntitlementConsumptionFormData(oForm);
                                }
                                catch (Exception e)
                                {
                                    oForm.Freeze(false);
                                }
                                break;
                            }

                        case "FIL_FRM_DH_BUDGET":
                            {
                                string ocmbvalue;
                                SAPbouiCOM.ComboBox ocmb;
                                SAPbouiCOM.DBDataSource oDBH = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DH_BUDGET");
                                SAPbouiCOM.DBDataSource oDBR = (SAPbouiCOM.DBDataSource)oForm.DataSources.DBDataSources.Item("@FIL_DR_BUDGET");
                                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                                {
                                    ocmb = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBSERIES").Specific;
                                    Global.GFunc.LoadComboBoxSeries(ocmb, "FIL_D_BUDGET");
                                    ocmbvalue = ocmb.Selected.Value;
                                    long docno = oForm.BusinessObject.GetNextSerialNumber(ocmbvalue, "FIL_D_BUDGET");
                                    oDBH.SetValue("DocNum", 0, docno.ToString());
                                }
                                //ofrm.Items.Item("ETDOCENTRY").Enabled = false;
                                SAPbouiCOM.Matrix MTX_01 = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_01").Specific;
                                Global.GFunc.SetNewLine(MTX_01, oDBR, 1, "");

                                break;
                            }
                    }
                }
                //Find Mode
                else if (!pVal.BeforeAction && pVal.MenuUID == "1281")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();
                    switch (formtype)
                    {
                        case "FIL_FRM_BNDITMST": //FHR
                            {
                                try
                                {
                                    InitializeBondItemMST(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDCONSUMTION": //FHR
                            {
                                try
                                {
                                    InitializeBondConsumtion(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                    }
                }
                //First
                else if (!pVal.BeforeAction && pVal.MenuUID == "1288")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();
                    switch (formtype)
                    {
                        case "FIL_FRM_BNDITMST": //FHR
                            {
                                try
                                {
                                    InitializeBondItemMST(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDITMRCT":
                            {
                                try
                                {
                                    InitializeBondItemRECPT(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDCONSUMTION": //FHR
                            {
                                try
                                {
                                    InitializeBondConsumtion(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                    }
                }
                //Previous
                else if (!pVal.BeforeAction && pVal.MenuUID == "1289")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();

                    switch (formtype)
                    {
                        case "FIL_FRM_BNDITMST": //FHR
                            {
                                try
                                {
                                    InitializeBondItemMST(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDITMRCT":
                            {
                                try
                                {
                                    InitializeBondItemRECPT(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDCONSUMTION": //FHR
                            {
                                try
                                {
                                    InitializeBondConsumtion(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                    }
                }
                //Next
                else if (!pVal.BeforeAction && pVal.MenuUID == "1290")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();
                    switch (formtype)
                    {
                        case "FIL_FRM_BNDITMST": //FHR
                            {
                                try
                                {
                                    InitializeBondItemMST(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDITMRCT":
                            {
                                try
                                {
                                    InitializeBondItemRECPT(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDCONSUMTION": //FHR
                            {
                                try
                                {
                                    InitializeBondConsumtion(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                    }
                }
                //Last
                else if (!pVal.BeforeAction && pVal.MenuUID == "1291")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();
                    switch (formtype)
                    {
                        case "FIL_FRM_BNDITMST": //FHR
                            {
                                try
                                {
                                    InitializeBondItemMST(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDITMRCT":
                            {
                                try
                                {
                                    InitializeBondItemRECPT(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }
                        case "FIL_FRM_BNDCONSUMTION": //FHR
                            {
                                try
                                {
                                    InitializeBondConsumtion(oForm);
                                }
                                catch (Exception)
                                {
                                    oForm.Freeze(false);
                                }

                                break;
                            }

                    }
                }
                //duplicate
                else if (!pVal.BeforeAction && pVal.MenuUID == "1287")
                {
                    SAPbouiCOM.Form oForm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = oForm.UniqueID.ToString();

                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox(ex.ToString(), 1, "Ok", "", "");
            }
        }

        public bool IsFormOpen(string formUID)
        {
            try
            {
                foreach (SAPbouiCOM.Form form in Application.SBO_Application.Forms)
                {
                    if (form.UniqueID == formUID)
                    {
                        // Check if it's visible and not closed
                        if (form.Visible)
                        {
                            return true;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Global.G_UI_Application.StatusBar.SetText("Error checking form: " + ex.Message,
                   SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            return false; // Form is not open
        }

        private bool CompanyConnection(string _AddonId)
        {

            try
            {
                string sErrorMsg;
                string cookie;
                string connStr;
                Global.oComp = new SAPbobsCOM.Company();
                cookie = Global.oComp.GetContextCookie();
                connStr = Application.SBO_Application.Company.GetConnectionContext(cookie);
                Global.oComp.SetSboLoginContext(connStr);
                Global.G_UI_Application = Application.SBO_Application;
                Global.oComp = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany(); // Reassign the ocomp with the session we conencted with sap b1
                                                                                                       // sErrorMsg = Global.oCompany.GetLastErrorDescription();
                if (!ValidateLicense(_AddonId))
                {
                    Application.SBO_Application.StatusBar.SetText("License validation failed for Apparel Add-On", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    System.Windows.Forms.Application.Exit();
                    return false;
                }
                else
                {
                    Application.SBO_Application.StatusBar.SetText("Maheen Customization Connected Successfully", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                    return true;
                }
            }
            catch
            {
                Application.SBO_Application.MessageBox(Global.oComp.GetLastErrorDescription().ToString(), 1, "OK", "", "");
                return false;
            }
        }

        private static bool ValidateLicense(string addonId)
        {
            try
            {
                SAPbobsCOM.Recordset rs = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string sql = string.Format("SELECT A.{0}U_LICSEKEY{0},A.{0}U_EXPIRDATE{0} from {0}@FIL_MH_LICENSE{0} A  Where A.{0}U_ADDONID{0}='" + addonId + "' AND A.{0}U_COMNYDB{0}='" + Global.oComp.CompanyDB.ToString() + "' ", '"');
                rs.DoQuery(sql);

                if (rs.RecordCount == 0)
                    return false;

                string licenseKey = rs.Fields.Item("U_LICSEKEY").Value.ToString();
                DateTime expiryDate = Convert.ToDateTime(rs.Fields.Item("U_EXPIRDATE").Value);

                // Validate Expiry
                if (DateTime.Now > expiryDate)
                    return false;

                // Validate Key (example check — implement your own hash/algorithm)
                string expectedKey = GenerateExpectedKey(Global.oComp.CompanyDB.ToString(), addonId);
                if (licenseKey != expectedKey)
                    return false;

                return true;
            }
            catch
            {
                return false;
            }
        }

        private static string GenerateExpectedKey(string companyDb, string addonId)
        {
            // Example license key algorithm (you can implement stronger encryption)
            return (companyDb + "_" + addonId + "_2025").ToUpper();
        }

        public void CreateMainMenu(string ParentMenuID, string MenuID, string MenuName, int Position, int imenutype, bool flgimg)
        {
            try
            {
                SAPbouiCOM.Menus oMenus = null;
                SAPbouiCOM.MenuItem oMenuItem = null;
                oMenus = Application.SBO_Application.Menus;
                // ✅ Skip if already exists
                if (oMenus.Exists(MenuID))
                {
                    return;
                }
                SAPbouiCOM.MenuCreationParams oCreationPackage = null;
                oCreationPackage = (SAPbouiCOM.MenuCreationParams)Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams);
                oMenuItem = Application.SBO_Application.Menus.Item(ParentMenuID);

                switch (imenutype)
                {
                    case 2:
                        oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
                        break;
                    case 1:
                        oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                        break;
                    case 3:
                        oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_SEPERATOR;
                        break;
                }

                oCreationPackage.UniqueID = MenuID;
                oCreationPackage.String = MenuName;
                oCreationPackage.Enabled = true;
                oCreationPackage.Position = Position;

                string path = System.IO.Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath).ToString();

                if (flgimg == true)
                {
                    // Add logic for image if needed
                }

                oMenus = oMenuItem.SubMenus;

                try
                {
                    oMenus.AddEx(oCreationPackage);
                }
                catch (Exception ex)
                {
                    Application.SBO_Application.MessageBox("Menu already Exists " + ex.Message);
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox("Unexpected error in CreateMainMenu: " + ex.Message);
            }
        }


        private void InitializeBondItemMST(SAPbouiCOM.Form oForm)
        {
            try
            {
                oForm.Freeze(true);
                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oForm.Mode == SAPbouiCOM.BoFormMode.fm_FIND_MODE)
                {
                    oForm.Items.Item("ETITEMCD").Enabled = true;
                }
            }
            finally
            {
                oForm.Freeze(false);
            }
        }



        private void InitializeBondItemRECPT(SAPbouiCOM.Form oForm)
        {
            try
            {
                oForm.Freeze(true);
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMRCT");
                int lastRow = oMatrix.RowCount;

                if (lastRow == 0)
                {
                    Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                }
                else
                {
                    string lastValue = DBDataSourceLine.GetValue("U_BITMCODE", lastRow - 1).Trim();

                    if (!string.IsNullOrEmpty(lastValue))
                    {
                        Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                    }
                }
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        private void InitializeBondConsumtion(SAPbouiCOM.Form oForm)
        {
            try
            {
                oForm.Freeze(true);
                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX_DTL").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_BNDITMISU");
                int lastRow = oMatrix.RowCount;

                if (lastRow == 0)
                {
                    Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                }
                else
                {
                    string lastValue = DBDataSourceLine.GetValue("U_BITMCODE", lastRow - 1).Trim();

                    if (!string.IsNullOrEmpty(lastValue))
                    {
                        Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                    }
                }
            }
            finally
            {
                oForm.Freeze(false);
            }
        }

        public void LoadEntitlementFormData(SAPbouiCOM.Form oForm)
        {
            SAPbobsCOM.Recordset oRecordset = null;

            try
            {
                oForm.Freeze(true);
                SAPbouiCOM.Item docNumItem = oForm.Items.Item("ETDOCNUM");

                docNumItem.SetAutoManagedAttribute( SAPbouiCOM.BoAutoManagedAttr.ama_Editable,(int)SAPbouiCOM.BoAutoFormMode.afm_Add,SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                docNumItem.SetAutoManagedAttribute( SAPbouiCOM.BoAutoManagedAttr.ama_Editable,(int)SAPbouiCOM.BoAutoFormMode.afm_Find,SAPbouiCOM.BoModeVisualBehavior.mvb_True);
                docNumItem.SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable,(int)SAPbouiCOM.BoAutoFormMode.afm_Ok,SAPbouiCOM.BoModeVisualBehavior.mvb_False);

                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                {
                    SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                    string query;
                    query = @"SELECT IFNULL(MAX(CAST(""Code"" AS INTEGER)), 100000) + 1 AS ""NextDocNum"" FROM ""@FIL_MH_ENTITLEM""";
                    rSet.DoQuery(query);
                    string nextDocNum = rSet.Fields.Item("NextDocNum").Value.ToString();
                    SAPbouiCOM.EditText docNumEditText = (SAPbouiCOM.EditText)docNumItem.Specific;
                    docNumEditText.Value = nextDocNum;

                    //Branch Load

                    SAPbouiCOM.ComboBox branchCombo = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBBPLID").Specific;

                    while (branchCombo.ValidValues.Count > 0)
                    {
                        branchCombo.ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);
                    }

                    SAPbobsCOM.Recordset rSetBranch = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                    string branchQuery = @"
                                        SELECT 
                                            ""BPLId"",
                                            ""BPLName""
                                        FROM ""OBPL""
                                        WHERE ""Disabled"" = 'N'
                                        ORDER BY ""BPLName""";

                    rSetBranch.DoQuery(branchQuery);

                    while (!rSetBranch.EoF)
                    {
                        string branchId =rSetBranch.Fields.Item("BPLId").Value.ToString();
                        string branchName = rSetBranch.Fields.Item("BPLName").Value.ToString();
                        branchCombo.ValidValues.Add(branchId, branchName);
                        rSetBranch.MoveNext();
                    }
                }

                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX01").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_MR_ENTITLEM");
                int lastRow = oMatrix.RowCount;

                if (lastRow == 0)
                {
                    Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                }
                else
                {
                    string lastValue = DBDataSourceLine.GetValue("U_ITEMCODE", lastRow - 1).Trim();

                    if (!string.IsNullOrEmpty(lastValue))
                    {
                        Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                    }
                }
            }
            finally
            {
                if (oRecordset != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oRecordset);
                    oRecordset = null;
                }

                oForm.Freeze(false);
            }
        }

        public void LoadEntitlementConsumptionFormData(SAPbouiCOM.Form oForm)
        {
            SAPbobsCOM.Recordset oRecordset = null;

            try
            {
                oForm.Freeze(true);
                Global.GFunc.LoadSeriesAndSetDocNum(oForm, "CBSERIES", "FIL_D_ENTLCONS", "@FIL_DH_ENTLCONS");
                //Date Auto Load
                ((SAPbouiCOM.EditText)oForm.Items.Item("ETDOCDATE").Specific).Value = DateTime.Now.ToString("yyyyMMdd");
                //Item Disable/Enable
                oForm.Items.Item("ETDOCNUM").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, (int)SAPbouiCOM.BoAutoFormMode.afm_Add, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                oForm.Items.Item("ETDOCNUM").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, (int)SAPbouiCOM.BoAutoFormMode.afm_Find, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
                oForm.Items.Item("ETDOCNUM").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, (int)SAPbouiCOM.BoAutoFormMode.afm_Ok, SAPbouiCOM.BoModeVisualBehavior.mvb_False);

                oForm.Items.Item("CBSERIES").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, (int)SAPbouiCOM.BoAutoFormMode.afm_Add, SAPbouiCOM.BoModeVisualBehavior.mvb_False);
                oForm.Items.Item("CBSERIES").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, (int)SAPbouiCOM.BoAutoFormMode.afm_Find, SAPbouiCOM.BoModeVisualBehavior.mvb_True);
                oForm.Items.Item("CBSERIES").SetAutoManagedAttribute(SAPbouiCOM.BoAutoManagedAttr.ama_Editable, (int)SAPbouiCOM.BoAutoFormMode.afm_Ok, SAPbouiCOM.BoModeVisualBehavior.mvb_False);


                if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                {
                    SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    //Branch Load
                    SAPbouiCOM.ComboBox branchCombo = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBBPLID").Specific;

                    while (branchCombo.ValidValues.Count > 0)
                    {
                        branchCombo.ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);
                    }

                    SAPbobsCOM.Recordset rSetBranch = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                    string branchQuery = @"
                                        SELECT 
                                            ""BPLId"",
                                            ""BPLName""
                                        FROM ""OBPL""
                                        WHERE ""Disabled"" = 'N'
                                        ORDER BY ""BPLName""";

                    rSetBranch.DoQuery(branchQuery);

                    while (!rSetBranch.EoF)
                    {
                        string branchId = rSetBranch.Fields.Item("BPLId").Value.ToString();
                        string branchName = rSetBranch.Fields.Item("BPLName").Value.ToString();
                        branchCombo.ValidValues.Add(branchId, branchName);
                        rSetBranch.MoveNext();
                    }
                }

                //Period Date Load 
                SAPbouiCOM.ComboBox cmb = (SAPbouiCOM.ComboBox)oForm.Items.Item("CBENTLPRD").Specific;

                while (cmb.ValidValues.Count > 0)
                    cmb.ValidValues.Remove(0, SAPbouiCOM.BoSearchKey.psk_Index);

                SAPbobsCOM.Recordset rs = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                string query = @"
                            SELECT 
                                ""Code"",
                                TO_VARCHAR(""U_FROMDATE"", 'DD Mon YYYY') || ' to ' ||
                                TO_VARCHAR(""U_TODATE"", 'DD Mon YY') AS ""Period""
                            FROM ""@FIL_MH_ENTITLEM""
                            ORDER BY ""Code""";

                rs.DoQuery(query);

                while (!rs.EoF)
                {
                    cmb.ValidValues.Add(
                        rs.Fields.Item("Code").Value.ToString(),
                        rs.Fields.Item("Period").Value.ToString()
                    );

                    rs.MoveNext();
                }

                SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oForm.Items.Item("MTX01").Specific;
                SAPbouiCOM.DBDataSource DBDataSourceLine = oForm.DataSources.DBDataSources.Item("@FIL_DR_ENTLCONS");
                int lastRow = oMatrix.RowCount;

                if (lastRow == 0)
                {
                    Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                }
                else
                {
                    string lastValue = DBDataSourceLine.GetValue("U_ITEMCODE", lastRow - 1).Trim();

                    if (!string.IsNullOrEmpty(lastValue))
                    {
                        Global.GFunc.SetNewLine(oMatrix, DBDataSourceLine, lastRow + 1, "");
                    }
                }
            }
            finally
            {
                if (oRecordset != null)
                {
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oRecordset);
                    oRecordset = null;
                }

                oForm.Freeze(false);
            }
        }

    }
}
