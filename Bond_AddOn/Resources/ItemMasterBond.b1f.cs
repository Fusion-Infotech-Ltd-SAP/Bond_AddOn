using SAPbouiCOM.Framework;
using System.Collections.Generic;
using Bond_AddOn.Helper;

namespace Bond_AddOn.Resources
{
    [FormAttribute("Bond_AddOn.Resources.ItemMasterBond", "Resources/ItemMasterBond.b1f")]
    class ItemMasterBond : UserFormBase
    {
        public ItemMasterBond()
        {
        }

        private SAPbouiCOM.StaticText STITEMCD, STITEMNM, STALTRNM, STBONDNM, STBINNM, STKACTVE;

        private SAPbouiCOM.EditText   ETDOCTRY, ETITEMCD, ETITEMNM, ETALTRNM, ETBONDNM, ETBINNM;

        private SAPbouiCOM.Button     ADDButton, CancelButton;

        private SAPbouiCOM.CheckBox   CHKACTVE;

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.ETDOCTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCTRY").Specific));
            this.ETITEMCD = ((SAPbouiCOM.EditText)(this.GetItem("ETITEMCD").Specific));
            this.ETITEMNM = ((SAPbouiCOM.EditText)(this.GetItem("ETITEMNM").Specific));
            this.ETALTRNM = ((SAPbouiCOM.EditText)(this.GetItem("ETALTRNM").Specific));
            this.ETBONDNM = ((SAPbouiCOM.EditText)(this.GetItem("ETBONDNM").Specific));
            this.ETBINNM = ((SAPbouiCOM.EditText)(this.GetItem("ETBINNM").Specific));
            this.STITEMCD = ((SAPbouiCOM.StaticText)(this.GetItem("STITEMCD").Specific));
            this.STITEMNM = ((SAPbouiCOM.StaticText)(this.GetItem("STITEMNM").Specific));
            this.STALTRNM = ((SAPbouiCOM.StaticText)(this.GetItem("STALTRNM").Specific));
            this.STBONDNM = ((SAPbouiCOM.StaticText)(this.GetItem("STBONDNM").Specific));
            this.STBINNM = ((SAPbouiCOM.StaticText)(this.GetItem("STBINNM").Specific));
            this.STKACTVE = ((SAPbouiCOM.StaticText)(this.GetItem("STKACTVE").Specific));
            this.CHKACTVE = ((SAPbouiCOM.CheckBox)(this.GetItem("CHKACTVE").Specific));
            this.ADDButton = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.ADDButton.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.ADDButton_PressedAfter);
            this.ADDButton.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.ADDButton_PressedBefore);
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

        private void ADDButton_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item(pVal.FormUID);

            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
            {
                SAPbouiCOM.EditText ItemCode = (SAPbouiCOM.EditText)oForm.Items.Item("ETITEMCD").Specific;
                SAPbobsCOM.Recordset rs = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                string sql = $"SELECT \"Code\" FROM \"@FIL_MH_BNDITMST\" WHERE UPPER(\"Code\") = UPPER( '{ItemCode.Value.ToString()}' ) ";
                rs.DoQuery(sql);

                if (rs.RecordCount > 0)
                {
                    Application.SBO_Application.StatusBar.SetText($"Item Code Already Available!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                    BubbleEvent = false;
                }
            }

            if (oForm.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oForm.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                if (BubbleEvent == true)
                {
                    var mandatoryFields = new Dictionary<string, string>()
                {
                  { "ETITEMCD", "Item Code" },
                  { "ETITEMNM", "Item Description" },
                  { "ETBONDNM", "Bonded Name" }
                };

                    foreach (var field in mandatoryFields)
                    {
                        SAPbouiCOM.EditText et = (SAPbouiCOM.EditText)oForm.Items.Item(field.Key).Specific;

                        if (string.IsNullOrWhiteSpace(et.String))
                        {
                            Application.SBO_Application.StatusBar.SetText($"{field.Value} is mandatory.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
                            oForm.Items.Item(field.Key).Click(); // focus field
                            BubbleEvent = false;
                            return;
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
                SAPbouiCOM.CheckBox chk = (SAPbouiCOM.CheckBox)oForm.Items.Item("CHKACTVE").Specific;
                chk.Checked = true;
            }
        }


    }
}
