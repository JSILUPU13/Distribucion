
//AD_PE
#define AD_CL
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;
using Vistony.Distribucion.Constans;
using Vistony.Distribucion.Win.Asistentes;
using Forxap.Framework.Extensions;
using SAPbobsCOM;
using SAPbouiCOM;
using Vistony.Distribucion.BO;
using Forxap.Framework.UI;
using Vistony.Distribucion.BLL;

namespace Vistony.Distribucion.Win.Programacion
{
    [FormAttribute("Vistony.Distribucion.Win.Programacion.FrmConfirmacionDespachoWMS", "Programacion/FrmConfirmacionDespachoWMS.b1f")]
    class FrmConfirmacionDespachoWMS : BaseWizard
    {
        public FrmConfirmacionDespachoWMS()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_0").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_1").Specific));
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("Item_2").Specific));
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("Item_3").Specific));
            this.Grid0 = ((SAPbouiCOM.Grid)(this.GetItem("Item_5").Specific));
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_6").Specific));
            this.Button0.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button0_ClickAfter);
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("Item_7").Specific));
            this.Button1.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button1_ClickAfter);
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_9").Specific));
            this.Button2 = ((SAPbouiCOM.Button)(this.GetItem("Item_10").Specific));
            this.Button2.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button2_ClickAfter);
            this.StaticText2 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_4").Specific));
            this.ComboBox1 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_8").Specific));
            this.Button3 = ((SAPbouiCOM.Button)(this.GetItem("Item_11").Specific));
            this.Button3.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button3_ClickAfter);
            this.Button4 = ((SAPbouiCOM.Button)(this.GetItem("Item_12").Specific));
            this.Button4.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button4_ClickAfter);
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.StaticText StaticText0;

        SAPbobsCOM.Recordset oRecordset;

        public string usuario;
        public string sucursalUsuarioLogin;
        AddonMessageInfo addonMessageInfo = new AddonMessageInfo();
        private void OnCustomInitialize()
        {
            oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(this.UIAPIRawForm.UniqueID);
            oForm.ScreenCenter();

            usuario = Sb1Globals.UserName;
            SAPbouiCOM.DataTable oDT = oForm.GetDataTable("DT_1");

            sucursalUsuarioLogin = Utils.GetSucursal(oDT, usuario);
            
            Grid0.AutoResizeColumns();

            oRecordset = (Recordset)Sb1Globals.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            ComboBox1.Select("T", BoSearchKey.psk_ByValue);
#if AD_PE
            if (Sb1Globals.AdminPuntoEmision == "1")
            {
                StaticText1.Item.Visible = true;
                ComboBox0.Item.Visible = true;
                ComboBox0.Item.DisplayDesc = true;
                Utils.LoadQuerySucursales(ref ComboBox0, string.Format(addonMessageInfo.QueryComboBoxSucursales, Sb1Globals.UserSignature));

                ComboBox0.Select(Sb1Globals.SucursalDefault, SAPbouiCOM.BoSearchKey.psk_ByDescription);
            }
            else
            {
                StaticText1.Item.Visible = false;
                ComboBox0.Item.Visible = false;
            }
#endif

        }

        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.EditText EditText0;
        private SAPbouiCOM.EditText EditText1;
        private SAPbouiCOM.Grid Grid0;
        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.Button Button1;
        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.Button Button2;

        private void Button2_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            oForm.Freeze(true);
            SAPbouiCOM.DataTable dt = oForm.GetDataTable("DT_0");
            string xd = string.Format(AddonMessageInfo.QueryObtenerRutaDespacho, EditText0.Value, EditText1.Value, ComboBox0.GetSelectedDescription(), ComboBox1.GetSelectedValue());
            if (Sb1Globals.AdminPuntoEmision == "1")
            {
                dt.ExecuteQuery(string.Format(AddonMessageInfo.QueryObtenerRutaDespacho, EditText0.Value, EditText1.Value, ComboBox0.GetSelectedDescription(),ComboBox1.GetSelectedValue()));

            }
            else
            {
                dt.ExecuteQuery(string.Format(AddonMessageInfo.QueryObtenerRutaDespacho, EditText0.Value, EditText1.Value, Sb1Globals.PuntoEmisionUsuario, ComboBox1.GetSelectedValue()));

            }
            Format(Grid0);
            oForm.Freeze(false);

        }

        public void Format(Grid oGrid)
        {
            oGrid.Columns.Item(0).Type = BoGridColumnType.gct_CheckBox;
            oGrid.ReadOnlyColumns();
            oGrid.AutoResizeColumns();
            oGrid.Columns.Item(0).Editable = true;
            oGrid.AssignLineNro();
        }

        private void Button1_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            oForm.Close();
        }

        private void Button0_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            for (int oRows = 0; oRows < Grid0.Rows.Count; oRows++)
            {
                if (Grid0.DataTable.GetString("Marcar", oRows)=="Y")
                {
                    SAPbouiCOM.DataTable oDT = oForm.GetDataTable("DT_2");
                    string xd = string.Format(AddonMessageInfo.QueryObtenerDetalle_RutaDespacho, Grid0.DataTable.GetString("Nro Ruta", oRows));

                    // List<ConsolidadoConfirmacionDespacho> ListconsolidadoConfirmacionDespacho = new List<ConsolidadoConfirmacionDespacho>();
                    
                    oDT.ExecuteQuery(string.Format(AddonMessageInfo.QueryObtenerDetalle_RutaDespacho, Grid0.DataTable.GetString("Nro Ruta", oRows)));
                        for (int oRows_2 = 0; oRows_2 < oDT.Rows.Count; oRows_2++)
                        {
                            if (oDT.GetString("ItemCode", oRows_2)!="")
                            {
                                int DocEntry = Convert.ToInt32(oDT.GetString("DocEntry", oRows_2));
                                int ItemCode = Convert.ToInt32(oDT.GetString("ItemCode", oRows_2));
                                int Quantity = Convert.ToInt32(oDT.GetString("Quantity", oRows_2));
                              string xd2 = string.Format("INSERT INTO \"@VIS_DIS_DRT2\" (\"DocEntry\",\"LineId\",\"VisOrder\",\"Object\",\"U_ItemCode\",\"U_Quantity\") VALUES " +
                                                   "({0},{1},{2},'{3}',{4},{5})", DocEntry, oRows_2, oRows_2, "VIS_DIS_ODRT", ItemCode, Quantity);

                                oRecordset.DoQuery(string.Format("INSERT INTO \"@VIS_DIS_DRT2\" (\"DocEntry\",\"LineId\",\"VisOrder\",\"Object\",\"U_ItemCode\",\"U_Quantity\") VALUES " +
                                                   "({0},{1},{2},'{3}',{4},{5})", DocEntry, oRows_2, oRows_2, "VIS_DIS_ODRT", ItemCode, Quantity));
                            }
                        }
                }
            }
            SendWMS();

            //Sb1Messages.ShowSuccess("Se culmino la confirmacion");
            
        }

        public void SendWMS()
        {
            for (int oRows = 0; oRows < Grid0.Rows.Count; oRows++)
            {
                if (Grid0.DataTable.GetString("Marcar", oRows) == "Y")
                {
                        if (Grid0.DataTable.GetString("U_Agency", oRows) == "N")
                        {
                        oRecordset.DoQuery(string.Format("UPDATE \"@VIS_DIS_ODRT\" SET \"U_ChekWMS\" ='Y' WHERE \"DocEntry\"='{0}'",
                               Grid0.DataTable.GetString("Nro Ruta", oRows)));

                        string Respuesta =  EntregaBLL.WMSTEK_sendData(string.Format("Outbound/SOs?f=0&n={0}", Grid0.DataTable.GetString("Nro Ruta", oRows)));
                        oRecordset.DoQuery(string.Format("UPDATE \"@VIS_DIS_ODRT\" SET \"U_Ticket\"='{0}' WHERE \"DocEntry\"='{1}'",
                         Respuesta,
                           Grid0.DataTable.GetString("Nro Ruta", oRows)
                          ));
                        
                         Sb1Messages.ShowSuccess("Se genero el Ticket Nº "+Respuesta.ToString());
                    }
                       
                    }
            }
            Sb1Messages.ShowSuccess("Se culmino la migrando de reparto a WMS");
            
        }

        private StaticText StaticText2;
        private ComboBox ComboBox1;
        private Button Button3;

        private void Button3_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {

        }

        private Button Button4;

        private void Button4_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            string Query =  string.Format(AddonMessageInfo.QueryObtenerRutaDespachoPrioridad, 
                EditText0.Value, EditText1.Value, ComboBox0.GetSelectedDescription(), 
                ComboBox1.GetSelectedValue());
            FrmAsignarPrioridad frmAsignarPrioridad = new FrmAsignarPrioridad(Query);
            frmAsignarPrioridad.Show();

        }
    }
}
