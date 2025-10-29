using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;
using Forxap.Framework.Extensions;
using Forxap.Framework.UI;
using SAPbouiCOM;
using SAPbobsCOM;
using Vistony.Distribucion.BO;
using Newtonsoft.Json;
using RestSharp;

namespace Vistony.Distribucion.Win.WMS
{
    [FormAttribute("Vistony.Distribucion.Win.WMS.FrmRotuladoInventario", "WMS/FrmRotuladoInventario.b1f")]
    class FrmRotuladoInventario : UserFormBase
    {
        public FrmRotuladoInventario()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.Grid0 = ((SAPbouiCOM.Grid)(this.GetItem("Item_0").Specific));
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_1").Specific));
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_2").Specific));
            this.Button0.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button0_ClickAfter);
            this.Button0.ChooseFromListAfter += new SAPbouiCOM._IButtonEvents_ChooseFromListAfterEventHandler(this.Button0_ChooseFromListAfter);
            this.EditText0 = ((SAPbouiCOM.EditText)(this.GetItem("Item_3").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_4").Specific));
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("Item_5").Specific));
            this.Button1.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button1_ClickAfter);
            this.EditText1 = ((SAPbouiCOM.EditText)(this.GetItem("Item_6").Specific));
            this.StaticText2 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_7").Specific));
            this.StaticText3 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_8").Specific));
            this.Button2 = ((SAPbouiCOM.Button)(this.GetItem("Item_9").Specific));
            this.Button2.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button2_ClickAfter);
            this.Button3 = ((SAPbouiCOM.Button)(this.GetItem("Item_10").Specific));
            this.Button3.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button3_ClickAfter);
            this.EditText2 = ((SAPbouiCOM.EditText)(this.GetItem("Item_11").Specific));
            this.EditText3 = ((SAPbouiCOM.EditText)(this.GetItem("Item_12").Specific));
            this.StaticText4 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_13").Specific));
            this.StaticText5 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_14").Specific));
            this.EditText4 = ((SAPbouiCOM.EditText)(this.GetItem("Item_15").Specific));
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_16").Specific));
            this.Button4 = ((SAPbouiCOM.Button)(this.GetItem("Item_17").Specific));
            this.Button4.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button4_ClickAfter);
            this.StaticText6 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_18").Specific));
            this.ComboBox1 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_19").Specific));
            this.Button5 = ((SAPbouiCOM.Button)(this.GetItem("Item_20").Specific));
            this.Button5.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button5_ClickAfter);
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
            this.LoadAfter += new LoadAfterHandler(this.Form_LoadAfter);

        }

        private SAPbouiCOM.Grid Grid0;
        private SAPbouiCOM.Form oForm;

        private void OnCustomInitialize()
        {
            oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(this.UIAPIRawForm.UniqueID);
            oForm.ScreenCenter();
            Grid0.AutoResizeColumns();
            Utils.LoadQueryDynamic(ref ComboBox1, "CALL SP_GET_PRINTER('')");
            Utils.LoadQueryDynamic(ref ComboBox0, "CALL P_VIST_ULT_MIL_LIST_TIPO_CONTEO()");
            oRS = (SAPbobsCOM.Recordset)Sb1Globals.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

        }
        public void GetAlmacen(string Almacen)
        {
            EditText0.SetValue(Almacen);
        }
        public void GetRack(string Rack)
        {
            EditText1.SetValue(Rack);
        }

        public void GetFila(string Fila)
        {
            EditText2.SetValue(Fila);
        }

        public void GetColumna(string Columna)
        {
            EditText3.SetValue(Columna);
        }

        private SAPbouiCOM.StaticText StaticText0;
        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.EditText EditText0;
        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.Button Button1;
        private SAPbouiCOM.EditText EditText1;
        private SAPbouiCOM.StaticText StaticText2;
        private SAPbouiCOM.StaticText StaticText3;
        private SAPbouiCOM.Button Button2;
        private SAPbouiCOM.Button Button3;
        private SAPbouiCOM.EditText EditText2;
        private SAPbouiCOM.EditText EditText3;

        private void Form_LoadAfter(SAPbouiCOM.SBOItemEventArg pVal)
        {
           // throw new System.NotImplementedException();

        }

        private SAPbouiCOM.StaticText StaticText4;
        private SAPbouiCOM.StaticText StaticText5;
        private SAPbouiCOM.EditText EditText4;
        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.Button Button4;
        private SAPbouiCOM.StaticText StaticText6;
        private SAPbouiCOM.ComboBox ComboBox1;
        private SAPbouiCOM.Button Button5;

        private void Button0_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
           
        }

        private void Button0_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            FrmListAlmacen frmListAlmacen = new FrmListAlmacen(this);
            frmListAlmacen.Show();
        }

        private void Button1_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            FrmListRack frmListAlmacen = new FrmListRack(this);
            frmListAlmacen.Show();
        }

        private void Button2_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            FrmListFila frmListAlmacen = new FrmListFila(this);
            frmListAlmacen.Show();
        }

        private void Button3_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            FrmListColumna frmListAlmacen = new FrmListColumna(this);
            frmListAlmacen.Show();
        }

        private void Button4_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            oForm.Freeze(true);
            DataTable DT = oForm.GetDataTable("DT_0");
            string Almacen= EditText0.GetString();
            string Rack = EditText1.GetString();
            string Fila = EditText2.GetString();
            string Columna = EditText3.GetString();
            string Tipo_Conteo = ComboBox0.GetSelectedDescription();
            string Fecha = EditText4.GetString();

            DT.ExecuteQuery(string.Format("CALL P_VIST_ULT_MIL_GET_INV('{0}','{1}','{2}','{3}','{4}','{5}')",
                EditText0.GetString(),
                EditText1.GetString(),
                EditText2.GetString(),
                EditText3.GetString(),
                ComboBox0.GetSelectedDescription(),
                EditText4.GetString()
                ));

            Grid0.AutoResizeColumns();
            Grid0.Columns.Item(0).Type = BoGridColumnType.gct_CheckBox;
            
            Grid0.ReadOnlyColumns();
            Grid0.Columns.Item(0).Editable = true;
            oForm.Freeze(false);

        }
        SAPbobsCOM.Recordset oRS;
        private void Button5_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            
            string IP = string.Empty;
            int PORT;

            oRS.DoQuery(string.Format("CALL SP_GET_PRINTER('{0}')",ComboBox1.GetValue()));
            if (oRS.RecordCount > 0)
            {
                IP = oRS.Fields.Item("IPAddress").Value.ToString();
                PORT = Convert.ToInt32(oRS.Fields.Item("PortNumber").Value.ToString());
                ImpresionRotulado Obj = ObjImpresionRotulado(IP,PORT);
                dynamic objJson = JsonConvert.SerializeObject(Obj);

                RestClient client = new RestClient("http://192.168.254.26:8050/api/Printer");
                RestRequest request = new RestRequest(Method.POST);

                IRestResponse result = client.Execute(request.AddJsonBody(objJson));
                if (result.StatusDescription == "OK")
                {
                    Sb1Messages.ShowSuccess("Se imprimio correctamente");
                }
                else
                {
                    Sb1Messages.ShowError(result.Content.ToString());
                }
            }
        }

        public ImpresionRotulado ObjImpresionRotulado(string ipAddress,
            int portNumber)
        {
            ImpresionRotulado ObjImpresionRotulado = new ImpresionRotulado();
            ObjImpresionRotulado.ipAddress = ipAddress;
            ObjImpresionRotulado.portNumber = portNumber;
            ObjImpresionRotulado.flag = "Zebra_QR";
            ObjImpresionRotulado.lineaData = ListLineaDatum();

            return ObjImpresionRotulado;
        }
        public List<LineaDatum> ListLineaDatum()
        {
            List<LineaDatum> ListLineaDatum = new List<LineaDatum>();

            LineaDatum ObjLineaDatum = new LineaDatum();
            for (int oRowa = 0; oRowa < Grid0.Rows.Count; oRowa++)
            {

                if (Grid0.DataTable.GetString("Marcar", oRowa) == "Y")
                {
                    ObjLineaDatum = new LineaDatum();
                    ObjLineaDatum.itemName = Grid0.DataTable.GetString("Articulo", oRowa);
                    ObjLineaDatum.ssccName = "";
                    ObjLineaDatum.numero = Convert.ToInt32(Grid0.DataTable.GetString("Conteo", oRowa));
                    ObjLineaDatum.itemCode = Grid0.DataTable.GetString("Articulo_ID", oRowa);
                    ObjLineaDatum.lote = Grid0.DataTable.GetString("Lote", oRowa);
                    ObjLineaDatum.fecha = Grid0.DataTable.GetString("Fecha", oRowa);
                    ObjLineaDatum.unidadMedida = Grid0.DataTable.GetString("UnidadMedida_UND", oRowa);
                    ObjLineaDatum.barCode = Grid0.DataTable.GetString("barCode", oRowa);
                    ObjLineaDatum.fv = Grid0.DataTable.GetString("FV", oRowa);

                    ListLineaDatum.Add(ObjLineaDatum);
                }
            }
            
            return ListLineaDatum;
        }
    }
}
