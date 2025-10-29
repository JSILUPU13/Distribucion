using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;
using Forxap.Framework.Extensions;
using Vistony.Distribucion.Constans;
using Vistony.Distribucion.BO;
using Newtonsoft.Json;
using Forxap.Framework.UI;
using RestSharp;
using System.Configuration;
using System.IO;
using System.Xml.Linq;

namespace Vistony.Distribucion.Win.Mantenimiento
{
    [FormAttribute(AddonMenuItem.dis_UpdateQR, "Mantenimiento/FrmActualizarQR_Documentos.b1f")]
    class FrmActualizarQR_Documentos : UserFormBase
    {
        public FrmActualizarQR_Documentos()
        {
        }

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.StaticText0 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_0").Specific));
            this.ComboBox0 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_1").Specific));
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_2").Specific));
            this.Button0.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button0_ClickAfter);
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("Item_3").Specific));
            this.StaticText1 = ((SAPbouiCOM.StaticText)(this.GetItem("Item_4").Specific));
            this.ComboBox1 = ((SAPbouiCOM.ComboBox)(this.GetItem("Item_6").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.StaticText StaticText0;
        AddonMessageInfo addonMessageInfo = new AddonMessageInfo();

        private void OnCustomInitialize()
        {
            oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(this.UIAPIRawForm.UniqueID);
            oForm.ScreenCenter();
            if (Sb1Globals.AdminPuntoEmision=="1")
            {
                Utils.LoadQuerySucursales(ref ComboBox1, string.Format(addonMessageInfo.QueryComboBoxSucursales, Sb1Globals.UserSignature));

                ComboBox1.Select(Sb1Globals.SucursalDefault, SAPbouiCOM.BoSearchKey.psk_ByDescription);
            }
            else
            {
                ComboBox1.Item.Visible = false;
                StaticText1.Item.Visible = false;
            }
           
        }

        private SAPbouiCOM.ComboBox ComboBox0;
        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.Button Button1;
        private SAPbouiCOM.Form oForm;

        private void Button0_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            if (ComboBox0.GetValue()=="13")
            {
                if (Sb1Globals.AdminPuntoEmision == "1")
                {
                    QR_OINV(ComboBox1.GetSelectedDescription());
                }
                else
                {
                    QR_OINV(Sb1Globals.PuntoEmisionUsuario);
                }
                   
            }
            else if (ComboBox0.GetValue() == "15")
            {
                if (Sb1Globals.AdminPuntoEmision == "1")
                {
                    QR_ODLN(ComboBox1.GetSelectedDescription());
                }
                else
                {
                    QR_ODLN(Sb1Globals.PuntoEmisionUsuario);
                }
               
            }
            else
            {
                if (Sb1Globals.AdminPuntoEmision == "1")
                {
                    QR_ODLN(ComboBox1.GetSelectedDescription());
                    QR_OINV(ComboBox1.GetSelectedDescription());
                }
                else
                {
                    QR_ODLN(Sb1Globals.PuntoEmisionUsuario);
                    QR_OINV(Sb1Globals.PuntoEmisionUsuario);
                }

                
            }
        }

        public void QR_OINV(string PuntoEmisionUsuario)
        {
            Forxap.Framework.ServiceLayer.Methods methods = new Forxap.Framework.ServiceLayer.Methods();

            SAPbouiCOM.DataTable oDT = oForm.GetDataTable("DT_OINV");
            oDT.ExecuteQuery(string.Format("CALL \"P_VIS_SERVICE_GET_INVOICE_STATUS_SUNAT_PARAME\"('{0}')", PuntoEmisionUsuario));
            Sb1Messages.ShowWarning("Ejecutandose...");
            for (int oRow = 0; oRow < oDT.Rows.Count; oRow++)
            {
                InvoiceQR objInvoice = new InvoiceQR();
                objInvoice.CreateQRCodeFrom = oDT.GetString("CAMPOQR", oRow).ToString();
                if (objInvoice.CreateQRCodeFrom != "")
                {
                    dynamic JsonInvoiceQR = JsonConvert.SerializeObject(objInvoice);
                    dynamic restResponse;
                        restResponse = methods.PATCH("Invoices", Convert.ToInt32(oDT.GetString("DocEntry", oRow).ToString()), JsonInvoiceQR);
                    if (restResponse.StatusCode.ToString() == "" || restResponse.StatusCode.ToString() == "NoContent")
                    {
                        Sb1Messages.ShowSuccess("Factura : " + (oRow + 1) + " de " + oDT.Rows.Count);
                    }
                    else
                    {
                        dynamic m = JsonConvert.DeserializeObject(restResponse.Content.ToString());
                        Sb1Messages.ShowError(restResponse.StatusCode.ToString());
                    }
                }

            }
            Sb1Messages.ShowSuccess("Culmino la Factura");
        }

        public void QR_ODLN(string PuntoEmisionUsuario)
        {
            Forxap.Framework.ServiceLayer.Methods methods = new Forxap.Framework.ServiceLayer.Methods();

            /* INICIO CONFIG PARA LA CONSULTA DE LOS CDR */
            RestClient client = new RestClient(ConfigurationManager.AppSettings["IP_SUNAT"]);
            /*FIN ONFIG PARA LA CONSULTA DE LOS CDR */
            SAPbouiCOM.DataTable oDT = oForm.GetDataTable("DT_ODLN");
            oDT.ExecuteQuery(string.Format("CALL \"P_VIS_SERVICE_GET_DELIVERYNOTE_STATUS_SUNAT_PARAME\"('{0}')", PuntoEmisionUsuario));
            Sb1Messages.ShowWarning("Ejecutandose...");

            for (int oRow = 0; oRow < oDT.Rows.Count; oRow++)
            {

                string originalPath = oDT.GetString("Ruta",oRow).ToString();

                // Remover la parte inicial "C:\FE\SUNAT\CDR\B1H_VIST_PE" y agregar la ruta de red
                string newPath1 = originalPath.Replace(@"C:\FE\SUNAT\CDR\B1H_VIST_PE", @"\\192.168.250.237\cdr_b1h_vist_pe");
                string newPath2 = originalPath.Replace(@"C:\FE\SUNAT\CDR\B1H_VIST_PE", @"\\192.168.250.125\b1h_vist_pe");


                if (File.Exists(newPath1))
                {
                    // Cargar el archivo XML
                    XDocument xmlDoc = XDocument.Load(newPath1);

                    // Buscar el nodo que contiene el valor de 'cbc:DocumentDescription'
                    XNamespace cbc = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2";

                    // Obtener el valor de 'cbc:DocumentDescription'
                    var documentDescription = xmlDoc.Descendants(cbc + "DocumentDescription").FirstOrDefault()?.Value;

                    DeliveryQR objDeliveryNotes = new DeliveryQR();
                    objDeliveryNotes.CreateQRCodeFrom = documentDescription;
                    dynamic restResponse;
                    dynamic JsonDeliveryQR = JsonConvert.SerializeObject(objDeliveryNotes);
                    restResponse = methods.PATCH("DeliveryNotes", Convert.ToInt32(oDT.GetString("DocEntry", oRow).ToString()), JsonDeliveryQR);
                    if (restResponse.StatusCode.ToString() == "" || restResponse.StatusCode.ToString() == "NoContent")
                    {
                        Sb1Messages.ShowSuccess("Entrega : " + (oRow + 1) + " de " + oDT.Rows.Count);
                    }
                    else
                    {
                        dynamic m = JsonConvert.DeserializeObject(restResponse.Content.ToString());
                        Sb1Messages.ShowError(restResponse.StatusCode.ToString());
                    }

                }

                if (File.Exists(newPath2))
                {
                    // Cargar el archivo XML
                    XDocument xmlDoc = XDocument.Load(newPath2);

                    // Buscar el nodo que contiene el valor de 'cbc:DocumentDescription'
                    XNamespace cbc = "urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2";

                    // Obtener el valor de 'cbc:DocumentDescription'
                    var documentDescription = xmlDoc.Descendants(cbc + "DocumentDescription").FirstOrDefault()?.Value;

                    DeliveryQR objDeliveryNotes = new DeliveryQR();
                    objDeliveryNotes.CreateQRCodeFrom = documentDescription;
                    dynamic restResponse;
                    dynamic JsonDeliveryQR = JsonConvert.SerializeObject(objDeliveryNotes);
                    restResponse = methods.PATCH("DeliveryNotes", Convert.ToInt32(oDT.GetString("DocEntry", oRow).ToString()), JsonDeliveryQR);
                    if (restResponse.StatusCode.ToString() == "" || restResponse.StatusCode.ToString() == "NoContent")
                    {
                        Sb1Messages.ShowSuccess("Entrega : " + (oRow + 1) + " de " + oDT.Rows.Count);
                    }
                    else
                    {
                        dynamic m = JsonConvert.DeserializeObject(restResponse.Content.ToString());
                        Sb1Messages.ShowError(restResponse.StatusCode.ToString());
                    }

                }

                Sb1Messages.ShowSuccess((oRow+1)+ " de "+oDT.Rows.Count);
                
            }
            Sb1Messages.ShowSuccess("Culmino la Entrega");


        }

        private SAPbouiCOM.StaticText StaticText1;
        private SAPbouiCOM.ComboBox ComboBox1;
    }
}
