using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;
using Forxap.Framework.Extensions;
using SAPbobsCOM;
using Forxap.Framework.UI;

namespace Vistony.Distribucion.Win.Programacion
{
    [FormAttribute("Vistony.Distribucion.Win.Programacion.FrmAsignarPrioridad", "Programacion/FrmAsignarPrioridad.b1f")]
    class FrmAsignarPrioridad : UserFormBase
    {
        public FrmAsignarPrioridad(string Query)
        {
            oForm.Freeze(true);
            SAPbouiCOM.DataTable dt = oForm.GetDataTable("DT_0");
            dt.ExecuteQuery(Query);
            Grid0.AssignLineNro();
            Grid0.AutoResizeColumns();
            Grid0.ReadOnlyColumns();
            Grid0.Columns.Item("Prioridad").Editable = true;
            oForm.Freeze(false);

        }

        SAPbobsCOM.Recordset oRecordset;

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.Grid0 = ((SAPbouiCOM.Grid)(this.GetItem("Item_0").Specific));
            this.Button0 = ((SAPbouiCOM.Button)(this.GetItem("Item_1").Specific));
            this.Button0.ClickAfter += new SAPbouiCOM._IButtonEvents_ClickAfterEventHandler(this.Button0_ClickAfter);
            this.Button1 = ((SAPbouiCOM.Button)(this.GetItem("Item_2").Specific));
            this.OnCustomInitialize();

        }

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.Grid Grid0;

        private void OnCustomInitialize()
        {
            oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(this.UIAPIRawForm.UniqueID);
            oForm.ScreenCenter();
            oRecordset = (Recordset)Sb1Globals.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

        }

        private SAPbouiCOM.Button Button0;
        private SAPbouiCOM.Button Button1;
        private SAPbouiCOM.Form oForm;

        private void Button0_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            for (int oRow = 0; oRow < Grid0.Rows.Count; oRow++)
            {
                string a = string.Format("UPDATE \"@VIS_DIS_ODRT\" SET \"U_Priority\"='{0}' WHERE \"U_DocDate\"='{1}' AND \"U_DriverCode\"='{2}' ",
                    Grid0.DataTable.GetString("Prioridad", oRow),
                     Grid0.DataTable.GetString("Fecha Programacion", oRow),
                     Grid0.DataTable.GetString("Cod Chofer", oRow)
                    );
                // Convertir la cadena a DateTime
                DateTime date = DateTime.Parse(Grid0.DataTable.GetString("Fecha Programacion", oRow));

                // Formatear la fecha en yyyyMMdd
                string formattedDate = date.ToString("yyyyMMdd");

                oRecordset.DoQuery(string.Format("UPDATE \"@VIS_DIS_ODRT\" SET \"U_Priority\"='{0}' WHERE \"U_DocDate\"='{1}' AND \"U_DriverCode\"='{2}' ", 
                    Grid0.DataTable.GetString("Prioridad", oRow),
                    formattedDate,
                     Grid0.DataTable.GetString("Cod Chofer", oRow)
                    ));
                Sb1Messages.ShowSuccess("Se asigno prioridad a " + Grid0.DataTable.GetString("Nombre Chofer", oRow));
            }
        }
    }
}
