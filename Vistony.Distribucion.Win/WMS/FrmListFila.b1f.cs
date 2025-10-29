using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;
using SAPbouiCOM;
using Forxap.Framework.Extensions;
using System.Threading;

namespace Vistony.Distribucion.Win.WMS
{
    [FormAttribute("Vistony.Distribucion.Win.WMS.FrmListFila", "WMS/FrmListFila.b1f")]
    class FrmListFila : UserFormBase
    {
        public FrmListFila(FrmRotuladoInventario ownerForm)
        {
            OwnerForm = ownerForm;
        }

        FrmRotuladoInventario OwnerForm;

        /// <summary>
        /// Initialize components. Called by framework after form created.
        /// </summary>
        public override void OnInitializeComponent()
        {
            this.Grid0 = ((SAPbouiCOM.Grid)(this.GetItem("Item_0").Specific));
            this.Grid0.DoubleClickAfter += new SAPbouiCOM._IGridEvents_DoubleClickAfterEventHandler(this.Grid0_DoubleClickAfter);
            this.OnCustomInitialize();

        }
        public SAPbouiCOM.Form oForm;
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
            DataTable DT = oForm.GetDataTable("DT_0");
            DT.ExecuteQuery("CALL P_VIST_ULT_MIL_LIST_FILA()");
            Grid0.AutoResizeColumns();
        }

        private void Grid0_DoubleClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            FrmRotuladoInventario owner = this.OwnerForm;

            Thread myNewThread2 = new Thread(() => owner.GetFila(Grid0.DataTable.GetValue("Fila", pVal.Row).ToString()));
            myNewThread2.Start();
            oForm.Close();
        }
    }
}
