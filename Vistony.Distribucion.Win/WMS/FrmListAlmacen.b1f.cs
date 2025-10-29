using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using SAPbouiCOM.Framework;
using Forxap.Framework.Extensions;
using SAPbouiCOM;
using System.Threading;

namespace Vistony.Distribucion.Win.WMS
{
    [FormAttribute("Vistony.Distribucion.Win.WMS.FrmListAlmacen", "WMS/FrmListAlmacen.b1f")]
    class FrmListAlmacen : UserFormBase
    {
        public FrmListAlmacen(FrmRotuladoInventario ownerForm)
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
            this.Grid0.DoubleClickBefore += new SAPbouiCOM._IGridEvents_DoubleClickBeforeEventHandler(this.Grid0_DoubleClickBefore);
            this.Grid0.ClickAfter += new SAPbouiCOM._IGridEvents_ClickAfterEventHandler(this.Grid0_ClickAfter);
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
            DT.ExecuteQuery("CALL P_VIST_ULT_MIL_LIST_ALMACEN()");
            Grid0.AutoResizeColumns();
        }

        private void Grid0_ClickAfter(object sboObject, SBOItemEventArg pVal)
        {
           
        }

        private void Grid0_DoubleClickBefore(object sboObject, SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

        }

        private void Grid0_DoubleClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            FrmRotuladoInventario owner = this.OwnerForm;

            Thread myNewThread2 = new Thread(() => owner.GetAlmacen(Grid0.DataTable.GetValue("Almacen_ID", pVal.Row).ToString()));
            myNewThread2.Start();
            oForm.Close();
        }
    }
}
