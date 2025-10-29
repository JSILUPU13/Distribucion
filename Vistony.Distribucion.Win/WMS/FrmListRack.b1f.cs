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
    [FormAttribute("Vistony.Distribucion.Win.WMS.FrmListRack", "WMS/FrmListRack.b1f")]
    class FrmListRack : UserFormBase
    {
        public FrmListRack(FrmRotuladoInventario ownerForm)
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

        /// <summary>
        /// Initialize form event. Called by framework before form creation.
        /// </summary>
        public override void OnInitializeFormEvents()
        {
        }

        private SAPbouiCOM.Grid Grid0;
        public SAPbouiCOM.Form oForm;

        private void OnCustomInitialize()
        {
            oForm = SAPbouiCOM.Framework.Application.SBO_Application.Forms.Item(this.UIAPIRawForm.UniqueID);
            oForm.ScreenCenter();
            DataTable DT = oForm.GetDataTable("DT_0");
            DT.ExecuteQuery("CALL P_VIST_ULT_MIL_LIST_RACK()");
            Grid0.AutoResizeColumns();
        }

        private void Grid0_DoubleClickAfter(object sboObject, SBOItemEventArg pVal)
        {
            FrmRotuladoInventario owner = this.OwnerForm;

            Thread myNewThread2 = new Thread(() => owner.GetRack(Grid0.DataTable.GetValue("Rack", pVal.Row).ToString()));
            myNewThread2.Start();
            oForm.Close();
        }
    }
}
