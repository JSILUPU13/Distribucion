using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Vistony.Distribucion.BO
{
    public class ImpresionRotulado
    {
        public string ipAddress { get; set; }
        public int portNumber { get; set; }
        public string flag { get; set; }
        public List<LineaDatum> lineaData { get; set; }
    }

    public class LineaDatum
    {
        public string itemName { get; set; }
        public string ssccName { get; set; }
        public string itemCode { get; set; }
        public int numero { get; set; }
        public string lote { get; set; }
        public string fecha { get; set; }
        public string unidadMedida { get; set; }
        public string barCode { get; set; }
        public string fv { get; set; }
    }
}
