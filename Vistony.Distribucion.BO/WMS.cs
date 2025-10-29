using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Vistony.Distribucion.BO
{
    public class WMSTEKResponse
    {
        public int statusCode { get; set; }
        public WMSTEKResponseBody data { get; set; }
    }
    public class WMSTEKResponseBody
    {
        public string status { get; set; }
        public int ticket { get; set; }
        public string message { get; set; }
    }
    public class WMSTEKResponseTicket
    {
        public int statusCode { get; set; }
        public string data { get; set; }
    }
}
