using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Vistony.Distribucion.BO
{
    public class GeolocalizacionCliente
    {
        public double latitudOrigen { get; set; }
        public double longitudOrigen { get; set; }
        public List<GeoLocation> geoLocations { get; set; }
    }
    public class GeoLocation
    {
        public string nombre { get; set; }
        public double latitud { get; set; }
        public double longitud { get; set; }
        public int distancia { get; set; }
    }


    public class ApiResponse
    {
        public int statusCode { get; set; }
        public ApiData data { get; set; }
    }

    public class ApiData
    {
        public List<GeoLocation> list { get; set; }
    }
    public class DocNumList
    {
        public string DocNum { get; set; }
    }

}
