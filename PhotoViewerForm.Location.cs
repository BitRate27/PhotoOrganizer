using Newtonsoft.Json.Linq;
using System;
using System.Drawing.Imaging;
using System.Net.Http;
using System.Text;
using System.Threading.Tasks;

namespace PhotoFileViewer
{
    // Reads, looks up and sets where the photo was taken
    public partial class PhotoViewerForm
    {
        // Shows the photo's resolution and location, or a box to type the location if the photo has none
        private void ShowPhotoInfo()
        {
            try
            {
                string info = string.Empty;
                try { info = $"Original resolution: {originalImage.Width} x {originalImage.Height}"; } catch { info = string.Empty; }
                try
                {
                    // If GPS data not available, indicate that
                    if (!gpsLocationAvailable)
                    {
                        if (!string.IsNullOrEmpty(info)) info += " ";
                        info += "No location info";
                        try { locationInputTextBox.Visible = true; locationInputTextBox.Text = string.Empty; locationInputTextBox.Focus(); } catch { }
                    }
                    else
                    {
                        try { locationInputTextBox.Visible = false; } catch { }
                        // Attempt to resolve GPS coordinates to a human-readable address using Google Geocode API
                        try
                        {
                            var addrTask = GetImageAddressAsync(originalPropertyItems);
                            addrTask.Wait(2000); // wait up to2s for quick UI update; non-blocking fallback below
                            string addr = addrTask.Status == System.Threading.Tasks.TaskStatus.RanToCompletion ? addrTask.Result : string.Empty;
                            if (string.IsNullOrEmpty(addr))
                            {
                                // If geocoding did not complete quickly, continue asynchronously to update label when done
                                addrTask.ContinueWith(t => {
                                    try
                                    {
                                        var a = t.Status == System.Threading.Tasks.TaskStatus.RanToCompletion ? t.Result : string.Empty;
                                        if (!string.IsNullOrEmpty(a))
                                        {
                                            if (this.IsHandleCreated)
                                            this.BeginInvoke(new Action(() => { try { photoInfo.Text = info + (string.IsNullOrEmpty(info) ? "" : " ") + "Location: " + a; } catch { } }));
                                        }
                                    }
                                    catch { }
                                }, TaskScheduler.Default);
                            }

                            if (!string.IsNullOrEmpty(addr))
                            {
                                if (!string.IsNullOrEmpty(info)) info += " ";
                                info += "Location: " + addr;
                            }
                        }
                        catch { }
                    }
                }
                catch { }
                photoInfo.Text = info;
            }
            catch { photoInfo.Text = string.Empty; }
        }

        private static bool HasGpsTags(PropertyItem[] items)
        {
            if (items == null) return false;
            foreach (var pi in items)
            {
                // 0x0001..0x0004: latitude and longitude, and their N/S and E/W references
                if (pi != null && pi.Id >= 0x0001 && pi.Id <= 0x0004) return true;
            }
            return false;
        }

        // Try to read GPS/location from an array of PropertyItems (EXIF). Returns "lat,lon" or empty.
        private string GetImageLocation(PropertyItem[] items)
        {
            try
            {
                if (items == null || items.Length ==0) return string.Empty;
                const int GPSLatitudeId =0x0002;
                const int GPSLongitudeId =0x0004;
                const int GPSLatitudeRefId =0x0001;
                const int GPSLongitudeRefId =0x0003;

                PropertyItem latItem = null, lonItem = null, latRef = null, lonRef = null;
                foreach (var pi in items)
                {
                    if (pi == null) continue;
                    if (pi.Id == 0x8825)
                    {
                        // GPSInfo tag that may contain a pointer to the GPS IFD; not used here since we already have all PropertyItems
                        continue;
                    }
                    if (pi.Id == GPSLatitudeId) latItem = pi;
                    else if (pi.Id == GPSLongitudeId) lonItem = pi;
                    else if (pi.Id == GPSLatitudeRefId) latRef = pi;
                    else if (pi.Id == GPSLongitudeRefId) lonRef = pi;
                }

                if (latItem == null || lonItem == null) return string.Empty;

                double ParseRationalTriplet(PropertyItem pi)
                {
                    var val = pi.Value;
                    if (val == null || val.Length <24) return 0.0;
                    double[] comps = new double[3];
                    for (int i =0; i <3; i++)
                    {
                        int offset = i *8;
                        uint num = BitConverter.ToUInt32(val, offset);
                        uint den = BitConverter.ToUInt32(val, offset +4);
                        comps[i] = den ==0 ?0.0 : (double)num / den;
                    }
                    return comps[0] + comps[1] /60.0 + comps[2] /3600.0;
                }

                double lat = ParseRationalTriplet(latItem);
                double lon = ParseRationalTriplet(lonItem);

                if (latRef != null && latRef.Value != null && latRef.Value.Length >0)
                {
                    var c = (char)latRef.Value[0];
                    if (c == 'S' || c == 's') lat = -lat;
                }
                if (lonRef != null && lonRef.Value != null && lonRef.Value.Length >0)
                {
                    var c = (char)lonRef.Value[0];
                    if (c == 'W' || c == 'w') lon = -lon;
                }

                return string.Format(System.Globalization.CultureInfo.InvariantCulture, "{0:0.######},{1:0.######}", lat, lon);
            }
            catch
            {
                return string.Empty;
            }
        }

        // Call Google Geocode API to resolve lat/lon to a formatted address. Returns empty if there is no key or no result.
        private async Task<string> GetImageAddressAsync(PropertyItem[] items)
        {
            try
            {
                var loc = GetImageLocation(items);
                if (string.IsNullOrEmpty(loc)) return string.Empty;

                if (string.IsNullOrEmpty(apiKey.Value)) return string.Empty;

                var url = $"https://maps.googleapis.com/maps/api/geocode/json?latlng={Uri.EscapeDataString(loc)}&key={Uri.EscapeDataString(apiKey.Value)}";

                using (var http = new HttpClient())
                {
                    http.Timeout = TimeSpan.FromSeconds(5);
                    var resp = await http.GetAsync(url).ConfigureAwait(false);
                    if (!resp.IsSuccessStatusCode) return string.Empty;
                    var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
                    if (string.IsNullOrEmpty(body)) return string.Empty;

                    try
                    {
                        var j = JObject.Parse(body);
                        var status = (string)j["status"];
                        if (!string.Equals(status, "OK", StringComparison.OrdinalIgnoreCase)) return string.Empty;
                        var first = j["results"]?.First;
                        if (first == null) return string.Empty;
                        var formatted = (string)first["formatted_address"];
                        return formatted ?? string.Empty;
                    }
                    catch { return string.Empty; }
                }
            }
            catch { return string.Empty; }
        }

        // Handle user-pasted lat,long input, convert to EXIF PropertyItems and update state
        private void HandleLocationInput(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return;
            var parts = text.Split(new char[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length <2) return;
            if (!double.TryParse(parts[0].Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double lat)) return;
            if (!double.TryParse(parts[1].Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double lon)) return;

            try
            {
                if (originalPropertyItems == null) originalPropertyItems = new PropertyItem[4];

                var latRef = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                latRef.Id =0x0001; latRef.Type =2; latRef.Len =2; latRef.Value = Encoding.ASCII.GetBytes((lat >=0 ? "N" : "S") + "\0");

                var lonRef = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                lonRef.Id =0x0003; lonRef.Type =2; lonRef.Len =2; lonRef.Value = Encoding.ASCII.GetBytes((lon >=0 ? "E" : "W") + "\0");

                Func<double, byte[]> ToRationalTriplet = (double val) =>
                {
                    val = Math.Abs(val);
                    int deg = (int)Math.Floor(val);
                    double rem = (val - deg) *60.0;
                    int min = (int)Math.Floor(rem);
                    double sec = (rem - min) *60.0;
                    byte[] bytes = new byte[24];
                    uint n1 = (uint)deg; uint d1 =1;
                    uint n2 = (uint)min; uint d2 =1;
                    uint n3 = (uint)Math.Round(sec *1000000.0); uint d3 =1000000;
                    Buffer.BlockCopy(BitConverter.GetBytes(n1),0, bytes,0,4);
                    Buffer.BlockCopy(BitConverter.GetBytes(d1),0, bytes,4,4);
                    Buffer.BlockCopy(BitConverter.GetBytes(n2),0, bytes,8,4);
                    Buffer.BlockCopy(BitConverter.GetBytes(d2),0, bytes,12,4);
                    Buffer.BlockCopy(BitConverter.GetBytes(n3),0, bytes,16,4);
                    Buffer.BlockCopy(BitConverter.GetBytes(d3),0, bytes,20,4);
                    return bytes;
                };

                var latItem = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                latItem.Id =0x0002; latItem.Type =5; latItem.Value = ToRationalTriplet(lat); latItem.Len = latItem.Value.Length;

                var lonItem = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                lonItem.Id =0x0004; lonItem.Type =5; lonItem.Value = ToRationalTriplet(lon); lonItem.Len = lonItem.Value.Length;

                Action<PropertyItem> SetOrReplace = (pi) =>
                {
                    for (int i =0; i < originalPropertyItems.Length; i++)
                    {
                        if (originalPropertyItems[i] != null && originalPropertyItems[i].Id == pi.Id) 
                        { 
                            originalPropertyItems[i] = pi; 
                            return; 
                        }
                    }
                    for (int i =0; i < originalPropertyItems.Length; i++)
                    {
                        if (originalPropertyItems[i] == null) 
                        { 
                            originalPropertyItems[i] = pi; 
                            return; 
                        }
                    }
                    var list = new System.Collections.Generic.List<PropertyItem>(originalPropertyItems); 
                    list.Add(pi); 
                    originalPropertyItems = list.ToArray();
                };

                SetOrReplace(latRef); SetOrReplace(lonRef); SetOrReplace(latItem); SetOrReplace(lonItem);

                gpsLocationAvailable = true;

                Task.Run(async () =>
                {
                    var addr = await GetImageAddressAsync(originalPropertyItems).ConfigureAwait(false);
                    if (!string.IsNullOrEmpty(addr))
                    {
                        if (this.IsHandleCreated)
                        this.BeginInvoke(new Action(() => { photoInfo.Text = $"Original resolution: {originalImage.Width} x {originalImage.Height} Location: {addr}"; locationInputTextBox.Visible = false; }));
                    }
                    else
                    {
                        if (this.IsHandleCreated)
                        this.BeginInvoke(new Action(() => { photoInfo.Text = $"Original resolution: {originalImage.Width} x {originalImage.Height} Location: {lat.ToString(System.Globalization.CultureInfo.InvariantCulture)},{lon.ToString(System.Globalization.CultureInfo.InvariantCulture)}"; locationInputTextBox.Visible = false; }));
                    }
                });
            }
            catch { }
        }
    }
}
