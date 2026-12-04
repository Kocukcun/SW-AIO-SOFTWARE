using System;
using System.Collections.Generic;
using System.Linq;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using OutdoorAds.AddIn.Core;

namespace OutdoorAds.AddIn.Bom
{
    /// <summary>
    /// Reads the BOM from the active document.
    /// Part: every solid body is one line (smallest bbox side = thickness).
    /// Assembly: every component (flattened, grouped by file) is one line.
    /// Catalog code comes from the file custom property "OA_Code",
    /// falling back to the SolidWorks material name.
    /// </summary>
    public class BomExtractor
    {
        public const string CodeProperty = "OA_Code";
        private readonly ISldWorks _sw;
        public BomExtractor(ISldWorks sw) { _sw = sw; }

        public List<BomLine> Extract()
        {
            var doc = (ModelDoc2)_sw.ActiveDoc;
            if (doc == null) throw new InvalidOperationException("No active document.");
            switch ((swDocumentTypes_e)doc.GetType())
            {
                case swDocumentTypes_e.swDocPART: return FromPart(doc);
                case swDocumentTypes_e.swDocASSEMBLY: return FromAssembly((AssemblyDoc)doc);
                default: throw new InvalidOperationException("Open a part or assembly.");
            }
        }

        private static string Prop(ModelDoc2 m, string name)
        {
            if (m == null) return "";
            string v = m.Extension.CustomPropertyManager[""].Get(name);
            return v ?? "";
        }

        private static List<BomLine> FromPart(ModelDoc2 doc)
        {
            var part = (PartDoc)doc;
            var list = new List<BomLine>();
            string fileCode = Prop(doc, CodeProperty);
            var bodies = part.GetBodies2((int)swBodyType_e.swSolidBody, true) as object[];
            if (bodies == null) return list;
            foreach (Body2 b in bodies)
            {
                double[] box = b.GetBodyBox() as double[];
                if (box == null) continue;
                var dims = new[] { Math.Abs(box[3] - box[0]), Math.Abs(box[4] - box[1]), Math.Abs(box[5] - box[2]) }
                    .Select(x => x * 1000.0).OrderBy(x => x).ToArray(); // metres -> mm, ascending
                string db;
                string mat = b.GetMaterialPropertyName2("", out db);
                var mp = b.GetMassProperties(1.0) as double[]; // density 1 -> volume (m3) at index 3
                double vol = (mp != null && mp.Length > 3) ? mp[3] * 1e9 : 0;
                list.Add(new BomLine
                {
                    PartName = b.Name,
                    MaterialCode = !string.IsNullOrEmpty(fileCode) ? fileCode : (mat ?? ""),
                    ThicknessMm = Math.Round(dims[0], 2),
                    WidthMm = Math.Round(dims[1], 1),
                    LengthMm = Math.Round(dims[2], 1),
                    VolumeMm3 = vol,
                    Quantity = 1
                });
            }
            return list;
        }

        private static List<BomLine> FromAssembly(AssemblyDoc asm)
        {
            var map = new Dictionary<string, BomLine>();
            var comps = asm.GetComponents(false) as object[];
            if (comps == null) return new List<BomLine>();
            foreach (Component2 c in comps)
            {
                if (c.IsSuppressed()) continue;
                var m = c.GetModelDoc2() as ModelDoc2;
                string path = c.GetPathName();
                if (map.TryGetValue(path, out var existing)) { existing.Quantity++; continue; }
                var line = new BomLine
                {
                    PartName = System.IO.Path.GetFileNameWithoutExtension(path),
                    MaterialCode = Prop(m, CodeProperty),
                    Quantity = 1
                };
                if (m != null && m.GetType() == (int)swDocumentTypes_e.swDocPART)
                {
                    var sub = FromPart(m);
                    if (sub.Count > 0)
                    {
                        line.ThicknessMm = sub[0].ThicknessMm; line.WidthMm = sub[0].WidthMm;
                        line.LengthMm = sub[0].LengthMm; line.VolumeMm3 = sub.Sum(x => x.VolumeMm3);
                        if (string.IsNullOrEmpty(line.MaterialCode)) line.MaterialCode = sub[0].MaterialCode;
                    }
                }
                map[path] = line;
            }
            return map.Values.ToList();
        }
    }
}
