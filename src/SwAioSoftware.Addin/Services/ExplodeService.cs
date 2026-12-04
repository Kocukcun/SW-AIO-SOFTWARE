using System;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Services
{
    public sealed class ExplodeService
    {
        private const double BaseExplodeDistanceM = 0.15; // 150 mm

        public void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null)
            {
                swApp.SendMsgToUser2("Aktif SolidWorks belgesi bulunamadı.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            if (doc.GetType() != (int)swDocumentTypes_e.swDocPART)
            {
                swApp.SendMsgToUser2(
                    "Patlatma Sistem aktif bir Çok Gövdeli Parça (.SLDPRT) belgesi gerektirir.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var part = (IPartDoc)doc;
            if (part.GetBodies2((int)swBodyType_e.swSolidBody, true) is not object[] rawBodies || rawBodies.Length < 2)
            {
                swApp.SendMsgToUser2(
                    "Patlatma için parçada en az 2 görünür katı gövde bulunmalıdır.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var bodies = new List<IBody2>();
            double minX = double.MaxValue, minY = double.MaxValue, minZ = double.MaxValue;
            double maxX = double.MinValue, maxY = double.MinValue, maxZ = double.MinValue;

            foreach (var obj in rawBodies)
            {
                if (obj is not IBody2 b) continue;
                if (b.GetBodyBox() is not double[] box || box.Length < 6) continue;

                bodies.Add(b);
                minX = Math.Min(minX, box[0]); minY = Math.Min(minY, box[1]); minZ = Math.Min(minZ, box[2]);
                maxX = Math.Max(maxX, box[3]); maxY = Math.Max(maxY, box[4]); maxZ = Math.Max(maxZ, box[5]);
            }

            if (bodies.Count < 2)
            {
                swApp.SendMsgToUser2("Geçerli katı gövde sınırları okunamadı.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            double cx = (minX + maxX) * 0.5;
            double cy = (minY + maxY) * 0.5;
            double cz = (minZ + maxZ) * 0.5;

            var configMgr = doc.ConfigurationManager;
            var activeConfig = configMgr.ActiveConfiguration;
            string? explodeViewName = activeConfig.GetExplodedViewNames() is string[] names && names.Length > 0
                ? names[0]
                : null;

            if (string.IsNullOrEmpty(explodeViewName))
            {
                explodeViewName = part.CreateExplodedView();
            }

            if (string.IsNullOrEmpty(explodeViewName))
            {
                swApp.SendMsgToUser2("Patlatma görünümü oluşturulamadı.", (int)swMessageBoxIcon_e.swMbStop, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            int stepCount = 0;
            foreach (var body in bodies)
            {
                if (body.GetBodyBox() is not double[] box || box.Length < 6) continue;

                double bx = (box[0] + box[3]) * 0.5;
                double by = (box[1] + box[4]) * 0.5;
                double bz = (box[2] + box[5]) * 0.5;

                double dx = bx - cx;
                double dy = by - cy;
                double dz = bz - cz;

                double ax = Math.Abs(dx);
                double ay = Math.Abs(dy);
                double az = Math.Abs(dz);

                if (ax < 0.005 && ay < 0.005 && az < 0.005)
                {
                    continue; // Merkez gövde sabit kalır
                }

                // Baskın eksene göre patlatma yönü (0=X, 1=Y, 2=Z)
                int dirIdx;
                bool reverseDir;
                if (ax >= ay && ax >= az)
                {
                    dirIdx = 0;
                    reverseDir = dx < 0;
                }
                else if (ay >= ax && ay >= az)
                {
                    dirIdx = 1;
                    reverseDir = dy < 0;
                }
                else
                {
                    dirIdx = 2;
                    reverseDir = dz < 0;
                }

                doc.ClearSelection2(true);
                body.Select2(false, null);

                int err = 0;
                var step = activeConfig.AddPartExplodeStep(
                    explodeViewName,
                    BaseExplodeDistanceM,
                    dirIdx,
                    reverseDir,
                    false,
                    out err);

                if (step != null)
                {
                    stepCount++;
                }
            }

            doc.ClearSelection2(true);
            part.ShowExploded2(true, explodeViewName);
            doc.EditRebuild3();

            swApp.SendMsgToUser2(
                $"Patlatma görünümü '{explodeViewName}' tamamlandı ({stepCount} gövde adımı oluşturuldu).",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
