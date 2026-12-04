using System;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using static SwAioSoftware.Addin.Services.MultiBodyGeometryHelper;

namespace SwAioSoftware.Addin.Services
{
    public sealed class ShelfPinService
    {
        private const double SidePinDiaMm = 5.0;
        private const double SidePinDepthMm = 8.5;
        private const double SidePinZOffsetMm = 1.0;

        private const double ShelfHoleDiaMm = 5.0;
        private const double ShelfHoleDepthMm = 7.0;
        private const double ShelfHoleSetbackMm = 10.0;

        private const double EdgeMarginMm = 50.0;
        private const double ShortEdgeMarginMm = 37.0;
        private const double StepPitchMm = 32.0;
        private const int StepsAbove = 2;
        private const int StepsBelow = 2;
        private const double VerticalEdgeClearanceMm = 25.0;

        private const double MaxSideGapMm = 3.0;
        private const double NormalTol = 0.01;

        private sealed class ShelfJointInfo
        {
            public IBody2 ShelfBody = null!;
            public IBody2 SideBody = null!;
            public IFace2 ShelfBottomFace = null!;
            public IFace2 SideFace = null!;
            public double[] NShelf = new double[3];
            public double[] NSide = new double[3];
            public double[] UAxis = new double[3];
            public double[] Origin = new double[3];
            public double UMin;
            public double UMax;
            public double ShelfDepth;
            public double VMinSide;
            public double VMaxSide;
        }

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
                swApp.SendMsgToUser2("Raf Hareketli Sistem aktif bir Çok Gövdeli Parça (.SLDPRT) belgesi gerektirir.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var part = (IPartDoc)doc;
            var selMgr = doc.ISelectionManager;

            if (selMgr.GetSelectedObjectCount2(-1) != 2)
            {
                swApp.SendMsgToUser2(
                    "Lütfen Ctrl tuşuna basarak tam İKİ düzlemsel yüzey seçin:\n\n" +
                    "1. Önce RAF ALT yüzeyi (D5 mm pim tespit delikleri için).\n" +
                    "2. Sonra DİKME iç yüzeyi (System-32 ayarlı raf pim kolonları için).",
                    (int)swMessageBoxIcon_e.swMbInformation, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            if (selMgr.GetSelectedObjectType3(1, -1) != (int)swSelectType_e.swSelFACES ||
                selMgr.GetSelectedObjectType3(2, -1) != (int)swSelectType_e.swSelFACES)
            {
                swApp.SendMsgToUser2("Her iki seçim de düzlemsel yüzey olmalıdır.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var face1 = (IFace2)selMgr.GetSelectedObject6(1, -1);
            var face2 = (IFace2)selMgr.GetSelectedObject6(2, -1);

            if (!AnalyzeShelfJoint(face1, face2, out var info, out string errMsg))
            {
                swApp.SendMsgToUser2($"Raf bağlantısı analiz edilemedi:\n\n{errMsg}", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var colU = ComputePinColumns(info.UMin, info.UMax);
            if (colU.Count == 0)
            {
                swApp.SendMsgToUser2($"Raf derinliği ({info.ShelfDepth * MToMm:0.0} mm) raf pimi için çok kısa.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var rowV = ComputePinLevels(info.VMinSide, info.VMaxSide);
            if (rowV.Count == 0)
            {
                swApp.SendMsgToUser2("Dikme sınırları içinde uygun dikey raf pimi konumu sığmadı.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            string summary =
                $"Hareketli raf bağlantısı tespit edildi:\n\n" +
                $"  Raf Derinliği      : {info.ShelfDepth * MToMm:0.0} mm\n" +
                $"  Pim Kolonu (Ön/Ark): {colU.Count} adet\n" +
                $"  Dikme Delikleri    : {colU.Count * rowV.Count} adet ({rowV.Count} seviye x {colU.Count} kolon, D{SidePinDiaMm}x{SidePinDepthMm})\n" +
                $"  Raf Altı Delikleri : {colU.Count} adet (D{ShelfHoleDiaMm}x{ShelfHoleDepthMm}, {ShelfHoleSetbackMm} mm içeride)\n\n" +
                $"Delikler açılsın mı?";

            int confirm = swApp.SendMsgToUser2(summary, (int)swMessageBoxIcon_e.swMbQuestion, (int)swMessageBoxBtn_e.swMbYesNo);
            if (confirm != (int)swMessageBoxResult_e.swMbHitYes) return;

            int setIdx = GetNextShelfIndex(part);
            doc.Extension.StartRecordingUndoObject();

            bool ok = BuildShelfPinHoles(swApp, doc, part, info, colU, rowV, setIdx, out errMsg);

            doc.Extension.FinishRecordingUndoObject2($"Shelf Pin Set S{setIdx}", false);

            if (!ok)
            {
                swApp.SendMsgToUser2($"Delikler oluşturulurken hata:\n\n{errMsg}\n\nCtrl+Z ile geri alabilirsiniz.", (int)swMessageBoxIcon_e.swMbStop, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            doc.ClearSelection2(true);
            doc.EditRebuild3();

            swApp.SendMsgToUser2(
                $"Raf Pim Seti S{setIdx} tamamlandı: {colU.Count * rowV.Count} dikme deliği ve {colU.Count} raf altı deliği açıldı.",
                (int)swMessageBoxIcon_e.swMbInformation, (int)swMessageBoxBtn_e.swMbOk);
        }

        private static bool AnalyzeShelfJoint(IFace2 shelfFace, IFace2 sideFace, out ShelfJointInfo info, out string errMsg)
        {
            info = new ShelfJointInfo();
            errMsg = string.Empty;

            var shelfBody = shelfFace.IGetBody();
            var sideBody = sideFace.IGetBody();
            if (shelfBody == null || sideBody == null)
            {
                errMsg = "Seçilen yüzeylerden katı gövdeler çözümlenemedi.";
                return false;
            }

            if (shelfBody.Name == sideBody.Name)
            {
                errMsg = $"Her iki yüzey de aynı gövdeye ({shelfBody.Name}) ait. Lütfen raf ve dikme gövdelerini ayrı ayrı seçin.";
                return false;
            }

            if (!GetFacePlane(shelfFace, out var nShelf, out var pShelf) || !GetFacePlane(sideFace, out var nSide, out var pSide))
            {
                errMsg = "Her iki seçilen yüzey de düzlemsel olmalıdır.";
                return false;
            }

            if (Math.Abs(VecDot(nShelf, nSide)) > NormalTol)
            {
                errMsg = "Seçilen yüzeyler birbirine dik (90 derece) değil.";
                return false;
            }

            var uAxis = new double[3];
            VecCross(nShelf, nSide, uAxis);
            VecNormalize(uAxis);

            double dShelf = VecDot(pShelf, nShelf);
            double dSide = VecDot(pSide, nSide);
            double[] origin =
            {
                dShelf * nShelf[0] + dSide * nSide[0],
                dShelf * nShelf[1] + dSide * nSide[1],
                dShelf * nShelf[2] + dSide * nSide[2]
            };

            if (!GetFaceSpanAlongAxis(shelfFace, origin, nSide, out double gMin, out double gMax))
            {
                errMsg = "Raf sınırları ölçülemedi.";
                return false;
            }

            double maxGapM = MaxSideGapMm * MmToM;
            if (gMin < -0.0005 || gMin > maxGapM)
            {
                errMsg = $"Raf kenarı dikme yüzeyine bitişik değil (boşluk = {gMin * MToMm:0.0} mm, maks = {MaxSideGapMm} mm).";
                return false;
            }

            if (gMax < ((ShelfHoleSetbackMm + 5.0) * MmToM))
            {
                errMsg = $"Raf genişliği {ShelfHoleSetbackMm} mm delik mesafesi için çok dar.";
                return false;
            }

            if (!GetFaceSpanAlongAxis(shelfFace, origin, uAxis, out double uMinA, out double uMaxA) ||
                !GetFaceSpanAlongAxis(sideFace, origin, uAxis, out double uMinB, out double uMaxB))
            {
                errMsg = "Raf veya dikme derinliği ölçülemedi.";
                return false;
            }

            double ovMin = Math.Max(uMinA, uMinB);
            double ovMax = Math.Min(uMaxA, uMaxB);
            if ((ovMax - ovMin) <= 0.01)
            {
                errMsg = "Seçilen raf yüzeyi ile dikme yüzeyi çakışmıyor.";
                return false;
            }

            if (!GetFaceSpanAlongAxis(sideFace, origin, nShelf, out double vMinB, out double vMaxB))
            {
                errMsg = "Dikme dikey sınırları ölçülemedi.";
                return false;
            }

            info.ShelfBody = shelfBody;
            info.SideBody = sideBody;
            info.ShelfBottomFace = shelfFace;
            info.SideFace = sideFace;
            info.NShelf = nShelf;
            info.NSide = nSide;
            info.UAxis = uAxis;
            info.Origin = origin;
            info.UMin = ovMin;
            info.UMax = ovMax;
            info.ShelfDepth = ovMax - ovMin;
            info.VMinSide = vMinB;
            info.VMaxSide = vMaxB;
            return true;
        }

        private static List<double> ComputePinColumns(double uMin, double uMax)
        {
            var cols = new List<double>();
            double depthMm = (uMax - uMin) * MToMm;
            if (depthMm < 60.0) return cols;

            if (depthMm < 100.0)
            {
                cols.Add((uMin + uMax) * 0.5);
                return cols;
            }

            double marginM = (depthMm < 150.0 ? ShortEdgeMarginMm : EdgeMarginMm) * MmToM;
            cols.Add(uMin + marginM);
            cols.Add(uMax - marginM);
            return cols;
        }

        private static List<double> ComputePinLevels(double vMinSide, double vMaxSide)
        {
            var levels = new List<double>();
            double clearM = VerticalEdgeClearanceMm * MmToM;
            double baseV = SidePinZOffsetMm * MmToM;
            double pitchM = StepPitchMm * MmToM;

            for (int k = -StepsAbove; k <= StepsBelow; k++)
            {
                double v = baseV + k * pitchM;
                if (v >= (vMinSide + clearM) && v <= (vMaxSide - clearM))
                {
                    levels.Add(v);
                }
            }
            return levels;
        }

        private static bool BuildShelfPinHoles(ISldWorks swApp, IModelDoc2 swModel, IPartDoc swPart,
            ShelfJointInfo info, List<double> colU, List<double> rowV, int setIdx, out string errMsg)
        {
            errMsg = string.Empty;
            string suffix = $"_S{setIdx}";

            var sidePts = new List<double[]>(colU.Count * rowV.Count);
            foreach (double u in colU)
            {
                foreach (double v in rowV)
                {
                    sidePts.Add(ComputePoint3D(info.Origin, info.UAxis, u, info.NSide, 0.0, info.NShelf, v));
                }
            }

            if (!CreateScopedHoleCut(swApp, swModel, swPart, info.SideFace, info.SideBody, sidePts,
                    SidePinDiaMm * 0.5 * MmToM, SidePinDepthMm * MmToM, $"SP_Side_D{SidePinDiaMm}{suffix}", out errMsg))
                return false;

            var shelfPts = new List<double[]>(colU.Count);
            foreach (double u in colU)
            {
                shelfPts.Add(ComputePoint3D(info.Origin, info.UAxis, u, info.NSide, ShelfHoleSetbackMm * MmToM, info.NShelf, 0.0));
            }

            if (!CreateScopedHoleCut(swApp, swModel, swPart, info.ShelfBottomFace, info.ShelfBody, shelfPts,
                    ShelfHoleDiaMm * 0.5 * MmToM, ShelfHoleDepthMm * MmToM, $"SP_Shelf_D{ShelfHoleDiaMm}{suffix}", out errMsg))
                return false;

            return true;
        }

        private static int GetNextShelfIndex(IPartDoc swPart)
        {
            int idx = 1;
            while (swPart.FeatureByName($"SP_Side_D{SidePinDiaMm}_S{idx}") != null)
            {
                idx++;
            }
            return idx;
        }
    }
}
