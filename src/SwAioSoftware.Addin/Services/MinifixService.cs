using System;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using static SwAioSoftware.Addin.Services.MultiBodyGeometryHelper;

namespace SwAioSoftware.Addin.Services
{
    public sealed class MinifixService
    {
        private const double BoardThicknessNominalMm = 18.0;
        private const double CamDiaMm = 15.0;
        private const double CamDepthMm = 13.5;
        private const double BoltSetbackBMm = 34.0;
        private const double BoltShaftDiaMm = 8.0;
        private const double BoltShaftDepthMm = 34.0;
        private const double SleeveDiaMm = 10.0;
        private const double SleeveDepthMm = 12.0;
        private const double DowelDiaMm = 8.0;
        private const double DowelEdgeDepthMm = 20.0;
        private const double DowelFaceDepthMm = 12.0;

        private const double EdgeMarginMm = 50.0;
        private const double ShortEdgeMarginMm = 37.0;
        private const double DowelOffsetMm = 32.0;
        private const double MaxMinifixSpacingMm = 350.0;
        private const double MinHoleClearanceMm = 24.0;
        private const bool AddIntermediateDowels = true;

        private const double ContactTolMm = 0.5;
        private const double NormalTol = 0.01;

        private sealed class JointInfo
        {
            public IBody2 BodyA = null!;
            public IBody2 BodyB = null!;
            public IFace2 CamFace = null!;
            public IFace2 ButtFaceA = null!;
            public IFace2 HostFace = null!;
            public double[] NCam = new double[3];
            public double[] NHost = new double[3];
            public double[] UAxis = new double[3];
            public double[] Origin = new double[3];
            public double ThicknessA;
            public double UMin;
            public double UMax;
            public double JointLength;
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
                swApp.SendMsgToUser2("Minifix Sistem aktif bir Çok Gövdeli Parça (.SLDPRT) belgesi gerektirir.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var part = (IPartDoc)doc;
            var selMgr = doc.ISelectionManager;

            if (selMgr.GetSelectedObjectCount2(-1) != 2)
            {
                swApp.SendMsgToUser2(
                    "Lütfen Ctrl tuşuna basarak tam İKİ düzlemsel yüzey seçin:\n\n" +
                    "1. Önce KAMLİ yüzey (Minifix 15 mm kovan açılacak panel yüzeyi).\n" +
                    "2. Sonra DÜBELLİ / BAĞLANTI yüzeyi (karşı panel yüzeyi).",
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

            if (!AnalyzeJoint(face1, face2, out var joint, out string errMsg))
            {
                swApp.SendMsgToUser2($"Bağlantı analiz edilemedi:\n\n{errMsg}", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            ComputeConnectorLayout(joint.UMin, joint.UMax, out var mfPos, out var dwPos);
            if (mfPos.Count == 0)
            {
                swApp.SendMsgToUser2($"Bağlantı uzunluğu ({joint.JointLength * MToMm:0.0} mm) Minifix için çok kısa.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            double thickMm = joint.ThicknessA * MToMm;
            string thickWarn = Math.Abs(thickMm - BoardThicknessNominalMm) > 0.5
                ? $"\nUYARI: Panel kalınlığı {thickMm:0.0} mm (standart {BoardThicknessNominalMm:0.0} mm). Cumba delikleri {thickMm / 2.0:0.00} mm merkezlenecektir."
                : string.Empty;

            string summary =
                $"Bağlantı tespit edildi:\n\n" +
                $"  Bağlantı Uzunluğu : {joint.JointLength * MToMm:0.0} mm\n" +
                $"  Panel Kalınlığı   : {thickMm:0.0} mm\n" +
                $"  Minifix Seti      : {mfPos.Count} adet (Kam D{CamDiaMm}x{CamDepthMm}, B={BoltSetbackBMm})\n" +
                $"  Kavela (8x30)     : {dwPos.Count} adet{thickWarn}\n\n" +
                $"Delikler açılsın mı?";

            int confirm = swApp.SendMsgToUser2(summary, (int)swMessageBoxIcon_e.swMbQuestion, (int)swMessageBoxBtn_e.swMbYesNo);
            if (confirm != (int)swMessageBoxResult_e.swMbHitYes) return;

            int jointIndex = GetNextJointIndex(part);
            doc.Extension.StartRecordingUndoObject();

            bool ok = BuildAllJointHoles(swApp, doc, part, joint, mfPos, dwPos, jointIndex, out errMsg);

            doc.Extension.FinishRecordingUndoObject2($"Minifix & Dowel Joint J{jointIndex}", false);

            if (!ok)
            {
                swApp.SendMsgToUser2($"Delikler oluşturulurken hata:\n\n{errMsg}\n\nCtrl+Z ile geri alabilirsiniz.", (int)swMessageBoxIcon_e.swMbStop, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            doc.ClearSelection2(true);
            doc.EditRebuild3();

            swApp.SendMsgToUser2($"Bağlantı J{jointIndex} tamamlandı: {mfPos.Count} Minifix ve {dwPos.Count} Kavela açıldı.", (int)swMessageBoxIcon_e.swMbInformation, (int)swMessageBoxBtn_e.swMbOk);
        }

        private static bool AnalyzeJoint(IFace2 camFace, IFace2 hostFace, out JointInfo joint, out string errMsg)
        {
            joint = new JointInfo();
            errMsg = string.Empty;

            var bodyA = camFace.IGetBody();
            var bodyB = hostFace.IGetBody();
            if (bodyA == null || bodyB == null)
            {
                errMsg = "Seçilen yüzeylerden katı gövdeler çözümlenemedi.";
                return false;
            }

            if (bodyA.Name == bodyB.Name)
            {
                errMsg = $"Her iki yüzey de aynı gövdeye ({bodyA.Name}) ait. Lütfen iki ayrı panel gövdesi seçin.";
                return false;
            }

            if (!GetFacePlane(camFace, out var nCam, out var pCam) || !GetFacePlane(hostFace, out var nHost, out var pHost))
            {
                errMsg = "Her iki seçilen yüzey de düzlemsel olmalıdır.";
                return false;
            }

            if (Math.Abs(VecDot(nCam, nHost)) > NormalTol)
            {
                errMsg = "Seçilen yüzeyler birbirine dik (90 derece) değil.";
                return false;
            }

            var uAxis = new double[3];
            VecCross(nCam, nHost, uAxis);
            VecNormalize(uAxis);

            double dCam = VecDot(pCam, nCam);
            double dHost = VecDot(pHost, nHost);
            double[] origin =
            {
                dCam * nCam[0] + dHost * nHost[0],
                dCam * nCam[1] + dHost * nHost[1],
                dCam * nCam[2] + dHost * nHost[2]
            };

            if (!GetFaceSpanAlongAxis(hostFace, origin, uAxis, out double uMinB, out double uMaxB))
            {
                errMsg = "Karşı panel yüzey sınırları ölçülemedi.";
                return false;
            }

            var buttFace = FindContactButtFace(bodyA, pHost, nHost, origin, uAxis, uMinB, uMaxB, out double uMinOv, out double uMaxOv);
            if (buttFace == null)
            {
                errMsg = $"İlk panelde ({bodyA.Name}) ikinci panele ({bodyB.Name}) temas eden cumba yüzeyi bulunamadı (tolerans <= {ContactTolMm} mm).";
                return false;
            }

            double[] negNCam = { -nCam[0], -nCam[1], -nCam[2] };
            if (!GetFaceSpanAlongAxis(buttFace, origin, negNCam, out double tMin, out double tMax))
            {
                errMsg = "Panel kalınlığı ölçülemedi.";
                return false;
            }

            double thicknessA = tMax - tMin;
            if (thicknessA < 0.005)
            {
                errMsg = $"Ölçülen panel kalınlığı ({thicknessA * MToMm:0.0} mm) çok küçük.";
                return false;
            }

            joint.BodyA = bodyA;
            joint.BodyB = bodyB;
            joint.CamFace = camFace;
            joint.ButtFaceA = buttFace;
            joint.HostFace = hostFace;
            joint.NCam = nCam;
            joint.NHost = nHost;
            joint.UAxis = uAxis;
            joint.Origin = origin;
            joint.ThicknessA = thicknessA;
            joint.UMin = uMinOv;
            joint.UMax = uMaxOv;
            joint.JointLength = uMaxOv - uMinOv;
            return true;
        }

        private static IFace2? FindContactButtFace(IBody2 bodyA, double[] pHost, double[] nHost, double[] origin, double[] uAxis,
            double uMinB, double uMaxB, out double bestUMin, out double bestUMax)
        {
            bestUMin = 0.0;
            bestUMax = 0.0;
            IFace2? bestFace = null;
            double bestOverlap = 0.0;
            double tolM = ContactTolMm * MmToM;

            var swFace = bodyA.IGetFirstFace();
            while (swFace != null)
            {
                if (GetFacePlane(swFace, out var nF, out var pF) && VecDot(nF, nHost) < (-1.0 + NormalTol))
                {
                    double[] diff = { pF[0] - pHost[0], pF[1] - pHost[1], pF[2] - pHost[2] };
                    if (Math.Abs(VecDot(diff, nHost)) <= tolM &&
                        GetFaceSpanAlongAxis(swFace, origin, uAxis, out double uMinA, out double uMaxA))
                    {
                        double ovMin = Math.Max(uMinA, uMinB);
                        double ovMax = Math.Min(uMaxA, uMaxB);
                        if ((ovMax - ovMin) > bestOverlap)
                        {
                            bestOverlap = ovMax - ovMin;
                            bestUMin = ovMin;
                            bestUMax = ovMax;
                            bestFace = swFace;
                        }
                    }
                }
                swFace = swFace.IGetNextFace();
            }

            return bestFace;
        }

        private static void ComputeConnectorLayout(double uMin, double uMax, out List<double> mfPos, out List<double> dwPos)
        {
            mfPos = new List<double>();
            dwPos = new List<double>();
            double lengthMm = (uMax - uMin) * MToMm;

            if (lengthMm < 50.0) return;

            if (lengthMm < 100.0)
            {
                mfPos.Add((uMin + uMax) * 0.5);
                return;
            }

            if (lengthMm < 180.0)
            {
                double sm = ShortEdgeMarginMm * MmToM;
                mfPos.Add(uMin + sm);
                mfPos.Add(uMax - sm);

                double midU = (uMin + uMax) * 0.5;
                if (((midU - mfPos[0]) * MToMm) >= MinHoleClearanceMm)
                {
                    dwPos.Add(midU);
                }
                return;
            }

            double marginM = EdgeMarginMm * MmToM;
            double dowelOffM = DowelOffsetMm * MmToM;
            double firstMf = uMin + marginM;
            double lastMf = uMax - marginM;
            double spanMm = (lastMf - firstMf) * MToMm;

            int intervals = (int)Math.Floor(spanMm / MaxMinifixSpacingMm);
            if ((spanMm - intervals * MaxMinifixSpacingMm) > 0.001) intervals++;
            if (intervals < 1) intervals = 1;

            int count = intervals + 1;
            double stepM = (lastMf - firstMf) / intervals;
            for (int i = 0; i < count; i++)
            {
                mfPos.Add(firstMf + i * stepM);
            }

            TryAddDowel(firstMf + dowelOffM, mfPos, dwPos);
            TryAddDowel(lastMf - dowelOffM, mfPos, dwPos);

            if (AddIntermediateDowels && mfPos.Count > 2)
            {
                for (int i = 1; i < mfPos.Count - 1; i++)
                {
                    TryAddDowel(mfPos[i] + dowelOffM, mfPos, dwPos);
                }
            }
        }

        private static void TryAddDowel(double candidateU, List<double> mfPos, List<double> dwList)
        {
            double minClearM = MinHoleClearanceMm * MmToM;
            foreach (double m in mfPos)
            {
                if (Math.Abs(candidateU - m) < minClearM) return;
            }
            foreach (double d in dwList)
            {
                if (Math.Abs(candidateU - d) < minClearM) return;
            }
            dwList.Add(candidateU);
        }

        private static bool BuildAllJointHoles(ISldWorks swApp, IModelDoc2 swModel, IPartDoc swPart,
            JointInfo joint, List<double> mfPos, List<double> dwPos, int jointIdx, out string errMsg)
        {
            errMsg = string.Empty;
            double halfThick = joint.ThicknessA * 0.5;
            string suffix = $"_J{jointIdx}";

            var camPts = new List<double[]>(mfPos.Count);
            var boltPts = new List<double[]>(mfPos.Count);
            foreach (double u in mfPos)
            {
                camPts.Add(ComputePoint3D(joint.Origin, joint.UAxis, u, joint.NHost, BoltSetbackBMm * MmToM, joint.NCam, 0.0));
                boltPts.Add(ComputePoint3D(joint.Origin, joint.UAxis, u, joint.NHost, 0.0, joint.NCam, -halfThick));
            }

            if (!CreateScopedHoleCut(swApp, swModel, swPart, joint.CamFace, joint.BodyA, camPts,
                    CamDiaMm * 0.5 * MmToM, CamDepthMm * MmToM, $"MF_Cam_D{CamDiaMm}{suffix}", out errMsg))
                return false;

            if (!CreateScopedHoleCut(swApp, swModel, swPart, joint.ButtFaceA, joint.BodyA, boltPts,
                    BoltShaftDiaMm * 0.5 * MmToM, BoltShaftDepthMm * MmToM, $"MF_Bolt_D{BoltShaftDiaMm}{suffix}", out errMsg))
                return false;

            if (!CreateScopedHoleCut(swApp, swModel, swPart, joint.HostFace, joint.BodyB, boltPts,
                    SleeveDiaMm * 0.5 * MmToM, SleeveDepthMm * MmToM, $"MF_Sleeve_D{SleeveDiaMm}{suffix}", out errMsg))
                return false;

            if (dwPos.Count > 0)
            {
                var dwPts = new List<double[]>(dwPos.Count);
                foreach (double u in dwPos)
                {
                    dwPts.Add(ComputePoint3D(joint.Origin, joint.UAxis, u, joint.NHost, 0.0, joint.NCam, -halfThick));
                }

                if (!CreateScopedHoleCut(swApp, swModel, swPart, joint.ButtFaceA, joint.BodyA, dwPts,
                        DowelDiaMm * 0.5 * MmToM, DowelEdgeDepthMm * MmToM, $"DW_Edge_D{DowelDiaMm}{suffix}", out errMsg))
                    return false;

                if (!CreateScopedHoleCut(swApp, swModel, swPart, joint.HostFace, joint.BodyB, dwPts,
                        DowelDiaMm * 0.5 * MmToM, DowelFaceDepthMm * MmToM, $"DW_Face_D{DowelDiaMm}{suffix}", out errMsg))
                    return false;
            }

            return true;
        }

        private static int GetNextJointIndex(IPartDoc swPart)
        {
            int idx = 1;
            while (swPart.FeatureByName($"MF_Cam_D{CamDiaMm}_J{idx}") != null)
            {
                idx++;
            }
            return idx;
        }
    }
}
