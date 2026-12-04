using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Services
{
    public sealed class DxfExportSummary
    {
        public bool Success { get; set; }
        public int PanelCount { get; set; }
        public int TotalHoles { get; set; }
        public int SkippedBodies { get; set; }
        public string OutputPath { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
    }

    public sealed class DxfExportService
    {
        private const double MToMm = 1000.0;
        private const double MinPanelThicknessMm = 2.0;
        private const double MinPanelAreaM2 = 0.001;
        private const double ViewGapMm = 80.0;
        private const double RowGapMm = 140.0;
        private const double LabelTextHeightMm = 14.0;
        private const double HoleTextHeightMm = 5.0;
        private const bool ShowHoleCallouts = true;
        private const int SplineSegments = 24;

        private const string LyrCutOuter = "CUT_OUTER";
        private const string LyrCutInner = "CUT_INNER";
        private const string LyrHiddenFace = "HIDDEN_FACE_HOLES";
        private const string LyrHiddenEdge = "HIDDEN_EDGE_HOLES";
        private const string LyrEdgeCenter = "EDGE_DRILL_CENTER";
        private const string LyrText = "TEXT_LABELS";

        private sealed class HoleRec
        {
            public int HoleType; // 1=Front, 2=Back, 3=Through, 4=Edge/Cumba
            public double DiaMm;
            public double DepthMm;
            public double X1, Y1, X2, Y2;
            public double ZMin, ZMax;
        }

        private sealed class PanelRec
        {
            public IBody2 Body = null!;
            public string BodyName = string.Empty;
            public IFace2 FrontFace = null!;
            public IFace2 BackFace = null!;
            public double[] NFront = new double[3];
            public double[] UAxis = new double[3];
            public double[] VAxis = new double[3];
            public double[] Origin = new double[3];
            public double LengthMm;
            public double WidthMm;
            public double ThicknessMm;
        }

        private sealed class DxfLayer
        {
            public string Name = string.Empty;
            public int Color;
            public string LineType = "CONTINUOUS";
        }

        private readonly List<string> _entities = new();
        private readonly List<DxfLayer> _layers = new();

        public DxfExportSummary ExportActivePart(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null)
            {
                return new DxfExportSummary { Success = false, Message = "Aktif bir SolidWorks belgesi bulunamadı." };
            }

            if (doc.GetType() != (int)swDocumentTypes_e.swDocPART)
            {
                return new DxfExportSummary { Success = false, Message = "Bu araç aktif bir Çok Gövdeli Parça (.SLDPRT) belgesi gerektirir." };
            }

            var part = (IPartDoc)doc;
            var bodiesObj = part.GetBodies2((int)swBodyType_e.swSolidBody, true);
            if (bodiesObj is not object[] bodies || bodies.Length == 0)
            {
                return new DxfExportSummary { Success = false, Message = "Parça içinde görünür katı gövde bulunamadı." };
            }

            string outPath = BuildOutputDxfPath(doc);
            InitDxfBuffers();

            int panelCount = 0;
            int skippedCount = 0;
            int totalHoles = 0;
            double curY = 0.0;

            foreach (var obj in bodies)
            {
                if (obj is not IBody2 swBody) continue;

                if (AnalyzePanelBody(swBody, out var pnl))
                {
                    panelCount++;
                    var holes = ExtractPanelHoles(pnl);
                    totalHoles += holes.Count;

                    double rowBottomY = curY - pnl.WidthMm;
                    double frontOffX = 0.0;
                    double backOffX = pnl.LengthMm + ViewGapMm;

                    EmitPanelView(pnl, false, frontOffX, rowBottomY, holes, panelCount);
                    EmitPanelView(pnl, true, backOffX, rowBottomY, holes, panelCount);

                    curY = rowBottomY - RowGapMm;
                }
                else
                {
                    skippedCount++;
                }
            }

            if (panelCount == 0)
            {
                return new DxfExportSummary { Success = false, Message = "Geçerli düz panel gövdesi tespit edilemedi." };
            }

            WriteDxfFile(outPath);

            return new DxfExportSummary
            {
                Success = true,
                PanelCount = panelCount,
                TotalHoles = totalHoles,
                SkippedBodies = skippedCount,
                OutputPath = outPath,
                Message = $"DXF dışa aktarma başarıyla tamamlandı!\n\n" +
                          $"  Aktarılan Panel : {panelCount} ({panelCount * 2} görünüm: FRONT + BACK)\n" +
                          $"  Tespit Edilen Delik : {totalHoles}\n" +
                          $"  Atlanan Gövde : {skippedCount}\n" +
                          $"  Ölçek / Birim : 1:1 (mm)\n" +
                          $"  Çıktı Dosyası : {outPath}"
            };
        }

        private static string BuildOutputDxfPath(IModelDoc2 doc)
        {
            string fullPath = doc.GetPathName();
            if (!string.IsNullOrEmpty(fullPath))
            {
                string? parentDir = Path.GetDirectoryName(fullPath);
                if (!string.IsNullOrEmpty(parentDir) && Directory.Exists(parentDir))
                {
                    string baseName = Path.GetFileNameWithoutExtension(fullPath);
                    return Path.Combine(parentDir, $"{baseName}_Panels.dxf");
                }
            }

            string deskDir = System.Environment.GetFolderPath(System.Environment.SpecialFolder.DesktopDirectory);
            if (string.IsNullOrEmpty(deskDir) || !Directory.Exists(deskDir))
            {
                deskDir = Path.GetTempPath();
            }

            string docTitle = doc.GetTitle();
            if (string.IsNullOrWhiteSpace(docTitle)) docTitle = "SolidWorks";
            docTitle = Path.GetFileNameWithoutExtension(docTitle);

            return Path.Combine(deskDir, $"{docTitle}_Panels.dxf");
        }

        #region Panel Geometry & Thickness Auto-Detection

        private static bool AnalyzePanelBody(IBody2 swBody, out PanelRec pnl)
        {
            pnl = new PanelRec();

            var faces = new List<IFace2>();
            var normals = new List<double[]>();
            var points = new List<double[]>();
            var areas = new List<double>();

            var swFace = swBody.IGetFirstFace();
            while (swFace != null)
            {
                if (GetFacePlane(swFace, out var nF, out var pF))
                {
                    faces.Add(swFace);
                    normals.Add(nF);
                    points.Add(pF);
                    areas.Add(swFace.GetArea());
                }
                swFace = swFace.IGetNextFace();
            }

            if (faces.Count < 2) return false;

            int frontIdx = 0;
            for (int i = 1; i < faces.Count; i++)
            {
                if (areas[i] > areas[frontIdx]) frontIdx = i;
            }

            if (areas[frontIdx] < MinPanelAreaM2) return false;

            var nFront = normals[frontIdx];
            var pFront = points[frontIdx];

            int backIdx = -1;
            double bestBackArea = -1.0;
            for (int i = 0; i < faces.Count; i++)
            {
                if (i == frontIdx) continue;
                double dot = VecDot(normals[i], nFront);
                if (dot < -0.99 && areas[i] > bestBackArea)
                {
                    bestBackArea = areas[i];
                    backIdx = i;
                }
            }

            if (backIdx < 0) return false;

            double[] diff =
            {
                pFront[0] - points[backIdx][0],
                pFront[1] - points[backIdx][1],
                pFront[2] - points[backIdx][2]
            };

            double thickMm = Math.Abs(VecDot(diff, nFront)) * MToMm;
            if (thickMm < MinPanelThicknessMm) return false;

            var uAxis = new double[3];
            if (!GetLongestOuterEdgeDir(faces[frontIdx], nFront, uAxis))
            {
                BuildFallbackPerpVector(nFront, uAxis);
            }

            var vAxis = new double[3];
            VecCross(nFront, uAxis, vAxis);
            VecNormalize(vAxis);

            if (!GetFaceSpanAlongAxis(faces[frontIdx], pFront, uAxis, out double uMin, out double uMax)) return false;
            if (!GetFaceSpanAlongAxis(faces[frontIdx], pFront, vAxis, out double vMin, out double vMax)) return false;

            double lenMm = (uMax - uMin) * MToMm;
            double widMm = (vMax - vMin) * MToMm;
            if (lenMm < 5.0 || widMm < 5.0) return false;

            if (widMm > lenMm + 0.5)
            {
                uAxis = new[] { vAxis[0], vAxis[1], vAxis[2] };
                VecCross(nFront, uAxis, vAxis);
                VecNormalize(vAxis);
                GetFaceSpanAlongAxis(faces[frontIdx], pFront, uAxis, out uMin, out uMax);
                GetFaceSpanAlongAxis(faces[frontIdx], pFront, vAxis, out vMin, out vMax);
                lenMm = (uMax - uMin) * MToMm;
                widMm = (vMax - vMin) * MToMm;
            }

            double[] origin =
            {
                pFront[0] + uMin * uAxis[0] + vMin * vAxis[0],
                pFront[1] + uMin * uAxis[1] + vMin * vAxis[1],
                pFront[2] + uMin * uAxis[2] + vMin * vAxis[2]
            };

            pnl.Body = swBody;
            pnl.BodyName = swBody.Name;
            pnl.FrontFace = faces[frontIdx];
            pnl.BackFace = faces[backIdx];
            Array.Copy(nFront, pnl.NFront, 3);
            Array.Copy(uAxis, pnl.UAxis, 3);
            Array.Copy(vAxis, pnl.VAxis, 3);
            Array.Copy(origin, pnl.Origin, 3);
            pnl.LengthMm = lenMm;
            pnl.WidthMm = widMm;
            pnl.ThicknessMm = thickMm;

            return true;
        }

        private static bool GetLongestOuterEdgeDir(IFace2 swFace, double[] nFace, double[] outDir)
        {
            bool found = false;
            double bestLen = 0.0;

            var swLoop = swFace.IGetFirstLoop();
            while (swLoop != null)
            {
                if (swLoop.IsOuter())
                {
                    if (swLoop.GetEdges() is object[] edges)
                    {
                        foreach (var obj in edges)
                        {
                            if (obj is not IEdge swEdge) continue;
                            var swCurve = swEdge.IGetCurve();
                            if (swCurve == null || !swCurve.IsLine()) continue;

                            var v1 = swEdge.IGetStartVertex();
                            var v2 = swEdge.IGetEndVertex();
                            if (v1 == null || v2 == null) continue;

                            if (v1.GetPoint() is double[] p1 && v2.GetPoint() is double[] p2)
                            {
                                double[] d = { p2[0] - p1[0], p2[1] - p1[1], p2[2] - p1[2] };
                                double dn = VecDot(d, nFace);
                                d[0] -= dn * nFace[0];
                                d[1] -= dn * nFace[1];
                                d[2] -= dn * nFace[2];
                                double mag = Math.Sqrt(d[0] * d[0] + d[1] * d[1] + d[2] * d[2]);
                                if (mag > bestLen)
                                {
                                    bestLen = mag;
                                    outDir[0] = d[0] / mag;
                                    outDir[1] = d[1] / mag;
                                    outDir[2] = d[2] / mag;
                                    found = true;
                                }
                            }
                        }
                    }
                }
                swLoop = swLoop.IGetNext();
            }

            return found;
        }

        #endregion

        #region Cylindrical Hole Detection

        private static List<HoleRec> ExtractPanelHoles(PanelRec pnl)
        {
            var holes = new List<HoleRec>();
            var swFace = pnl.Body.IGetFirstFace();

            while (swFace != null)
            {
                var swSurf = swFace.IGetSurface();
                if (swSurf != null && swSurf.IsCylinder())
                {
                    if (AnalyzeCylinderFace(swFace, swSurf, pnl, out var rec))
                    {
                        if (!TryMergeDuplicateHole(holes, rec))
                        {
                            holes.Add(rec);
                        }
                    }
                }
                swFace = swFace.IGetNextFace();
            }

            return holes;
        }

        private static bool AnalyzeCylinderFace(IFace2 swFace, ISurface swSurf, PanelRec pnl, out HoleRec outRec)
        {
            outRec = new HoleRec();

            if (swSurf.CylinderParams is not double[] cParams || cParams.Length < 7) return false;

            double[] cylOrg = { cParams[0], cParams[1], cParams[2] };
            double[] cylAxis = { cParams[3], cParams[4], cParams[5] };
            double cylRadM = cParams[6];
            VecNormalize(cylAxis);

            double diaMm = cylRadM * 2000.0;
            if (diaMm < 1.0 || diaMm > 120.0) return false;

            if (swFace.GetEdges() is not object[] edges || edges.Length == 0) return false;

            bool foundPt = false;
            double[] samplePt = new double[3];
            double aMin = 0.0, aMax = 0.0;

            foreach (var obj in edges)
            {
                if (obj is not IEdge swEdge) continue;
                if (swEdge.GetCurveParams2() is not double[] ep || ep.Length < 8) continue;

                double t0 = ep[6], t1 = ep[7];
                for (int s = 0; s <= 8; s++)
                {
                    double t = t0 + (t1 - t0) * (s / 8.0);
                    if (swEdge.Evaluate(t) is not double[] pt || pt.Length < 3) continue;

                    double[] rel = { pt[0] - cylOrg[0], pt[1] - cylOrg[1], pt[2] - cylOrg[2] };
                    double proj = VecDot(rel, cylAxis);

                    if (!foundPt)
                    {
                        Array.Copy(pt, samplePt, 3);
                        aMin = proj;
                        aMax = proj;
                        foundPt = true;
                    }
                    else
                    {
                        if (proj < aMin) aMin = proj;
                        if (proj > aMax) aMax = proj;
                    }
                }
            }

            if (!foundPt) return false;
            double depthMm = (aMax - aMin) * MToMm;
            if (depthMm < 0.5) return false;

            if (swSurf.EvaluateAtPoint(samplePt[0], samplePt[1], samplePt[2]) is not double[] vEval || vEval.Length < 3)
                return false;

            double[] outN = { vEval[0], vEval[1], vEval[2] };
            if (swFace.FaceInSurfaceSense())
            {
                outN[0] = -outN[0];
                outN[1] = -outN[1];
                outN[2] = -outN[2];
            }

            double[] sRel = { samplePt[0] - cylOrg[0], samplePt[1] - cylOrg[1], samplePt[2] - cylOrg[2] };
            double sProj = VecDot(sRel, cylAxis);
            double[] radVec =
            {
                sRel[0] - sProj * cylAxis[0],
                sRel[1] - sProj * cylAxis[1],
                sRel[2] - sProj * cylAxis[2]
            };

            if (VecDot(outN, radVec) >= 0.0) return false;

            double[] pA = { cylOrg[0] + aMin * cylAxis[0], cylOrg[1] + aMin * cylAxis[1], cylOrg[2] + aMin * cylAxis[2] };
            double[] pB = { cylOrg[0] + aMax * cylAxis[0], cylOrg[1] + aMax * cylAxis[1], cylOrg[2] + aMax * cylAxis[2] };

            WorldToPanelLocal(pnl, pA, out double lx1, out double ly1, out double lz1);
            WorldToPanelLocal(pnl, pB, out double lx2, out double ly2, out double lz2);

            double dotFace = Math.Abs(VecDot(cylAxis, pnl.NFront));

            outRec.DiaMm = diaMm;
            outRec.DepthMm = depthMm;
            outRec.X1 = lx1;
            outRec.Y1 = ly1;
            outRec.X2 = lx2;
            outRec.Y2 = ly2;
            outRec.ZMin = Math.Min(lz1, lz2);
            outRec.ZMax = Math.Max(lz1, lz2);

            if (dotFace > 0.98)
            {
                bool touchesFront = outRec.ZMax >= -0.6;
                bool touchesBack = outRec.ZMin <= (-pnl.ThicknessMm + 0.6);

                if (touchesFront && touchesBack) outRec.HoleType = 3;
                else if (touchesFront) outRec.HoleType = 1;
                else if (touchesBack) outRec.HoleType = 2;
                else return false;

                return true;
            }
            if (dotFace < 0.05)
            {
                outRec.HoleType = 4;
                return true;
            }

            return false;
        }

        private static bool TryMergeDuplicateHole(List<HoleRec> holes, HoleRec rec)
        {
            foreach (var h in holes)
            {
                if (h.HoleType == rec.HoleType && Math.Abs(h.DiaMm - rec.DiaMm) < 0.15)
                {
                    if (rec.HoleType <= 3)
                    {
                        if (Math.Abs(h.X1 - rec.X1) < 0.2 && Math.Abs(h.Y1 - rec.Y1) < 0.2)
                        {
                            h.ZMin = Math.Min(h.ZMin, rec.ZMin);
                            h.ZMax = Math.Max(h.ZMax, rec.ZMax);
                            h.DepthMm = h.ZMax - h.ZMin;
                            return true;
                        }
                    }
                    else
                    {
                        double mx1 = (h.X1 + h.X2) * 0.5;
                        double my1 = (h.Y1 + h.Y2) * 0.5;
                        double mx2 = (rec.X1 + rec.X2) * 0.5;
                        double my2 = (rec.Y1 + rec.Y2) * 0.5;
                        double dist = Math.Sqrt(Math.Pow(mx1 - mx2, 2) + Math.Pow(my1 - my2, 2));
                        if (dist < 1.0)
                        {
                            if (rec.DepthMm > h.DepthMm)
                            {
                                h.X1 = rec.X1; h.Y1 = rec.Y1;
                                h.X2 = rec.X2; h.Y2 = rec.Y2;
                                h.DepthMm = rec.DepthMm;
                            }
                            return true;
                        }
                    }
                }
            }
            return false;
        }

        #endregion

        #region DXF View Emission

        private void EmitPanelView(PanelRec pnl, bool isBackView, double offX, double offY, List<HoleRec> holes, int panelNum)
        {
            var viewFace = isBackView ? pnl.BackFace : pnl.FrontFace;
            EmitFaceContours(pnl, viewFace, isBackView, offX, offY);

            foreach (var h in holes)
            {
                if (h.HoleType <= 3)
                {
                    MapToView2D(pnl, h.X1, h.Y1, isBackView, offX, offY, out double cx, out double cy);
                    bool isVisible;
                    string lyr;

                    if (h.HoleType == 3)
                    {
                        isVisible = true;
                        lyr = "DRILL_THRU_D" + FmtClean(h.DiaMm);
                        EnsureLayer(lyr, 4, "CONTINUOUS");
                    }
                    else if ((h.HoleType == 1 && !isBackView) || (h.HoleType == 2 && isBackView))
                    {
                        isVisible = true;
                        lyr = "DRILL_D" + FmtClean(h.DiaMm) + "_Z" + FmtClean(h.DepthMm);
                        EnsureLayer(lyr, 3, "CONTINUOUS");
                    }
                    else
                    {
                        isVisible = false;
                        lyr = LyrHiddenFace;
                    }

                    AddDxfCircle(lyr, cx, cy, h.DiaMm * 0.5);

                    if (ShowHoleCallouts && isVisible && h.DiaMm >= 10.0)
                    {
                        AddDxfText(LyrText, cx + h.DiaMm * 0.5 + 2.0, cy - HoleTextHeightMm * 0.4,
                            HoleTextHeightMm, "D" + FmtClean(h.DiaMm) + "x" + FmtClean(h.DepthMm));
                    }
                }
                else
                {
                    MapToView2D(pnl, h.X1, h.Y1, isBackView, offX, offY, out double x1, out double y1);
                    MapToView2D(pnl, h.X2, h.Y2, isBackView, offX, offY, out double x2, out double y2);

                    double dx = x2 - x1;
                    double dy = y2 - y1;
                    double len = Math.Sqrt(dx * dx + dy * dy);
                    if (len > 0.5)
                    {
                        double ux = dx / len;
                        double uy = dy / len;
                        double px = -uy * (h.DiaMm * 0.5);
                        double py = ux * (h.DiaMm * 0.5);

                        AddDxfLine(LyrHiddenEdge, x1 + px, y1 + py, x2 + px, y2 + py);
                        AddDxfLine(LyrHiddenEdge, x2 + px, y2 + py, x2 - px, y2 - py);
                        AddDxfLine(LyrHiddenEdge, x2 - px, y2 - py, x1 - px, y1 - py);
                        AddDxfLine(LyrHiddenEdge, x1 - px, y1 - py, x1 + px, y1 + py);
                        AddDxfLine(LyrEdgeCenter, x1 - 2.0 * ux, y1 - 2.0 * uy, x2 + 2.0 * ux, y2 + 2.0 * uy);
                    }
                }
            }

            string viewTag = isBackView ? "BACK" : "FRONT";
            string lbl = $"P{panelNum:00} | {SanitizeAscii(pnl.BodyName)} | {viewTag} | {FmtClean(pnl.LengthMm)} x {FmtClean(pnl.WidthMm)} x {FmtClean(pnl.ThicknessMm)} mm";
            AddDxfText(LyrText, offX, offY + pnl.WidthMm + 12.0, LabelTextHeightMm, lbl);
        }

        private void EmitFaceContours(PanelRec pnl, IFace2 swFace, bool isBackView, double offX, double offY)
        {
            var swLoop = swFace.IGetFirstLoop();
            while (swLoop != null)
            {
                bool isOuter = swLoop.IsOuter();
                if (swLoop.GetEdges() is object[] edges && edges.Length > 0)
                {
                    bool skipLoop = false;
                    if (!isOuter && edges.Length == 1 && edges[0] is IEdge e0)
                    {
                        var c0 = e0.IGetCurve();
                        if (c0 != null && c0.IsCircle()) skipLoop = true;
                    }

                    if (!skipLoop)
                    {
                        string lyr = isOuter ? LyrCutOuter : LyrCutInner;
                        foreach (var obj in edges)
                        {
                            if (obj is IEdge swEdge)
                            {
                                EmitEdgeEntity(pnl, swEdge, isBackView, offX, offY, lyr);
                            }
                        }
                    }
                }
                swLoop = swLoop.IGetNext();
            }
        }

        private void EmitEdgeEntity(PanelRec pnl, IEdge swEdge, bool isBackView, double offX, double offY, string lyr)
        {
            var swCurve = swEdge.IGetCurve();
            if (swCurve == null) return;
            if (swEdge.GetCurveParams2() is not double[] ep || ep.Length < 8) return;

            double t0 = ep[6], t1 = ep[7];

            if (swCurve.IsLine())
            {
                if (swEdge.Evaluate(t0) is double[] p1 && swEdge.Evaluate(t1) is double[] p2)
                {
                    WorldToView2D(pnl, p1, isBackView, offX, offY, out double x1, out double y1);
                    WorldToView2D(pnl, p2, isBackView, offX, offY, out double x2, out double y2);
                    AddDxfLine(lyr, x1, y1, x2, y2);
                }
            }
            else if (swCurve.IsCircle())
            {
                if (swCurve.CircleParams is double[] cp && cp.Length >= 7)
                {
                    double[] c3 = { cp[0], cp[1], cp[2] };
                    double radMm = cp[6] * MToMm;
                    WorldToView2D(pnl, c3, isBackView, offX, offY, out double cx, out double cy);

                    var vS = swEdge.IGetStartVertex();
                    var vE = swEdge.IGetEndVertex();
                    if (vS == null || vE == null)
                    {
                        AddDxfCircle(lyr, cx, cy, radMm);
                    }
                    else if (swEdge.Evaluate(t0) is double[] ps &&
                             swEdge.Evaluate((t0 + t1) * 0.5) is double[] pm &&
                             swEdge.Evaluate(t1) is double[] pe)
                    {
                        WorldToView2D(pnl, ps, isBackView, offX, offY, out double sx, out double sy);
                        WorldToView2D(pnl, pm, isBackView, offX, offY, out double mx, out double my);
                        WorldToView2D(pnl, pe, isBackView, offX, offY, out double ex, out double ey);

                        if (Math.Sqrt(Math.Pow(sx - ex, 2) + Math.Pow(sy - ey, 2)) < 0.01)
                        {
                            AddDxfCircle(lyr, cx, cy, radMm);
                        }
                        else
                        {
                            double angS = Atan2Deg(sy - cy, sx - cx);
                            double angM = Atan2Deg(my - cy, mx - cx);
                            double angE = Atan2Deg(ey - cy, ex - cx);

                            if (IsAngleBetweenCcw(angM, angS, angE))
                                AddDxfArc(lyr, cx, cy, radMm, angS, angE);
                            else
                                AddDxfArc(lyr, cx, cy, radMm, angE, angS);
                        }
                    }
                }
            }
            else
            {
                double prevX = 0.0, prevY = 0.0;
                for (int k = 0; k <= SplineSegments; k++)
                {
                    double tk = t0 + (t1 - t0) * (k / (double)SplineSegments);
                    if (swEdge.Evaluate(tk) is double[] pk)
                    {
                        WorldToView2D(pnl, pk, isBackView, offX, offY, out double kx, out double ky);
                        if (k > 0) AddDxfLine(lyr, prevX, prevY, kx, ky);
                        prevX = kx;
                        prevY = ky;
                    }
                }
            }
        }

        #endregion

        #region Coordinate Transforms & DXF Writer

        private static void WorldToPanelLocal(PanelRec pnl, double[] pt3D, out double outX, out double outY, out double outZ)
        {
            double dx = pt3D[0] - pnl.Origin[0];
            double dy = pt3D[1] - pnl.Origin[1];
            double dz = pt3D[2] - pnl.Origin[2];

            outX = (dx * pnl.UAxis[0] + dy * pnl.UAxis[1] + dz * pnl.UAxis[2]) * MToMm;
            outY = (dx * pnl.VAxis[0] + dy * pnl.VAxis[1] + dz * pnl.VAxis[2]) * MToMm;
            outZ = (dx * pnl.NFront[0] + dy * pnl.NFront[1] + dz * pnl.NFront[2]) * MToMm;
        }

        private static void MapToView2D(PanelRec pnl, double lx, double ly, bool isBackView, double offX, double offY, out double outX, out double outY)
        {
            outX = isBackView ? offX + (pnl.LengthMm - lx) : offX + lx;
            outY = offY + ly;
        }

        private static void WorldToView2D(PanelRec pnl, double[] pt3D, bool isBackView, double offX, double offY, out double outX, out double outY)
        {
            WorldToPanelLocal(pnl, pt3D, out double lx, out double ly, out _);
            MapToView2D(pnl, lx, ly, isBackView, offX, offY, out outX, out outY);
        }

        private void InitDxfBuffers()
        {
            _entities.Clear();
            _layers.Clear();

            EnsureLayer(LyrCutOuter, 7, "CONTINUOUS");
            EnsureLayer(LyrCutInner, 5, "CONTINUOUS");
            EnsureLayer(LyrHiddenFace, 8, "DASHED");
            EnsureLayer(LyrHiddenEdge, 1, "DASHED");
            EnsureLayer(LyrEdgeCenter, 6, "CENTER");
            EnsureLayer(LyrText, 2, "CONTINUOUS");
        }

        private void EnsureLayer(string name, int aciColor, string lineType)
        {
            foreach (var l in _layers)
            {
                if (l.Name == name) return;
            }
            _layers.Add(new DxfLayer { Name = name, Color = aciColor, LineType = lineType });
        }

        private void AddDxfLine(string lyr, double x1, double y1, double x2, double y2) =>
            _entities.Add($"0\r\nLINE\r\n8\r\n{lyr}\r\n10\r\n{FmtNum(x1)}\r\n20\r\n{FmtNum(y1)}\r\n30\r\n0.0\r\n11\r\n{FmtNum(x2)}\r\n21\r\n{FmtNum(y2)}\r\n31\r\n0.0");

        private void AddDxfCircle(string lyr, double cx, double cy, double r) =>
            _entities.Add($"0\r\nCIRCLE\r\n8\r\n{lyr}\r\n10\r\n{FmtNum(cx)}\r\n20\r\n{FmtNum(cy)}\r\n30\r\n0.0\r\n40\r\n{FmtNum(r)}");

        private void AddDxfArc(string lyr, double cx, double cy, double r, double aStart, double aEnd) =>
            _entities.Add($"0\r\nARC\r\n8\r\n{lyr}\r\n10\r\n{FmtNum(cx)}\r\n20\r\n{FmtNum(cy)}\r\n30\r\n0.0\r\n40\r\n{FmtNum(r)}\r\n50\r\n{FmtNum(aStart)}\r\n51\r\n{FmtNum(aEnd)}");

        private void AddDxfText(string lyr, double x, double y, double h, string txt) =>
            _entities.Add($"0\r\nTEXT\r\n8\r\n{lyr}\r\n10\r\n{FmtNum(x)}\r\n20\r\n{FmtNum(y)}\r\n30\r\n0.0\r\n40\r\n{FmtNum(h)}\r\n1\r\n{SanitizeAscii(txt)}");

        private void WriteDxfFile(string filePath)
        {
            using var sw = new StreamWriter(filePath, false, Encoding.ASCII);
            sw.WriteLine("0\r\nSECTION\r\n2\r\nHEADER");
            sw.WriteLine("9\r\n$ACADVER\r\n1\r\nAC1009");
            sw.WriteLine("9\r\n$INSUNITS\r\n70\r\n4");
            sw.WriteLine("9\r\n$MEASUREMENT\r\n70\r\n1");
            sw.WriteLine("9\r\n$LTSCALE\r\n40\r\n1.0");
            sw.WriteLine("0\r\nENDSEC");

            sw.WriteLine("0\r\nSECTION\r\n2\r\nTABLES");
            sw.WriteLine("0\r\nTABLE\r\n2\r\nLTYPE\r\n70\r\n3");
            sw.WriteLine("0\r\nLTYPE\r\n2\r\nCONTINUOUS\r\n70\r\n0\r\n3\r\nSolid line\r\n72\r\n65\r\n73\r\n0\r\n40\r\n0.0");
            sw.WriteLine("0\r\nLTYPE\r\n2\r\nDASHED\r\n70\r\n0\r\n3\r\nDashed __ __ __\r\n72\r\n65\r\n73\r\n2\r\n40\r\n7.5\r\n49\r\n5.0\r\n49\r\n-2.5");
            sw.WriteLine("0\r\nLTYPE\r\n2\r\nCENTER\r\n70\r\n0\r\n3\r\nCenter ____ _ ____\r\n72\r\n65\r\n73\r\n4\r\n40\r\n13.5\r\n49\r\n8.0\r\n49\r\n-2.0\r\n49\r\n1.5\r\n49\r\n-2.0");
            sw.WriteLine("0\r\nENDTAB");

            sw.WriteLine($"0\r\nTABLE\r\n2\r\nLAYER\r\n70\r\n{_layers.Count}");
            foreach (var l in _layers)
            {
                sw.WriteLine($"0\r\nLAYER\r\n2\r\n{l.Name}\r\n70\r\n0\r\n62\r\n{l.Color}\r\n6\r\n{l.LineType}");
            }
            sw.WriteLine("0\r\nENDTAB\r\n0\r\nENDSEC");

            sw.WriteLine("0\r\nSECTION\r\n2\r\nENTITIES");
            foreach (var ent in _entities)
            {
                sw.WriteLine(ent);
            }
            sw.WriteLine("0\r\nENDSEC\r\n0\r\nEOF");
        }

        #endregion

        #region Face Plane & Math Helpers

        private static bool GetFacePlane(IFace2 swFace, out double[] outNormal, out double[] outPoint)
        {
            outNormal = new double[3];
            outPoint = new double[3];

            var swSurf = swFace.IGetSurface();
            if (swSurf == null) return false;

            if (swSurf.IsPlane())
            {
                if (swFace.Normal is double[] vN && swSurf.PlaneParams is double[] pParams)
                {
                    outNormal[0] = vN[0]; outNormal[1] = vN[1]; outNormal[2] = vN[2];
                    VecNormalize(outNormal);
                    outPoint[0] = pParams[3]; outPoint[1] = pParams[4]; outPoint[2] = pParams[5];
                    return true;
                }
                return false;
            }

            if (swSurf.IsCylinder() || swSurf.IsCone() || swSurf.IsSphere() || swSurf.IsTorus())
                return false;

            var verts = GetOuterLoopVertices(swFace);
            if (verts.Count < 3) return false;

            if (verts[0].GetPoint() is not double[] vPt0) return false;
            outPoint[0] = vPt0[0]; outPoint[1] = vPt0[1]; outPoint[2] = vPt0[2];

            if (swSurf.EvaluateAtPoint(outPoint[0], outPoint[1], outPoint[2]) is not double[] vEval || vEval.Length < 3)
                return false;

            outNormal[0] = vEval[0]; outNormal[1] = vEval[1]; outNormal[2] = vEval[2];
            VecNormalize(outNormal);

            if (swFace.FaceInSurfaceSense())
            {
                outNormal[0] = -outNormal[0];
                outNormal[1] = -outNormal[1];
                outNormal[2] = -outNormal[2];
            }

            for (int i = 1; i < verts.Count; i++)
            {
                if (verts[i].GetPoint() is not double[] vPt) continue;
                double d = Math.Abs((vPt[0] - outPoint[0]) * outNormal[0] +
                                    (vPt[1] - outPoint[1]) * outNormal[1] +
                                    (vPt[2] - outPoint[2]) * outNormal[2]);
                if (d > 0.00005) return false;
            }

            return true;
        }

        private static List<IVertex> GetOuterLoopVertices(IFace2 swFace)
        {
            var result = new List<IVertex>();
            var swLoop = swFace.IGetFirstLoop();
            while (swLoop != null)
            {
                if (swLoop.IsOuter() && swLoop.GetVertices() is object[] vVerts)
                {
                    foreach (var obj in vVerts)
                    {
                        if (obj is IVertex v) result.Add(v);
                    }
                    if (result.Count > 0) return result;
                }
                swLoop = swLoop.IGetNext();
            }
            return result;
        }

        private static bool GetFaceSpanAlongAxis(IFace2 swFace, double[] origin, double[] axis, out double outMin, out double outMax)
        {
            outMin = 0.0;
            outMax = 0.0;
            bool foundAny = false;

            var swLoop = swFace.IGetFirstLoop();
            while (swLoop != null)
            {
                if (swLoop.IsOuter() && swLoop.GetVertices() is object[] vVerts)
                {
                    foreach (var obj in vVerts)
                    {
                        if (obj is IVertex vert && vert.GetPoint() is double[] vPt)
                        {
                            double[] rel = { vPt[0] - origin[0], vPt[1] - origin[1], vPt[2] - origin[2] };
                            double proj = VecDot(rel, axis);
                            if (!foundAny)
                            {
                                outMin = proj; outMax = proj; foundAny = true;
                            }
                            else
                            {
                                if (proj < outMin) outMin = proj;
                                if (proj > outMax) outMax = proj;
                            }
                        }
                    }
                }
                swLoop = swLoop.IGetNext();
            }

            return foundAny;
        }

        private static void BuildFallbackPerpVector(double[] n, double[] outU)
        {
            double[] refV = Math.Abs(n[0]) < 0.9 ? new[] { 1.0, 0.0, 0.0 } : new[] { 0.0, 1.0, 0.0 };
            VecCross(n, refV, outU);
            VecNormalize(outU);
        }

        private static double VecDot(double[] a, double[] b) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2];

        private static void VecCross(double[] a, double[] b, double[] outV)
        {
            outV[0] = a[1] * b[2] - a[2] * b[1];
            outV[1] = a[2] * b[0] - a[0] * b[2];
            outV[2] = a[0] * b[1] - a[1] * b[0];
        }

        private static void VecNormalize(double[] v)
        {
            double mag = Math.Sqrt(v[0] * v[0] + v[1] * v[1] + v[2] * v[2]);
            if (mag > 1e-10)
            {
                v[0] /= mag;
                v[1] /= mag;
                v[2] /= mag;
            }
        }

        private static double Atan2Deg(double y, double x)
        {
            double ang = Math.Atan2(y, x) * (180.0 / Math.PI);
            while (ang < 0.0) ang += 360.0;
            while (ang >= 360.0) ang -= 360.0;
            return ang;
        }

        private static bool IsAngleBetweenCcw(double aMid, double aStart, double aEnd)
        {
            double spanTotal = aEnd - aStart;
            if (spanTotal < 0.0) spanTotal += 360.0;
            double spanMid = aMid - aStart;
            if (spanMid < 0.0) spanMid += 360.0;
            return spanMid <= spanTotal + 0.01;
        }

        private static string FmtNum(double v)
        {
            if (Math.Abs(v) < 0.00005) v = 0.0;
            return v.ToString("0.0000", CultureInfo.InvariantCulture);
        }

        private static string FmtClean(double v)
        {
            double r = Math.Floor(v * 10.0 + 0.5) / 10.0;
            string s = r.ToString("0.0", CultureInfo.InvariantCulture);
            return s.EndsWith(".0", StringComparison.Ordinal) ? s.Substring(0, s.Length - 2) : s;
        }

        private static string SanitizeAscii(string txt)
        {
            return txt
                .Replace('\u0130', 'I').Replace('\u0131', 'i')
                .Replace('\u015E', 'S').Replace('\u015F', 's')
                .Replace('\u011E', 'G').Replace('\u011F', 'g')
                .Replace('\u00DC', 'U').Replace('\u00FC', 'u')
                .Replace('\u00D6', 'O').Replace('\u00F6', 'o')
                .Replace('\u00C7', 'C').Replace('\u00E7', 'c');
        }

        #endregion
    }
}
