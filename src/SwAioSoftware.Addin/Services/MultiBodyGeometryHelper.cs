using System;
using System.Collections.Generic;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Services
{
    internal static class MultiBodyGeometryHelper
    {
        public const double MmToM = 0.001;
        public const double MToMm = 1000.0;
        private const int FeatureScopeBodyMark = 8;

        public static bool GetFacePlane(IFace2 swFace, out double[] outNormal, out double[] outPoint)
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

        public static List<IVertex> GetOuterLoopVertices(IFace2 swFace)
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

        public static bool GetFaceSpanAlongAxis(IFace2 swFace, double[] origin, double[] axis, out double outMin, out double outMax)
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

        public static bool CreateScopedHoleCut(
            ISldWorks swApp,
            IModelDoc2 swModel,
            IPartDoc swPart,
            IFace2 targetFace,
            IBody2 targetBody,
            List<double[]> points3D,
            double radiusM,
            double depthM,
            string featName,
            out string errMsg)
        {
            errMsg = string.Empty;

            var swSketchMgr = swModel.SketchManager;
            var swFeatMgr = swModel.FeatureManager;
            var swSelMgr = swModel.ISelectionManager;
            var swMathUtil = (IMathUtility)swApp.GetMathUtility();

            swModel.ClearSelection2(true);
            ISketch? swSketch = null;

            if (targetFace.IGetSurface().IsPlane())
            {
                var swFaceEnt = (IEntity)targetFace;
                if (swFaceEnt.Select4(false, null))
                {
                    swSketchMgr.InsertSketch(true);
                    swSketch = swSketchMgr.ActiveSketch;
                }
            }

            if (swSketch == null)
            {
                var swRefPlane = CreateRefPlaneFromFace(swModel, swFeatMgr, targetFace);
                if (swRefPlane == null)
                {
                    errMsg = $"'{featName}' için eskiz başlatılamadı veya referans düzlemi oluşturulamadı.";
                    return false;
                }

                swModel.ClearSelection2(true);
                swRefPlane.Select2(false, 0);
                swModel.BlankRefGeom();
                swRefPlane.Select2(false, 0);
                swSketchMgr.InsertSketch(true);
                swSketch = swSketchMgr.ActiveSketch;
            }

            if (swSketch == null)
            {
                errMsg = $"'{featName}' için eskiz başlatılamadı.";
                return false;
            }

            var swXform = swSketch.ModelToSketchTransform;
            bool prevAddToDB = swSketchMgr.AddToDB;
            bool prevDisplay = swSketchMgr.DisplayWhenAdded;
            swSketchMgr.AddToDB = true;
            swSketchMgr.DisplayWhenAdded = false;

            foreach (var vPt in points3D)
            {
                var swMathPt = (IMathPoint)swMathUtil.CreatePoint(vPt);
                swMathPt = (IMathPoint)swMathPt.MultiplyTransform(swXform);
                if (swMathPt.ArrayData is double[] skPt && skPt.Length >= 2)
                {
                    swSketchMgr.CreateCircleByRadius(skPt[0], skPt[1], 0.0, radiusM);
                }
            }

            swSketchMgr.DisplayWhenAdded = prevDisplay;
            swSketchMgr.AddToDB = prevAddToDB;
            swSketchMgr.InsertSketch(true);

            var swSketchFeat = swModel.IFeatureByPositionReverse(0);
            if (swSketchFeat == null)
            {
                errMsg = $"'{featName}' için oluşturulan eskiz bulunamadı.";
                return false;
            }

            var swCutFeat = ExecuteBodyScopedCut(swModel, swFeatMgr, swSelMgr, swSketchFeat, targetBody, depthM, false)
                         ?? ExecuteBodyScopedCut(swModel, swFeatMgr, swSelMgr, swSketchFeat, targetBody, depthM, true);

            if (swCutFeat == null)
            {
                errMsg = $"'{targetBody.Name}' gövdesi üzerinde '{featName}' kesme işlemi başarısız oldu.";
                return false;
            }

            swCutFeat.Name = featName;
            return true;
        }

        private static IFeature? ExecuteBodyScopedCut(
            IModelDoc2 swModel,
            IFeatureManager swFeatMgr,
            ISelectionMgr swSelMgr,
            IFeature swSketchFeat,
            IBody2 targetBody,
            double depthM,
            bool flipDir)
        {
            swModel.ClearSelection2(true);
            swSketchFeat.Select2(false, 0);

            var swSelData = swSelMgr.CreateSelectData();
            swSelData.Mark = FeatureScopeBodyMark;
            targetBody.Select2(true, swSelData);

            return swFeatMgr.FeatureCut3(
                true, false, flipDir,
                (int)swEndConditions_e.swEndCondBlind, (int)swEndConditions_e.swEndCondBlind,
                depthM, 0.0,
                false, false, false, false, 0.0, 0.0,
                false, false, false, false, false,
                true, false,
                false, false, false,
                (int)swStartConditions_e.swStartSketchPlane, 0.0, false);
        }

        private static IFeature? CreateRefPlaneFromFace(IModelDoc2 swModel, IFeatureManager swFeatMgr, IFace2 swFace)
        {
            var verts = GetOuterLoopVertices(swFace);
            if (verts.Count < 3) return null;
            if (verts[0].GetPoint() is not double[] p0) return null;

            int idx1 = -1, idx2 = -1;
            for (int i = 1; i < verts.Count - 1 && idx1 < 0; i++)
            {
                if (verts[i].GetPoint() is not double[] p1) continue;
                double[] v1 = { p1[0] - p0[0], p1[1] - p0[1], p1[2] - p0[2] };

                for (int j = i + 1; j < verts.Count; j++)
                {
                    if (verts[j].GetPoint() is not double[] p2) continue;
                    double[] v2 = { p2[0] - p0[0], p2[1] - p0[1], p2[2] - p0[2] };
                    var cr = new double[3];
                    VecCross(v1, v2, cr);
                    double area2 = Math.Sqrt(cr[0] * cr[0] + cr[1] * cr[1] + cr[2] * cr[2]);
                    if (area2 > 1e-6)
                    {
                        idx1 = i;
                        idx2 = j;
                        break;
                    }
                }
            }

            if (idx1 < 0 || idx2 < 0) return null;

            swModel.ClearSelection2(true);
            var e0 = (IEntity)verts[0];
            var e1 = (IEntity)verts[idx1];
            var e2 = (IEntity)verts[idx2];

            if (!e0.Select4(false, null)) return null;
            if (!e1.Select4(true, null)) return null;
            if (!e2.Select4(true, null)) return null;

            return swFeatMgr.InsertRefPlane(4, 0.0, 4, 0.0, 4, 0.0) as IFeature;
        }

        public static double[] ComputePoint3D(double[] origin, double[] v1, double s1, double[] v2, double s2, double[] v3, double s3) =>
            new[]
            {
                origin[0] + s1 * v1[0] + s2 * v2[0] + s3 * v3[0],
                origin[1] + s1 * v1[1] + s2 * v2[1] + s3 * v3[1],
                origin[2] + s1 * v1[2] + s2 * v2[2] + s3 * v3[2]
            };

        public static double VecDot(double[] a, double[] b) => a[0] * b[0] + a[1] * b[1] + a[2] * b[2];

        public static void VecCross(double[] a, double[] b, double[] outV)
        {
            outV[0] = a[1] * b[2] - a[2] * b[1];
            outV[1] = a[2] * b[0] - a[0] * b[2];
            outV[2] = a[0] * b[1] - a[1] * b[0];
        }

        public static void VecNormalize(double[] v)
        {
            double mag = Math.Sqrt(v[0] * v[0] + v[1] * v[1] + v[2] * v[2]);
            if (mag > 1e-10)
            {
                v[0] /= mag;
                v[1] /= mag;
                v[2] /= mag;
            }
        }
    }
}
