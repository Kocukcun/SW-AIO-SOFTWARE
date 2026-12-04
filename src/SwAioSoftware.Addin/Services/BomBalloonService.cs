using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwAioSoftware.Addin.Services
{
    public sealed class BomBalloonService
    {
        public void Execute(ISldWorks swApp)
        {
            var doc = swApp.IActiveDoc2;
            if (doc == null || doc.GetType() != (int)swDocumentTypes_e.swDocDRAWING)
            {
                swApp.SendMsgToUser2(
                    "BOM ve Balon Sistem için lütfen bir Teknik Resim (.SLDDRW) belgesi açın ve patlama görünümünü seçin.",
                    (int)swMessageBoxIcon_e.swMbWarning,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var drawDoc = (IDrawingDoc)doc;
            var selMgr = doc.ISelectionManager;

            IView? targetView = null;
            if (selMgr.GetSelectedObjectCount2(-1) >= 1 &&
                selMgr.GetSelectedObjectType3(1, -1) == (int)swSelectType_e.swSelDRAWINGVIEWS)
            {
                targetView = selMgr.GetSelectedObject6(1, -1) as IView;
            }

            if (targetView == null)
            {
                swApp.SendMsgToUser2(
                    "Lütfen önce teknik resim üzerindeki patlama görünümüne tıklayın (seçin) ve komutu tekrar çalıştırın.",
                    (int)swMessageBoxIcon_e.swMbInformation,
                    (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            var refDoc = targetView.ReferencedDocument;
            if (refDoc == null)
            {
                swApp.SendMsgToUser2("Seçilen görünüme bağlı bir model belgesi bulunamadı.", (int)swMessageBoxIcon_e.swMbWarning, (int)swMessageBoxBtn_e.swMbOk);
                return;
            }

            bool tableAdded = false;
            var sheet = drawDoc.IGetCurrentSheet();
            double sheetW = 0.42;
            double sheetH = 0.297;
            if (sheet != null && sheet.GetProperties2() is double[] props && props.Length >= 7)
            {
                sheetW = props[5];
                sheetH = props[6];
            }

            double tableX = sheetW - 0.015;
            double tableY = sheetH - 0.015;

            if (refDoc.GetType() == (int)swDocumentTypes_e.swDocPART)
            {
                // Çok Gövdeli Parça (Multibody Part) -> Kesim Listesi (Weldment Cut List) tablosu
                var cutListTable = targetView.InsertWeldmentTable(
                    true,
                    tableX,
                    tableY,
                    (int)swBOMConfigurationAnchorType_e.swBOMConfigurationAnchor_TopRight,
                    targetView.ReferencedConfiguration,
                    string.Empty);
                tableAdded = cutListTable != null;
            }
            else if (refDoc.GetType() == (int)swDocumentTypes_e.swDocASSEMBLY)
            {
                var bomTable = targetView.InsertBomTable4(
                    true,
                    tableX,
                    tableY,
                    (int)swBOMConfigurationAnchorType_e.swBOMConfigurationAnchor_TopRight,
                    (int)swBomType_e.swBomType_PartsOnly,
                    targetView.ReferencedConfiguration,
                    string.Empty,
                    false,
                    (int)swNumberingType_e.swNumberingType_Detailed,
                    false);
                tableAdded = bomTable != null;
            }

            // Seçili görünüme otomatik balon ekle
            doc.ClearSelection2(true);
            doc.Extension.SelectByID2(targetView.Name, "DRAWINGVIEW", 0, 0, 0, false, 0, null, 0);

            var balloonOpts = drawDoc.CreateAutoBalloonOptions();
            if (balloonOpts != null)
            {
                balloonOpts.Layout = (int)swBalloonLayoutType_e.swDetailingBalloonLayout_Square;
                balloonOpts.Style = (int)swBalloonStyle_e.swBS_Circular;
                balloonOpts.Size = (int)swBalloonFit_e.swBF_2Chars;
                balloonOpts.UpperTextContent = (int)swBalloonTextContent_e.swBalloonTextItemNumber;
                balloonOpts.IgnoreMultiple = true;
                balloonOpts.InsertMagneticLine = true;
                drawDoc.AutoBalloon5(balloonOpts);
            }

            doc.ClearSelection2(true);
            doc.EditRebuild3();

            string tableMsg = tableAdded ? "BOM / Kesim Listesi tablosu eklendi" : "Tablo zaten mevcut veya eklenemedi";
            swApp.SendMsgToUser2(
                $"BOM ve Balon işlemi tamamlandı ({tableMsg}, otomatik balonlar yerleştirildi).",
                (int)swMessageBoxIcon_e.swMbInformation,
                (int)swMessageBoxBtn_e.swMbOk);
        }
    }
}
