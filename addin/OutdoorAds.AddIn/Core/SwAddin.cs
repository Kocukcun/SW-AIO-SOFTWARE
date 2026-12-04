using System;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swpublished;
using SolidWorks.Interop.swconst;

namespace OutdoorAds.AddIn.Core
{
    [Guid("5B0C7E2A-3D41-4C8E-9A57-1F6B2D8E4A10")]
    [ComVisible(true)]
    public class SwAddin : ISwAddin
    {
        private const string AddinTitle = "Outdoor Ads";
        private const string AddinDescription = "BOM, costing and quotation for outdoor advertising.";

        private ISldWorks _sw;
        private int _cookie;
        private ICommandManager _cmdMgr;

        public bool ConnectToSW(object thisSw, int cookie)
        {
            _sw = (ISldWorks)thisSw;
            _cookie = cookie;
            _sw.SetAddinCallbackInfo2(0, this, _cookie);
            _cmdMgr = _sw.GetCommandManager(_cookie);
            BuildCommands();
            return true;
        }

        public bool DisconnectFromSW()
        {
            _cmdMgr?.RemoveCommandGroup2(1, true);
            _cmdMgr = null;
            _sw = null;
            GC.Collect();
            GC.WaitForPendingFinalizers();
            return true;
        }

        private void BuildCommands()
        {
            int err = 0;
            ICommandGroup grp = _cmdMgr.CreateCommandGroup2(1, AddinTitle, AddinDescription, "", -1, true, ref err);
            int idx = grp.AddCommandItem2("BOM & Quote", -1, "BOM & Quote", "BOM & Quote",
                0, "OnGenerateBom", "", 1,
                (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);
            grp.AddCommandItem2("Catalog", -1, "Catalog", "Catalog", 0, "OnCatalog", "", 3,
                (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);
            grp.AddCommandItem2("License", -1, "License", "License", 0, "OnLicense", "", 2,
                (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);
            grp.HasToolbar = true;
            grp.HasMenu = true;
            grp.Activate();
        }

        public void OnCatalog()
        {
            using (var dlg = new OutdoorAds.AddIn.UI.CatalogEditorForm(OutdoorAds.AddIn.Costing.CatalogStore.Load()))
                dlg.ShowDialog();
        }

        public void OnLicense()
        {
            new OutdoorAds.AddIn.Licensing.LicenseForm().ShowDialog();
        }

        public void OnGenerateBom()
        {
            try
            {
                var lic = OutdoorAds.AddIn.Licensing.LicenseManager.Check();
                if (!lic.IsUsable)
                {
                    new OutdoorAds.AddIn.Licensing.LicenseForm().ShowDialog();
                    lic = OutdoorAds.AddIn.Licensing.LicenseManager.Check();
                    if (!lic.IsUsable) return;
                }
                var bom = new OutdoorAds.AddIn.Bom.BomExtractor(_sw).Extract();
                var doc = (ModelDoc2)_sw.ActiveDoc;
                string path = doc.GetPathName();
                string dir = string.IsNullOrEmpty(path)
                    ? System.Environment.GetFolderPath(System.Environment.SpecialFolder.Desktop)
                    : System.IO.Path.GetDirectoryName(path);
                var cat = OutdoorAds.AddIn.Costing.CatalogStore.Load();
                new OutdoorAds.AddIn.UI.QuoteForm(cat, bom, dir).ShowDialog();
            }
            catch (Exception ex)
            {
                _sw.SendMsgToUser("Outdoor Ads error: " + ex.Message);
            }
        }

        [ComRegisterFunction]
        public static void RegisterFunction(Type t)
        {
            string key = "SOFTWARE\\SolidWorks\\Addins\\{" + t.GUID.ToString() + "}";
            using (var k = Registry.LocalMachine.CreateSubKey(key))
            {
                k.SetValue(null, 1);
                k.SetValue("Title", AddinTitle);
                k.SetValue("Description", AddinDescription);
            }
        }

        [ComUnregisterFunction]
        public static void UnregisterFunction(Type t)
        {
            Registry.LocalMachine.DeleteSubKey("SOFTWARE\\SolidWorks\\Addins\\{" + t.GUID.ToString() + "}", false);
        }
    }
}
