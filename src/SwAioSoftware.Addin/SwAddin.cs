using System;
using System.Runtime.InteropServices;
using System.Windows.Forms.Integration;
using Microsoft.Win32;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SolidWorks.Interop.swpublished;
using SwAioSoftware.Addin.Commands;
using SwAioSoftware.Addin.UI;

namespace SwAioSoftware.Addin
{
    [Guid("B9E2C4D6-1A3F-4E8B-8C7D-9F0E1D2C3B4A")]
    [ComVisible(true)]
    [DisplayName("SW-AIO-SOFTWARE")]
    public class SwAddin : ISwAddin
    {
        private ISldWorks? _swApp;
        private int _addinCookie;
        private ICommandManager? _cmdMgr;
        private ITaskpaneView? _taskpaneView;
        private ElementHost? _elementHost;
        private TaskPaneControl? _taskPaneControl;

        public bool ConnectToSW(object ThisSW, int Cookie)
        {
            _swApp = (ISldWorks)ThisSW;
            _addinCookie = Cookie;

            _swApp.SetAddinCallbackInfo2(0, this, _addinCookie);

            _cmdMgr = _swApp.GetCommandManager(_addinCookie);
            AddCommandManager();
            AddTaskPane();

            return true;
        }

        public bool DisconnectFromSW()
        {
            RemoveTaskPane();
            RemoveCommandManager();

            _cmdMgr = null;
            _swApp = null;

            GC.Collect();
            GC.WaitForPendingFinalizers();
            return true;
        }

        #region CommandManager

        private void AddCommandManager()
        {
            if (_cmdMgr == null) return;

            int errors = 0;
            var cmdGroup = _cmdMgr.CreateCommandGroup2(
                CommandIds.MainCmdGroupId,
                "SW-AIO",
                "SW-AIO-SOFTWARE Araçları",
                "Tasarım, Üretim, Antet ve RenderAISW araçları",
                -1,
                false,
                ref errors);

            if (cmdGroup == null) return;

            int cmdIndex0 = cmdGroup.AddCommandItem2(
                "DXF Sistemi", -1, "Çok gövdeli parçalardan 1:1 katmanlı DXF çıkar",
                "DXF Sistemi", 0, nameof(OnDxfExport), nameof(OnEnableAlways),
                CommandIds.DxfExport, (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);

            int cmdIndex1 = cmdGroup.AddCommandItem2(
                "Minifix Sistem", -1, "Önce kamlı yüzey, sonra dübelli yüzey seçerek minifix uygula",
                "Minifix Sistem", 1, nameof(OnMinifix), nameof(OnEnableAlways),
                CommandIds.Minifix, (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);

            int cmdIndex2 = cmdGroup.AddCommandItem2(
                "Raf Hareketli", -1, "Önce dikme yüzeyi, sonra raf alt yüzeyi seçerek raf pimi aç",
                "Raf Hareketli", 2, nameof(OnShelfPin), nameof(OnEnableAlways),
                CommandIds.ShelfPin, (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);

            int cmdIndex3 = cmdGroup.AddCommandItem2(
                "Patlatma", -1, "Montaj için otomatik patlatma görünümü oluştur",
                "Patlatma", 3, nameof(OnExplode), nameof(OnEnableAlways),
                CommandIds.Explode, (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);

            int cmdIndex4 = cmdGroup.AddCommandItem2(
                "BOM ve Balon", -1, "Teknik resimde patlama görünümüne BOM ve balon ekle",
                "BOM ve Balon", 4, nameof(OnBomBalloon), nameof(OnEnableAlways),
                CommandIds.BomBalloon, (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);

            int cmdIndex5 = cmdGroup.AddCommandItem2(
                "Antet Sihirbazı", -1, "Antet oluşturma ve özel özellik sihirbazını aç",
                "Antet Sihirbazı", 5, nameof(OnTitleBlockWizard), nameof(OnEnableAlways),
                CommandIds.TitleBlockWizard, (int)swCommandItemType_e.swMenuItem | (int)swCommandItemType_e.swToolbarItem);

            cmdGroup.HasToolbar = true;
            cmdGroup.HasMenu = true;
            cmdGroup.Activate();

            int[] docTypes =
            {
                (int)swDocumentTypes_e.swDocPART,
                (int)swDocumentTypes_e.swDocASSEMBLY,
                (int)swDocumentTypes_e.swDocDRAWING
            };

            foreach (int docType in docTypes)
            {
                var cmdTab = _cmdMgr.GetCommandTab(docType, "SW-AIO");
                if (cmdTab == null)
                {
                    cmdTab = _cmdMgr.AddCommandTab(docType, "SW-AIO");
                    var cmdBox = cmdTab?.AddCommandTabBox();
                    if (cmdBox != null)
                    {
                        int[] cmdIDs =
                        {
                            cmdGroup.CommandID[cmdIndex0],
                            cmdGroup.CommandID[cmdIndex1],
                            cmdGroup.CommandID[cmdIndex2],
                            cmdGroup.CommandID[cmdIndex3],
                            cmdGroup.CommandID[cmdIndex4],
                            cmdGroup.CommandID[cmdIndex5]
                        };
                        int[] textTypes =
                        {
                            (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                            (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                            (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                            (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                            (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                            (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow
                        };
                        cmdBox.AddCommands(cmdIDs, textTypes);
                    }
                }
            }
        }

        private void RemoveCommandManager()
        {
            _cmdMgr?.RemoveCommandGroup(CommandIds.MainCmdGroupId);
        }

        #endregion

        #region TaskPane

        private void AddTaskPane()
        {
            if (_swApp == null) return;

            _taskpaneView = _swApp.CreateTaskpaneView2("", "SW-AIO-SOFTWARE");
            if (_taskpaneView == null) return;

            _taskPaneControl = new TaskPaneControl(_swApp);
            _elementHost = new ElementHost
            {
                Dock = System.Windows.Forms.DockStyle.Fill,
                Child = _taskPaneControl
            };

            _taskpaneView.DisplayWindowFromHandle(_elementHost.Handle.ToInt64());
        }

        private void RemoveTaskPane()
        {
            _elementHost?.Dispose();
            _elementHost = null;
            _taskPaneControl = null;

            _taskpaneView?.DeleteView();
            _taskpaneView = null;
        }

        #endregion

        #region Command Callbacks

        public int OnEnableAlways() => 1;

        public void OnDxfExport()
        {
            if (_swApp != null) DxfExportCommand.Execute(_swApp);
        }

        public void OnMinifix()
        {
            if (_swApp != null) MinifixCommand.Execute(_swApp);
        }

        public void OnShelfPin()
        {
            if (_swApp != null) ShelfPinCommand.Execute(_swApp);
        }

        public void OnExplode()
        {
            if (_swApp != null) ExplodeCommand.Execute(_swApp);
        }

        public void OnBomBalloon()
        {
            if (_swApp != null) BomBalloonCommand.Execute(_swApp);
        }

        public void OnTitleBlockWizard()
        {
            if (_swApp != null) TitleBlockWizardCommand.Execute(_swApp);
        }

        #endregion

        #region COM Registration (SW 2023-2026)

        [ComRegisterFunction]
        public static void RegisterFunction(Type t)
        {
            try
            {
                string keyPath = $@"SOFTWARE\SolidWorks\Addins\{{{t.GUID}}}";
                using var rk = Registry.LocalMachine.CreateSubKey(keyPath);
                rk?.SetValue(null, 1); // Load at startup
                rk?.SetValue("Description", "SW-AIO-SOFTWARE: Tasarım, Üretim, Antet ve RenderAISW Eklentisi");
                rk?.SetValue("Title", "SW-AIO-SOFTWARE");
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"COM Register error: {ex.Message}");
            }
        }

        [ComUnregisterFunction]
        public static void UnregisterFunction(Type t)
        {
            try
            {
                string keyPath = $@"SOFTWARE\SolidWorks\Addins\{{{t.GUID}}}";
                Registry.LocalMachine.DeleteSubKeyTree(keyPath, false);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"COM Unregister error: {ex.Message}");
            }
        }

        #endregion
    }

    [AttributeUsage(AttributeTargets.Class)]
    internal sealed class DisplayNameAttribute : System.Attribute
    {
        public string Name { get; }
        public DisplayNameAttribute(string name) => Name = name;
    }
}
