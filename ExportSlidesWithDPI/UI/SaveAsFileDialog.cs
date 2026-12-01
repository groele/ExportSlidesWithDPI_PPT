using System;
using System.IO;
using System.Runtime.InteropServices;

namespace ExportSlidesWithDPIDoing.UI
{
    /// <summary>
    /// Save dialog that forces the shared export folder and shows only the file name.
    /// WinForms SaveFileDialog puts a full path into the name box, and its initial
    /// directory does not override the host process last-visited folder.
    /// </summary>
    internal static class SaveAsFileDialog
    {
        private const uint FosOverwritePrompt = 0x00000002;
        private const uint FosStrictFileTypes = 0x00000004;
        private const uint FosNoChangeDir = 0x00000008;
        private const uint FosForceFileSystem = 0x00000040;
        private const uint FosPathMustExist = 0x00000800;
        private const uint SigdnFileSystemPath = 0x80058000;
        private const int HResultCancelled = unchecked((int)0x800704C7);

        private static readonly Guid ShellItemGuid = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");
        private static readonly Guid ClientGuid = new Guid("7E4B9C21-6A15-4E8D-9F33-0C5D8A2B61F4");

        public static bool TryShow(IntPtr owner, string folder, string fileName, string extension, out string selectedFullPath)
        {
            selectedFullPath = null;
            IFileDialog dialog = null;
            IShellItem folderItem = null;
            IShellItem resultItem = null;
            try
            {
                dialog = (IFileDialog)new FileSaveDialogCom();
                dialog.SetOptions(FosOverwritePrompt | FosStrictFileTypes | FosNoChangeDir | FosForceFileSystem | FosPathMustExist);

                ComDlgFilterSpec[] filters = CreateFilters();
                dialog.SetFileTypes((uint)filters.Length, filters);
                uint index = FilterIndex(extension);
                dialog.SetFileTypeIndex(index);
                string defaultExtension = ExtensionForIndex(index);
                if (!string.IsNullOrEmpty(defaultExtension))
                    dialog.SetDefaultExtension(defaultExtension);

                dialog.SetTitle("另存为");
                Guid clientId = ClientGuid;
                dialog.SetClientGuid(ref clientId);

                Guid itemId = ShellItemGuid;
                int hr = NativeMethods.SHCreateItemFromParsingName(NormalizeFolder(folder), IntPtr.Zero, ref itemId, out folderItem);
                if (hr != 0)
                    Marshal.ThrowExceptionForHR(hr);

                string nameOnly = Path.GetFileName(string.IsNullOrWhiteSpace(fileName) ? "Fig." + defaultExtension : fileName);
                dialog.SetFolder(folderItem);
                dialog.SetFileName(nameOnly);

                int show = dialog.Show(owner);
                if (show == HResultCancelled)
                    return false;
                if (show != 0)
                    Marshal.ThrowExceptionForHR(show);

                dialog.GetResult(out resultItem);
                IntPtr namePtr;
                resultItem.GetDisplayName(SigdnFileSystemPath, out namePtr);
                try
                {
                    selectedFullPath = Marshal.PtrToStringUni(namePtr);
                }
                finally
                {
                    if (namePtr != IntPtr.Zero)
                        Marshal.FreeCoTaskMem(namePtr);
                }

                return !string.IsNullOrEmpty(selectedFullPath);
            }
            finally
            {
                Release(resultItem);
                Release(folderItem);
                Release(dialog);
            }
        }

        private static uint FilterIndex(string extension)
        {
            switch ((extension ?? string.Empty).Trim().TrimStart('.').ToLowerInvariant())
            {
                case "pdf": return 1;
                case "svg": return 2;
                case "emf": return 3;
                case "eps": return 4;
                case "tif": return 5;
                case "png": return 6;
                case "jpg": return 7;
                case "bmp": return 8;
                default: return 1;
            }
        }

        private static string ExtensionForIndex(uint index)
        {
            switch (index)
            {
                case 1: return "pdf";
                case 2: return "svg";
                case 3: return "emf";
                case 4: return "eps";
                case 5: return "tif";
                case 6: return "png";
                case 7: return "jpg";
                case 8: return "bmp";
                default: return "pdf";
            }
        }

        private static ComDlgFilterSpec[] CreateFilters()
        {
            return new[]
            {
                new ComDlgFilterSpec { Name = "PDF 矢量文件", Spec = "*.pdf" },
                new ComDlgFilterSpec { Name = "SVG 矢量图", Spec = "*.svg" },
                new ComDlgFilterSpec { Name = "EMF 矢量图", Spec = "*.emf" },
                new ComDlgFilterSpec { Name = "EPS 矢量图", Spec = "*.eps" },
                new ComDlgFilterSpec { Name = "TIFF 图片", Spec = "*.tif" },
                new ComDlgFilterSpec { Name = "PNG 图片", Spec = "*.png" },
                new ComDlgFilterSpec { Name = "JPEG 图片", Spec = "*.jpg" },
                new ComDlgFilterSpec { Name = "BMP 图片", Spec = "*.bmp" },
                new ComDlgFilterSpec { Name = "所有文件", Spec = "*.*" }
            };
        }

        private static string NormalizeFolder(string folder)
        {
            string trimmed = (folder ?? string.Empty).Trim().TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            if (trimmed.Length == 2 && trimmed[1] == ':')
                return trimmed + Path.DirectorySeparatorChar;
            return trimmed;
        }

        private static void Release(object comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
                Marshal.ReleaseComObject(comObject);
        }

        private static class NativeMethods
        {
            [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
            public static extern int SHCreateItemFromParsingName(
                [MarshalAs(UnmanagedType.LPWStr)] string path,
                IntPtr bindContext,
                ref Guid riid,
                [MarshalAs(UnmanagedType.Interface)] out IShellItem item);
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct ComDlgFilterSpec
        {
            [MarshalAs(UnmanagedType.LPWStr)]
            public string Name;
            [MarshalAs(UnmanagedType.LPWStr)]
            public string Spec;
        }

        [ComImport]
        [Guid("42f85136-db7e-439c-85f1-e4075d135fc8")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IFileDialog
        {
            [PreserveSig]
            int Show(IntPtr parent);

            void SetFileTypes(uint count, [MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] ComDlgFilterSpec[] filters);
            void SetFileTypeIndex(uint index);
            void GetFileTypeIndex(out uint index);
            [PreserveSig]
            int Advise([MarshalAs(UnmanagedType.IUnknown)] object events, out uint cookie);
            void Unadvise(uint cookie);
            void SetOptions(uint options);
            void GetOptions(out uint options);
            void SetDefaultFolder(IShellItem item);
            void SetFolder(IShellItem item);
            void GetFolder(out IShellItem item);
            void GetCurrentSelection(out IShellItem item);
            void SetFileName([MarshalAs(UnmanagedType.LPWStr)] string name);
            void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string name);
            void SetTitle([MarshalAs(UnmanagedType.LPWStr)] string title);
            void SetOkButtonLabel([MarshalAs(UnmanagedType.LPWStr)] string text);
            void SetFileNameLabel([MarshalAs(UnmanagedType.LPWStr)] string label);
            void GetResult(out IShellItem item);
            void AddPlace(IShellItem item, int alignment);
            void SetDefaultExtension([MarshalAs(UnmanagedType.LPWStr)] string extension);
            void Close(int result);
            void SetClientGuid(ref Guid guid);
            void ClearClientData();
            void SetFilter(IntPtr filter);
        }

        [ComImport]
        [Guid("43826d1e-e718-42ee-bc55-a1e261c37bfe")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IShellItem
        {
            void BindToHandler(IntPtr bindContext, ref Guid handlerId, ref Guid interfaceId, out IntPtr result);
            void GetParent(out IShellItem parent);
            void GetDisplayName(uint nameType, out IntPtr name);
            void GetAttributes(uint mask, out uint attributes);
            void Compare(IShellItem other, uint hint, out int order);
        }

        [ComImport]
        [Guid("C0B4E2F3-BA21-4773-8DBA-335EC946EB8B")]
        private class FileSaveDialogCom
        {
        }
    }
}
