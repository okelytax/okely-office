using System;
using System.IO;
using System.Runtime.InteropServices;

namespace OkelyOffice.ComInterop.Dialogs
{
    /// <summary>
    /// Thin, clean-room wrapper around the standard Windows Common Item Dialog (IFileOpenDialog with FOS_PICKFOLDERS).
    /// Provides native Explorer navigation (including OneDrive synced folders, Quick Access, and network/local paths)
    /// in .NET Framework 4.8 without third-party dependencies or legacy SHBrowseForFolder tree dialogs.
    /// </summary>
    public static class WindowsFolderPicker
    {
        internal const uint FosNoChangeDir = 0x00000008;
        internal const uint FosPickFolders = 0x00000020;
        internal const uint FosForceFileSystem = 0x00000040;
        internal const uint FosPathMustExist = 0x00000800;

        private const int SigdnFileSysPath = unchecked((int)0x80058000);
        private const int ErrorCancelledHResult = unchecked((int)0x800704C7);

        private static readonly Guid ClsidFileOpenDialog = new Guid("DC1C5A9C-E88A-4DDE-A5A1-60F82A20AEF7");
        private static readonly Guid IidIShellItem = new Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE");

        /// <summary>
        /// Resolves the best existing directory to open the folder picker at:
        /// uses <paramref name="initialFolder"/> directly when it exists; otherwise walks up to its nearest
        /// non-root existing ancestor, falls back to <paramref name="fallbackFolder"/>, and finally accepts an
        /// existing drive root if neither non-root ancestor nor fallback exists.
        /// </summary>
        public static string ResolveExistingInitialFolder(string initialFolder, string fallbackFolder = null, Func<string, bool> directoryExists = null)
        {
            Func<string, bool> exists = directoryExists ?? Directory.Exists;

            string resolved = FindSelfOrExistingAncestor(initialFolder, exists, allowDriveRootAncestor: false);
            if (!string.IsNullOrEmpty(resolved)) return resolved;

            string fallback = FindSelfOrExistingAncestor(fallbackFolder, exists, allowDriveRootAncestor: true);
            if (!string.IsNullOrEmpty(fallback)) return fallback;

            return FindSelfOrExistingAncestor(initialFolder, exists, allowDriveRootAncestor: true);
        }

        private static string FindSelfOrExistingAncestor(string candidate, Func<string, bool> exists, bool allowDriveRootAncestor)
        {
            if (string.IsNullOrWhiteSpace(candidate)) return null;
            string current;
            try
            {
                current = Path.GetFullPath(candidate.Trim());
            }
            catch
            {
                return null;
            }

            bool isInitial = true;
            while (!string.IsNullOrEmpty(current))
            {
                string parent = Path.GetDirectoryName(current);
                bool isDriveRoot = string.IsNullOrEmpty(parent) || string.Equals(parent, current, StringComparison.OrdinalIgnoreCase);

                if (isInitial || allowDriveRootAncestor || !isDriveRoot)
                {
                    try
                    {
                        if (exists(current)) return current;
                    }
                    catch
                    {
                        return null;
                    }
                }

                if (isDriveRoot)
                {
                    break;
                }
                current = parent;
                isInitial = false;
            }
            return null;
        }

        /// <summary>
        /// Displays the standard Windows folder picker modal to <paramref name="ownerHandle"/>, opened at
        /// <paramref name="initialFolder"/> (or its nearest existing ancestor / <paramref name="fallbackFolder"/>).
        /// Returns true and sets <paramref name="selectedFolder"/> when the user confirms a folder;
        /// returns false without modifying <paramref name="selectedFolder"/> when cancelled or unavailable.
        /// </summary>
        public static bool TryPickFolder(
            IntPtr ownerHandle,
            string initialFolder,
            string fallbackFolder,
            string title,
            out string selectedFolder)
        {
            selectedFolder = null;
            IFileOpenDialog dialog = null;
            IShellItem resultItem = null;
            try
            {
                dialog = CreateConfiguredDialog(initialFolder, fallbackFolder, title);
                int hr = dialog.Show(ownerHandle);
                if (hr == ErrorCancelledHResult || hr != 0)
                {
                    return false;
                }

                dialog.GetResult(out resultItem);
                if (resultItem == null)
                {
                    return false;
                }

                string path = GetFileSystemPath(resultItem);
                if (string.IsNullOrWhiteSpace(path))
                {
                    return false;
                }

                selectedFolder = path;
                return true;
            }
            catch
            {
                return false;
            }
            finally
            {
                ComHelper.SafeRelease(resultItem);
                ComHelper.SafeRelease(dialog);
            }
        }

        /// <summary>
        /// Creates and configures a Windows IFileOpenDialog for folder selection (without calling Show).
        /// Exposed internally so automated STA tests can verify real Windows Shell COM options and initial folder binding.
        /// </summary>
        internal static IFileOpenDialog CreateConfiguredDialog(string initialFolder, string fallbackFolder, string title)
        {
            Type dialogType = Type.GetTypeFromCLSID(ClsidFileOpenDialog, throwOnError: true);
            var dialog = (IFileOpenDialog)Activator.CreateInstance(dialogType);
            IShellItem initialItem = null;
            try
            {
                dialog.GetOptions(out uint options);
                dialog.SetOptions(options | FosPickFolders | FosForceFileSystem | FosPathMustExist | FosNoChangeDir);

                if (!string.IsNullOrWhiteSpace(title))
                {
                    dialog.SetTitle(title);
                }

                string startFolder = ResolveExistingInitialFolder(initialFolder, fallbackFolder);
                if (!string.IsNullOrEmpty(startFolder))
                {
                    Guid iid = IidIShellItem;
                    int hr = SHCreateItemFromParsingName(startFolder, IntPtr.Zero, ref iid, out initialItem);
                    if (hr == 0 && initialItem != null)
                    {
                        dialog.SetFolder(initialItem);
                    }
                }

                return dialog;
            }
            catch
            {
                ComHelper.SafeRelease(dialog);
                throw;
            }
            finally
            {
                ComHelper.SafeRelease(initialItem);
            }
        }

        internal static string GetFileSystemPath(IShellItem item)
        {
            if (item == null) return null;
            IntPtr ptr = IntPtr.Zero;
            try
            {
                item.GetDisplayName(SigdnFileSysPath, out ptr);
                return ptr != IntPtr.Zero ? Marshal.PtrToStringUni(ptr) : null;
            }
            finally
            {
                if (ptr != IntPtr.Zero)
                {
                    Marshal.FreeCoTaskMem(ptr);
                }
            }
        }

        /// <summary>
        /// Non-interactive diagnostic helper used by automated tests to verify that IFileOpenDialog
        /// binds to the expected options and initial folder on the host OS without showing a modal window.
        /// </summary>
        internal static void InspectConfiguredDialog(
            string initialFolder,
            string fallbackFolder,
            string title,
            out uint appliedOptions,
            out string resolvedDialogFolder)
        {
            appliedOptions = 0;
            resolvedDialogFolder = null;
            IFileOpenDialog dialog = null;
            IShellItem folderItem = null;
            try
            {
                dialog = CreateConfiguredDialog(initialFolder, fallbackFolder, title);
                dialog.GetOptions(out appliedOptions);
                dialog.GetFolder(out folderItem);
                resolvedDialogFolder = GetFileSystemPath(folderItem);
            }
            finally
            {
                ComHelper.SafeRelease(folderItem);
                ComHelper.SafeRelease(dialog);
            }
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, PreserveSig = true)]
        private static extern int SHCreateItemFromParsingName(
            [In, MarshalAs(UnmanagedType.LPWStr)] string pszPath,
            [In] IntPtr pbc,
            [In] ref Guid riid,
            [Out, MarshalAs(UnmanagedType.Interface)] out IShellItem ppv);

        [ComImport]
        [Guid("D57C7288-D4AD-4768-BE02-9D969532D960")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        internal interface IFileOpenDialog
        {
            // IModalWindow
            [PreserveSig]
            int Show([In] IntPtr hwndOwner);

            // IFileDialog
            void SetFileTypes([In] uint cFileTypes, [In] IntPtr rgFilterSpec);
            void SetFileTypeIndex([In] uint iFileType);
            void GetFileTypeIndex(out uint piFileType);
            void Advise([In, MarshalAs(UnmanagedType.Interface)] object pfde, out uint pdwCookie);
            void Unadvise([In] uint dwCookie);
            void SetOptions([In] uint fos);
            void GetOptions(out uint pfos);
            void SetDefaultFolder([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi);
            void SetFolder([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi);
            void GetFolder([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
            void GetCurrentSelection([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
            void SetFileName([In, MarshalAs(UnmanagedType.LPWStr)] string pszName);
            void GetFileName([MarshalAs(UnmanagedType.LPWStr)] out string pszName);
            void SetTitle([In, MarshalAs(UnmanagedType.LPWStr)] string pszTitle);
            void SetOkButtonLabel([In, MarshalAs(UnmanagedType.LPWStr)] string pszText);
            void SetFileNameLabel([In, MarshalAs(UnmanagedType.LPWStr)] string pszLabel);
            void GetResult([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
            void AddPlace([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi, int fdap);
            void SetDefaultExtension([In, MarshalAs(UnmanagedType.LPWStr)] string pszDefaultExtension);
            void Close([MarshalAs(UnmanagedType.Error)] int hr);
            void SetClientGuid([In] ref Guid guid);
            void ClearClientData();
            void SetFilter([In, MarshalAs(UnmanagedType.Interface)] object pFilter);

            // IFileOpenDialog
            void GetResults([MarshalAs(UnmanagedType.Interface)] out object ppenum);
            void GetSelectedItems([MarshalAs(UnmanagedType.Interface)] out object ppsai);
        }

        [ComImport]
        [Guid("43826D1E-E718-42EE-BC55-A1E261C37BFE")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        internal interface IShellItem
        {
            void BindToHandler([In] IntPtr pbc, [In] ref Guid bhid, [In] ref Guid riid, out IntPtr ppv);
            void GetParent([MarshalAs(UnmanagedType.Interface)] out IShellItem ppsi);
            void GetDisplayName([In] int sigdnName, out IntPtr ppszName);
            void GetAttributes([In] uint sfgaoMask, out uint psfgaoAttribs);
            void Compare([In, MarshalAs(UnmanagedType.Interface)] IShellItem psi, [In] uint hint, out int piOrder);
        }
    }
}
