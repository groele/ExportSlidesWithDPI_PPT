using System.Collections.Generic;
using ExportSlidesWithDPIDoing.Models;
using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;

namespace ExportSlidesWithDPIDoing.Services
{
    public sealed class ExportCancelledException : InvalidOperationException
    {
        public ExportCancelledException()
            : base("导出已取消。")
        {
        }
    }

    public static class OutputFileService
    {
        private const long MinimumFreeSpaceBytes = 100L * 1024 * 1024;

        public static void EnsureOutputFolderIsWritable(string folderPath)
        {
            if (string.IsNullOrWhiteSpace(folderPath))
                throw new InvalidOperationException("请先选择保存路径。");

            Directory.CreateDirectory(folderPath);
            CheckLocalDriveFreeSpace(folderPath);

            string testFile = Path.Combine(
                folderPath,
                ".exportslides-write-test-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                File.WriteAllText(testFile, "test");
            }
            finally
            {
                SafeDelete(testFile);
            }
        }

        public static void CheckLocalDriveFreeSpace(string folderPath)
        {
            if (string.IsNullOrWhiteSpace(folderPath))
                return;

            // Skip DriveInfo for UNC network paths (e.g., \\NAS\share) to avoid ArgumentException.
            if (folderPath.StartsWith(@"\\", StringComparison.Ordinal))
                return;

            string root = Path.GetPathRoot(folderPath);
            if (string.IsNullOrEmpty(root) || root.Length < 2 || root[1] != ':')
                return;

            var drive = new DriveInfo(root);
            if (drive.IsReady && drive.AvailableFreeSpace < MinimumFreeSpaceBytes)
                throw new IOException("保存磁盘可用空间不足 100 MB。");
        }

        public static string CreateStagingPath(string outputPath)
        {
            if (string.IsNullOrWhiteSpace(outputPath))
                throw new ArgumentException("输出文件路径不能为空。", "outputPath");

            string directory = Path.GetDirectoryName(outputPath);
            if (string.IsNullOrEmpty(directory))
                directory = Directory.GetCurrentDirectory();
            string extension = Path.GetExtension(outputPath);
            return Path.Combine(directory, Guid.NewGuid().ToString("N") + ".part" + extension);
        }

        public static void VerifyOutputFile(string path)
        {
            if (!File.Exists(path) || new FileInfo(path).Length == 0)
                throw new IOException("导出文件未创建或内容为空。");
        }

        // Inspect wrappers as well. A fatal error must not trigger a second render
        // or a fallback that writes more data to the same full volume.
        public static bool ShouldAbortBatch(Exception error)
        {
            for (var cause = error; cause != null; cause = cause.InnerException)
            {
                if (cause is VectorPdfService.PrintRestoreException || cause is InvalidComObjectException ||
                    cause is ExportCancelledException || cause is OutOfMemoryException)
                    return true;

                switch (unchecked((uint)cause.HResult))
                {
                    case 0x80010108: // RPC_E_DISCONNECTED
                    case 0x80010007: // RPC_E_SERVER_DIED
                    case 0x80010012: // RPC_E_SERVER_DIED_DNE
                    case 0x800706BA: // RPC_S_SERVER_UNAVAILABLE
                    case 0x800706BE: // RPC_S_CALL_FAILED
                    case 0x8007000E: // E_OUTOFMEMORY
                    case 0x80070070: // ERROR_DISK_FULL
                    case 0x80070027: // ERROR_HANDLE_DISK_FULL
                    case 0x80030070: // STG_E_MEDIUMFULL
                        return true;
                }
            }
            return false;
        }

        public static string WriteWithPolicy(string path, FileOverwritePolicy policy, ISet<string> claimed, Action<string> render)
        {
            // Writers already use staging internally. Keep their final rename private until
            // the collision policy can be enforced, without copying the rendered bytes.
            if (policy == FileOverwritePolicy.Overwrite)
            {
                render(path);
                return path;
            }
            string stage = CreateStagingPath(path);
            try
            {
                render(stage);
                return CommitWithPolicy(stage, path, policy, claimed);
            }
            finally { SafeDelete(stage); }
        }

        // The file can appear after the naming dialog or while PowerPoint renders.
        // Only an explicit overwrite is allowed to replace another writer's file.
        public static string CommitWithPolicy(string stagingPath, string target,
            FileOverwritePolicy policy, ISet<string> claimed)
        {
            VerifyOutputFile(stagingPath);
            if (policy == FileOverwritePolicy.Overwrite)
            {
                CommitOutput(stagingPath, target);
                return target;
            }

            string candidate = target;
            for (int retry = 0; ; retry++)
            {
                try
                {
                    File.Move(stagingPath, candidate);
                    return candidate;
                }
                catch (IOException) when (File.Exists(candidate))
                {
                    if (policy == FileOverwritePolicy.Skip)
                        return null;
                    if (policy != FileOverwritePolicy.AutoRename || retry >= 64)
                        throw;
                    bool skip;
                    candidate = FileNameTemplateService.ResolveTargetPath(target, policy, claimed, out skip);
                }
            }
        }

        public static void CommitOutput(string stagingPath, string outputPath)
        {
            if (File.Exists(outputPath))
            {
                try
                {
                    File.Replace(stagingPath, outputPath, null, true);
                    return;
                }
                catch (PlatformNotSupportedException) { }
                catch (IOException)
                {
                    // Continue with the guarded move fallback below.
                }

                // Some network filesystems do not support File.Replace. Move the old file
                // aside first so a failed commit cannot destroy the last valid export.
                string backupPath = outputPath + ".backup-" + Guid.NewGuid().ToString("N");
                File.Move(outputPath, backupPath);
                try
                {
                    File.Move(stagingPath, outputPath);
                    SafeDelete(backupPath);
                    return;
                }
                catch
                {
                    try
                    {
                        if (!File.Exists(outputPath) && File.Exists(backupPath))
                            File.Move(backupPath, outputPath);
                    }
                    catch (Exception restoreError)
                    {
                        Debug.WriteLine("提交导出文件失败，旧文件备份保留在 " + backupPath + ": " + restoreError);
                    }
                    throw;
                }
            }
            File.Move(stagingPath, outputPath);
        }

        public static void SafeDelete(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                    File.Delete(path);
            }
            catch
            {
                // Best-effort cleanup of temp/staging files.
            }
        }

        public static void OpenContainingFolder(string folderPath)
        {
            if (string.IsNullOrWhiteSpace(folderPath))
                throw new ArgumentException("文件夹路径不能为空。", "folderPath");
            Process.Start("explorer.exe", "\"" + Path.GetFullPath(folderPath) + "\"");
        }

        /// <summary>
        /// Opens Explorer with the file selected. Passing the file PIDL is more reliable than
        /// explorer.exe /select, which often opens the folder without highlighting the file.
        /// </summary>
        public static void OpenFolderAndSelectFile(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("文件路径不能为空。", "filePath");

            string fullPath = Path.GetFullPath(filePath);
            if (!File.Exists(fullPath))
                throw new FileNotFoundException("找不到要选中的文件。", fullPath);

            IntPtr pidl = ILCreateFromPath(fullPath);
            if (pidl == IntPtr.Zero)
            {
                Process.Start("explorer.exe", "/select,\"" + fullPath + "\"");
                return;
            }

            try
            {
                int hr = SHOpenFolderAndSelectItems(pidl, 0, null, 0);
                if (hr < 0)
                    Process.Start("explorer.exe", "/select,\"" + fullPath + "\"");
            }
            finally
            {
                ILFree(pidl);
            }
        }

        [DllImport("shell32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        private static extern IntPtr ILCreateFromPath(string pszPath);

        [DllImport("shell32.dll", ExactSpelling = true)]
        private static extern void ILFree(IntPtr pidl);

        [DllImport("shell32.dll", ExactSpelling = true)]
        private static extern int SHOpenFolderAndSelectItems(IntPtr pidlFolder, uint cidl, IntPtr[] apidl, uint dwFlags);

        public static void ReleaseComObject(object value)
        {
            // PowerPoint owns these RCWs. Releasing them detaches shared wrappers and
            // breaks later calls on ActivePresentation, windows, and slides.
        }

        public sealed class TempFile : IDisposable
        {
            public string Path { get; private set; }

            public TempFile(string extension)
            {
                string cleanExt = (extension ?? "tmp").TrimStart('.');
                Path = System.IO.Path.Combine(
                    System.IO.Path.GetTempPath(),
                    "exportslides_" + Guid.NewGuid().ToString("N") + "." + cleanExt);
            }

            public void Dispose()
            {
                SafeDelete(Path);
            }
        }
    }
}
