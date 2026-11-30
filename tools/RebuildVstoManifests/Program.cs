using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Xml;

namespace RebuildVstoManifests
{
    /// <summary>
    /// Rebuilds ClickOnce application + deployment manifests for a local VSTO |vstolocal install.
    /// Hashes are computed with System.IO (MSBuild FileSystems.FileExists is broken in this host).
    /// Signing uses System.Deployment SignedCmiManifest2.
    /// </summary>
    internal static class Program
    {
        private static readonly string[] PayloadFiles = new string[]
        {
            "ExportSlidesWithDPI.dll",
            "Microsoft.Office.Tools.Common.v4.0.Utilities.dll",
            "PdfSharp.dll",
            "PdfSharp.Charting.dll",
            "PdfToSvg.dll"
        };

        private static int Main(string[] args)
        {
            try
            {
                return Run(args);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("FATAL: " + ex.GetType().FullName);
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                for (Exception inner = ex.InnerException; inner != null; inner = inner.InnerException)
                {
                    Console.Error.WriteLine("INNER: " + inner.GetType().FullName);
                    Console.Error.WriteLine(inner.Message);
                }
                return 1;
            }
        }

        private static int Run(string[] args)
        {
            if (args.Length < 3)
            {
                Console.Error.WriteLine("Usage: RebuildVstoManifests.exe <payloadDir> <version> <pfxPath> [pfxPassword]");
                return 2;
            }

            string payloadDir = Path.GetFullPath(args[0]);
            string version = NormalizeFourPart(args[1]);
            string pfxPath = Path.GetFullPath(args[2]);
            string pfxPassword = args.Length >= 4 ? args[3] : string.Empty;

            string entryDll = Path.Combine(payloadDir, "ExportSlidesWithDPI.dll");
            string appManifestPath = Path.Combine(payloadDir, "ExportSlidesWithDPI.dll.manifest");
            string deployManifestPath = Path.Combine(payloadDir, "ExportSlidesWithDPI.vsto");

            if (!File.Exists(entryDll))
            {
                Console.Error.WriteLine("Missing entry DLL: " + entryDll);
                return 1;
            }
            if (!File.Exists(pfxPath))
            {
                Console.Error.WriteLine("Missing PFX: " + pfxPath);
                return 1;
            }

            AssemblyName entryName = AssemblyName.GetAssemblyName(entryDll);
            string asmVersion = entryName.Version != null ? entryName.Version.ToString() : version;
            Console.WriteLine("Payload : " + payloadDir);
            Console.WriteLine("Manifest version : " + version);
            Console.WriteLine("Assembly version : " + asmVersion);

            X509Certificate2 cert = new X509Certificate2(
                pfxPath,
                pfxPassword,
                X509KeyStorageFlags.Exportable | X509KeyStorageFlags.UserKeySet);
            Console.WriteLine("Signing with " + cert.Subject + " [" + cert.Thumbprint + "]");

            // ---- Application manifest ----
            WriteApplicationManifest(appManifestPath, payloadDir, version, asmVersion);
            SignManifest(appManifestPath, cert);
            Console.WriteLine("Signed application manifest. size=" + new FileInfo(appManifestPath).Length);

            // ---- Deployment manifest (.vsto) ----
            WriteDeploymentManifest(deployManifestPath, appManifestPath, version);
            SignManifest(deployManifestPath, cert);
            Console.WriteLine("Signed deployment manifest. size=" + new FileInfo(deployManifestPath).Length);

            VerifyDeployHash(deployManifestPath, appManifestPath);
            VerifyPayloadHashes(appManifestPath, payloadDir);
            Console.WriteLine("Hash self-check PASSED.");
            return 0;
        }

        private static string NormalizeFourPart(string version)
        {
            string[] parts = version.Split('.');
            if (parts.Length == 4)
                return version;
            if (parts.Length == 3)
                return version + ".0";
            if (parts.Length == 2)
                return version + ".0.0";
            return version;
        }

        private static void WriteApplicationManifest(string path, string payloadDir, string manifestVersion, string asmVersion)
        {
            var sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            sb.AppendLine("<asmv1:assembly xsi:schemaLocation=\"urn:schemas-microsoft-com:asm.v1 assembly.adaptive.xsd\" manifestVersion=\"1.0\" xmlns:asmv1=\"urn:schemas-microsoft-com:asm.v1\" xmlns=\"urn:schemas-microsoft-com:asm.v2\" xmlns:asmv2=\"urn:schemas-microsoft-com:asm.v2\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:co.v1=\"urn:schemas-microsoft-com:clickonce.v1\" xmlns:asmv3=\"urn:schemas-microsoft-com:asm.v3\" xmlns:dsig=\"http://www.w3.org/2000/09/xmldsig#\" xmlns:co.v2=\"urn:schemas-microsoft-com:clickonce.v2\">");
            sb.AppendLine("  <asmv1:assemblyIdentity name=\"ExportSlidesWithDPI.dll\" version=\"" + manifestVersion + "\" language=\"neutral\" processorArchitecture=\"msil\" type=\"win32\" />");
            sb.AppendLine("  <description asmv2:publisher=\"ResearchFlow Lab\" asmv2:product=\"ExportSlidesWithDPI\" asmv2:supportUrl=\"https://github.com/groele/ExportSlidesWithDPI_PPT\" xmlns=\"urn:schemas-microsoft-com:asm.v1\" />");
            sb.AppendLine("  <application />");
            sb.AppendLine("  <entryPoint>");
            sb.AppendLine("    <co.v1:customHostSpecified />");
            sb.AppendLine("  </entryPoint>");
            sb.AppendLine("  <trustInfo>");
            sb.AppendLine("    <security>");
            sb.AppendLine("      <applicationRequestMinimum>");
            sb.AppendLine("        <PermissionSet Unrestricted=\"true\" ID=\"Custom\" SameSite=\"site\" />");
            sb.AppendLine("        <defaultAssemblyRequest permissionSetReference=\"Custom\" />");
            sb.AppendLine("      </applicationRequestMinimum>");
            sb.AppendLine("      <requestedPrivileges xmlns=\"urn:schemas-microsoft-com:asm.v3\">");
            sb.AppendLine("        <requestedExecutionLevel level=\"asInvoker\" uiAccess=\"false\" />");
            sb.AppendLine("      </requestedPrivileges>");
            sb.AppendLine("    </security>");
            sb.AppendLine("  </trustInfo>");
            sb.AppendLine("  <dependency>");
            sb.AppendLine("    <dependentOS>");
            sb.AppendLine("      <osVersionInfo>");
            sb.AppendLine("        <os majorVersion=\"5\" minorVersion=\"1\" buildNumber=\"2600\" servicePackMajor=\"0\" />");
            sb.AppendLine("      </osVersionInfo>");
            sb.AppendLine("    </dependentOS>");
            sb.AppendLine("  </dependency>");
            sb.AppendLine("  <dependency>");
            sb.AppendLine("    <dependentAssembly dependencyType=\"preRequisite\" allowDelayedBinding=\"true\">");
            sb.AppendLine("      <assemblyIdentity name=\"Microsoft.Windows.CommonLanguageRuntime\" version=\"4.0.30319.0\" />");
            sb.AppendLine("    </dependentAssembly>");
            sb.AppendLine("  </dependency>");

            foreach (string name in PayloadFiles)
            {
                string full = Path.Combine(payloadDir, name);
                if (!File.Exists(full))
                    throw new FileNotFoundException("Missing payload file", full);

                FileHash fh = HashFile(full);
                AssemblyName an = AssemblyName.GetAssemblyName(full);
                string identityName = an.Name;
                string identityVersion = an.Version != null ? an.Version.ToString() : "0.0.0.0";
                string pkt = an.GetPublicKeyToken() != null && an.GetPublicKeyToken().Length > 0
                    ? BitConverter.ToString(an.GetPublicKeyToken()).Replace("-", string.Empty).ToLowerInvariant()
                    : null;

                sb.AppendLine("  <dependency>");
                sb.Append("    <dependentAssembly dependencyType=\"install\" allowDelayedBinding=\"true\" codebase=\"");
                sb.Append(name);
                sb.Append("\" size=\"");
                sb.Append(fh.Size.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("\">");
                sb.Append("      <assemblyIdentity name=\"");
                sb.Append(identityName);
                sb.Append("\" version=\"");
                sb.Append(identityVersion);
                if (pkt != null)
                {
                    sb.Append("\" publicKeyToken=\"");
                    sb.Append(pkt);
                }
                sb.AppendLine("\" language=\"neutral\" processorArchitecture=\"msil\" />");
                AppendHash(sb, fh.DigestBase64);
                sb.AppendLine("    </dependentAssembly>");
                sb.AppendLine("  </dependency>");
            }

            string ribbonType = "ExportSlidesWithDPIDoing.Ribbon1, ExportSlidesWithDPI, Version="
                + asmVersion + ", Culture=neutral, PublicKeyToken=null";

            sb.AppendLine("  <vstav3:addIn xmlns:vstav3=\"urn:schemas-microsoft-com:vsta.v3\">");
            sb.AppendLine("    <vstav3:entryPointsCollection>");
            sb.AppendLine("      <vstav3:entryPoints>");
            sb.AppendLine("        <vstav3:entryPoint class=\"ExportSlidesWithDPIDoing.ThisAddIn\">");
            sb.AppendLine("          <assemblyIdentity name=\"ExportSlidesWithDPI\" version=\"" + asmVersion + "\" language=\"neutral\" processorArchitecture=\"msil\" />");
            sb.AppendLine("        </vstav3:entryPoint>");
            sb.AppendLine("      </vstav3:entryPoints>");
            sb.AppendLine("    </vstav3:entryPointsCollection>");
            sb.AppendLine("    <vstav3:update enabled=\"false\" />");
            sb.AppendLine("    <vstav3:application>");
            sb.AppendLine("      <vstov4:customizations xmlns:vstov4=\"urn:schemas-microsoft-com:vsto.v4\">");
            sb.AppendLine("        <vstov4:customization>");
            sb.AppendLine("          <vstov4:appAddIn application=\"PowerPoint\" loadBehavior=\"3\" keyName=\"ExportSlidesWithDPI\">");
            sb.AppendLine("            <vstov4:friendlyName>ExportSlidesWithDPIDoing</vstov4:friendlyName>");
            sb.AppendLine("            <vstov4:description>ExportSlidesWithDPI</vstov4:description>");
            sb.AppendLine("            <vstov4.1:ribbonTypes xmlns:vstov4.1=\"urn:schemas-microsoft-com:vsto.v4.1\">");
            sb.AppendLine("              <vstov4.1:ribbonType name=\"" + ribbonType + "\" />");
            sb.AppendLine("            </vstov4.1:ribbonTypes>");
            sb.AppendLine("          </vstov4:appAddIn>");
            sb.AppendLine("        </vstov4:customization>");
            sb.AppendLine("      </vstov4:customizations>");
            sb.AppendLine("    </vstav3:application>");
            sb.AppendLine("  </vstav3:addIn>");
            sb.AppendLine("</asmv1:assembly>");

            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
            Console.WriteLine("Wrote " + path);
        }

        private static void WriteDeploymentManifest(string path, string appManifestPath, string manifestVersion)
        {
            FileHash fh = HashFile(appManifestPath);
            var sb = new StringBuilder();
            sb.AppendLine("<?xml version=\"1.0\" encoding=\"utf-8\"?>");
            sb.AppendLine("<asmv1:assembly xsi:schemaLocation=\"urn:schemas-microsoft-com:asm.v1 assembly.adaptive.xsd\" manifestVersion=\"1.0\" xmlns:asmv1=\"urn:schemas-microsoft-com:asm.v1\" xmlns=\"urn:schemas-microsoft-com:asm.v2\" xmlns:asmv2=\"urn:schemas-microsoft-com:asm.v2\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:asmv3=\"urn:schemas-microsoft-com:asm.v3\" xmlns:dsig=\"http://www.w3.org/2000/09/xmldsig#\" xmlns:co.v1=\"urn:schemas-microsoft-com:clickonce.v1\" xmlns:co.v2=\"urn:schemas-microsoft-com:clickonce.v2\">");
            sb.AppendLine("  <assemblyIdentity name=\"ExportSlidesWithDPI.vsto\" version=\"" + manifestVersion + "\" language=\"neutral\" processorArchitecture=\"msil\" xmlns=\"urn:schemas-microsoft-com:asm.v1\" />");
            sb.AppendLine("  <description asmv2:publisher=\"ResearchFlow Lab\" asmv2:product=\"ExportSlidesWithDPI\" asmv2:supportUrl=\"https://github.com/groele/ExportSlidesWithDPI_PPT\" xmlns=\"urn:schemas-microsoft-com:asm.v1\" />");
            sb.AppendLine("  <deployment install=\"false\" />");
            sb.AppendLine("  <compatibleFrameworks xmlns=\"urn:schemas-microsoft-com:clickonce.v2\">");
            sb.AppendLine("    <framework targetVersion=\"4.7.2\" profile=\"Full\" supportedRuntime=\"4.0.30319\" />");
            sb.AppendLine("  </compatibleFrameworks>");
            sb.AppendLine("  <dependency>");
            sb.Append("    <dependentAssembly dependencyType=\"install\" codebase=\"ExportSlidesWithDPI.dll.manifest\" size=\"");
            sb.Append(fh.Size.ToString(CultureInfo.InvariantCulture));
            sb.AppendLine("\">");
            sb.AppendLine("      <assemblyIdentity name=\"ExportSlidesWithDPI.dll\" version=\"" + manifestVersion + "\" language=\"neutral\" processorArchitecture=\"msil\" type=\"win32\" />");
            AppendHash(sb, fh.DigestBase64);
            sb.AppendLine("    </dependentAssembly>");
            sb.AppendLine("  </dependency>");
            sb.AppendLine("</asmv1:assembly>");

            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
            Console.WriteLine("Wrote " + path + " (app manifest size=" + fh.Size + ")");
        }

        private static void AppendHash(StringBuilder sb, string digestBase64)
        {
            sb.AppendLine("      <hash>");
            sb.AppendLine("        <dsig:Transforms>");
            sb.AppendLine("          <dsig:Transform Algorithm=\"urn:schemas-microsoft-com:HashTransforms.Identity\" />");
            sb.AppendLine("        </dsig:Transforms>");
            sb.AppendLine("        <dsig:DigestMethod Algorithm=\"http://www.w3.org/2000/09/xmldsig#sha256\" />");
            sb.AppendLine("        <dsig:DigestValue>" + digestBase64 + "</dsig:DigestValue>");
            sb.AppendLine("      </hash>");
        }

        private struct FileHash
        {
            public long Size;
            public string DigestBase64;
        }

        private static FileHash HashFile(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            string b64;
            using (SHA256 sha = SHA256.Create())
                b64 = Convert.ToBase64String(sha.ComputeHash(bytes));
            return new FileHash { Size = bytes.LongLength, DigestBase64 = b64 };
        }

        private static void SignManifest(string path, X509Certificate2 cert)
        {
            Assembly dep = typeof(System.Deployment.Application.ApplicationDeployment).Assembly;
            Type signedType = dep.GetType("System.Deployment.Internal.CodeSigning.SignedCmiManifest2", true);
            Type signerType = dep.GetType("System.Deployment.Internal.CodeSigning.CmiManifestSigner2", true);

            XmlDocument doc = new XmlDocument { PreserveWhitespace = true };
            using (FileStream fs = File.OpenRead(path))
            using (XmlReader xr = XmlReader.Create(fs, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore }))
            {
                doc.Load(xr);
            }

            StripSignatureNodes(doc);

            object manifest = Activator.CreateInstance(
                signedType,
                BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                null,
                new object[] { doc, true },
                null);

            AsymmetricAlgorithm key = cert.PrivateKey;
            if (key == null)
                throw new InvalidOperationException("Certificate has no private key.");

            object signer = Activator.CreateInstance(
                signerType,
                BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic,
                null,
                new object[] { key, cert, true },
                null);

            MethodInfo sign = null;
            foreach (MethodInfo m in signedType.GetMethods(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic))
            {
                if (m.Name != "Sign")
                    continue;
                if (m.GetParameters().Length == 1)
                {
                    sign = m;
                    break;
                }
            }
            if (sign == null)
                throw new MissingMethodException(signedType.FullName, "Sign");

            try
            {
                sign.Invoke(manifest, new object[] { signer });
            }
            catch (TargetInvocationException tex)
            {
                throw tex.InnerException ?? tex;
            }

            string tmp = path + ".signing";
            doc.Save(tmp);
            File.Copy(tmp, path, true);
            File.Delete(tmp);
        }

        private static void StripSignatureNodes(XmlDocument doc)
        {
            XmlNodeList nodes = doc.DocumentElement.ChildNodes;
            for (int i = nodes.Count - 1; i >= 0; i--)
            {
                XmlNode n = nodes[i];
                if (n.LocalName == "Signature" || n.LocalName == "publisherIdentity")
                    doc.DocumentElement.RemoveChild(n);
            }
        }

        private static void VerifyDeployHash(string deployPath, string appManifestPath)
        {
            FileHash fh = HashFile(appManifestPath);
            XmlDocument doc = new XmlDocument();
            doc.Load(deployPath);

            XmlNode dep = FindInstallDependency(doc, "ExportSlidesWithDPI.dll.manifest");
            if (dep == null)
                throw new InvalidOperationException("Deployment manifest missing install dependency.");

            string sizeAttr = GetAttr(dep, "size");
            string digest = GetDigest(dep);
            if (sizeAttr != fh.Size.ToString(CultureInfo.InvariantCulture))
                throw new InvalidOperationException("Size mismatch: manifest says " + sizeAttr + ", file is " + fh.Size);
            if (!string.Equals(digest, fh.DigestBase64, StringComparison.Ordinal))
                throw new InvalidOperationException("Digest mismatch.\n  file=" + fh.DigestBase64 + "\n  xml =" + digest);
        }

        private static void VerifyPayloadHashes(string appManifestPath, string payloadDir)
        {
            XmlDocument doc = new XmlDocument();
            doc.Load(appManifestPath);
            foreach (string name in PayloadFiles)
            {
                XmlNode dep = FindInstallDependency(doc, name);
                if (dep == null)
                    throw new InvalidOperationException("App manifest missing install dependency: " + name);
                FileHash fh = HashFile(Path.Combine(payloadDir, name));
                string sizeAttr = GetAttr(dep, "size");
                string digest = GetDigest(dep);
                if (sizeAttr != fh.Size.ToString(CultureInfo.InvariantCulture))
                    throw new InvalidOperationException(name + " size mismatch: " + sizeAttr + " vs " + fh.Size);
                if (!string.Equals(digest, fh.DigestBase64, StringComparison.Ordinal))
                    throw new InvalidOperationException(name + " digest mismatch");
            }
        }

        private static XmlNode FindInstallDependency(XmlDocument doc, string codebase)
        {
            foreach (XmlNode n in doc.GetElementsByTagName("dependentAssembly"))
            {
                if (n.Attributes == null)
                    continue;
                XmlAttribute dt = n.Attributes["dependencyType"];
                XmlAttribute cb = n.Attributes["codebase"];
                if (dt != null && dt.Value == "install"
                    && cb != null
                    && string.Equals(cb.Value, codebase, StringComparison.OrdinalIgnoreCase))
                    return n;
            }
            return null;
        }

        private static string GetAttr(XmlNode node, string name)
        {
            return node.Attributes != null && node.Attributes[name] != null
                ? node.Attributes[name].Value
                : null;
        }

        private static string GetDigest(XmlNode dep)
        {
            foreach (XmlNode n in dep.ChildNodes)
            {
                if (n.LocalName != "hash")
                    continue;
                foreach (XmlNode c in n.ChildNodes)
                {
                    if (c.LocalName == "DigestValue")
                        return c.InnerText.Trim();
                }
            }
            return null;
        }
    }
}
