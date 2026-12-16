using System;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OtdrSimulator
{
    internal static class OfflineActivation
    {
        internal const string Contact = "zhenglan876@gmail.com";
        internal const string Product = "OTDR1";

        internal static string DeviceCode()
        {
            string id;
            RegistryView view = Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
            using (RegistryKey key = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Cryptography"))
            {
                id = key == null ? null : key.GetValue("MachineGuid") as string;
            }
            if (String.IsNullOrWhiteSpace(id))
                throw new InvalidOperationException("Could not read the Windows device identifier.");
            using (SHA256 hash = SHA256.Create())
            {
                string hex = BitConverter.ToString(hash.ComputeHash(Encoding.UTF8.GetBytes(Product + "|" + id)))
                    .Replace("-", "").Substring(0, 24);
                return String.Join("-", Enumerable.Range(0, 4).Select(i => hex.Substring(i * 6, 6)));
            }
        }

        internal static string NormalizeDeviceCode(string code)
        {
            string device = (code ?? "").Replace("-", "").Trim().ToUpperInvariant();
            if (device.Length != 24 || !device.All(Uri.IsHexDigit))
                throw new FormatException("Enter the device code from the activation window.");
            return device;
        }

        internal static bool Verify(string code, string deviceCode, DateTime today, out string term)
        {
            term = "";
            if (String.IsNullOrWhiteSpace(code) || code.Length > 4096) return false;
            string[] parts = code.Trim().Split('.');
            if (parts.Length != 2) return false;
            try
            {
                byte[] payload = Convert.FromBase64String(parts[0]);
                byte[] signature = Convert.FromBase64String(parts[1]);
                string[] fields = Encoding.ASCII.GetString(payload).Split('|');
                if (fields.Length != 3 || fields[0] != Product || fields[1] != NormalizeDeviceCode(deviceCode))
                    return false;
                using (RSA rsa = new RSACng())
                {
                    rsa.ImportParameters(new RSAParameters {
                        Modulus = Convert.FromBase64String(PublisherPublicKey.Modulus),
                        Exponent = Convert.FromBase64String(PublisherPublicKey.Exponent)
                    });
                    if (!rsa.VerifyData(payload, signature, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1))
                        return false;
                }
                if (fields[2] == "PERMANENT")
                {
                    term = "Permanent";
                    return true;
                }
                DateTime expiry;
                if (!DateTime.TryParseExact(fields[2], "yyyy-MM-dd", CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out expiry) || today.Date > expiry.Date)
                    return false;
                term = expiry.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                return true;
            }
            catch (FormatException) { return false; }
            catch (CryptographicException) { return false; }
        }

        internal static bool EnsureActivated()
        {
            string device;
            try { device = DeviceCode(); }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "OTDR Activation", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            string directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "OtdrSimulator", "Activation");
            string path = Path.Combine(directory, "activation.txt");
            string term;
            try
            {
                if (File.Exists(path) && Verify(File.ReadAllText(path), device, DateTime.Today, out term))
                    return true;
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }

            using (var form = new Form {
                Text = "OTDR Simulator Activation", ClientSize = new Size(620, 345),
                StartPosition = FormStartPosition.CenterScreen, FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false, MinimizeBox = false, Font = SystemFonts.MessageBoxFont
            })
            {
                var panel = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16),
                    ColumnCount = 1, RowCount = 8 };
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
                panel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 29));
                panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
                form.Controls.Add(panel);
                panel.Controls.Add(new Label { Text = "Device code", AutoSize = true }, 0, 0);
                panel.Controls.Add(new TextBox { Text = device, ReadOnly = true, Dock = DockStyle.Fill }, 0, 1);
                panel.Controls.Add(new Label { Text = "Request a code by email: " + Contact, AutoSize = true }, 0, 2);
                panel.Controls.Add(new Label { Text = "Activation code", AutoSize = true }, 0, 3);
                var code = new TextBox { Dock = DockStyle.Fill, Multiline = true, ScrollBars = ScrollBars.Vertical,
                    MaxLength = 4096 };
                panel.Controls.Add(code, 0, 4);
                var status = new Label { Dock = DockStyle.Fill, ForeColor = Color.Firebrick };
                panel.Controls.Add(status, 0, 5);
                panel.Controls.Add(new Label { Text = "Activation is tied to this Windows installation.",
                    AutoSize = true }, 0, 6);
                var controls = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
                panel.Controls.Add(controls, 0, 7);
                var activate = new Button { Text = "Activate", AutoSize = true };
                var copy = new Button { Text = "Copy device code", AutoSize = true };
                var email = new Button { Text = "Request by email", AutoSize = true };
                var cancel = new Button { Text = "Exit", AutoSize = true, DialogResult = DialogResult.Cancel };
                controls.Controls.AddRange(new Control[] { activate, copy, email, cancel });
                form.CancelButton = cancel;
                copy.Click += delegate {
                    try { Clipboard.SetText(device); }
                    catch (System.Runtime.InteropServices.ExternalException) { status.Text = "Clipboard unavailable."; }
                };
                email.Click += delegate {
                    string url = "mailto:" + Contact + "?subject=" + Uri.EscapeDataString("OTDR Simulator activation request") +
                        "&body=" + Uri.EscapeDataString("Please send an activation code for:\r\n" + device);
                    try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
                    catch (System.ComponentModel.Win32Exception) { status.Text = "Open your email app and send the device code manually."; }
                };
                activate.Click += delegate {
                    string validTerm;
                    if (!Verify(code.Text, device, DateTime.Today, out validTerm))
                    {
                        status.Text = "Invalid or expired code for this device.";
                        return;
                    }
                    try
                    {
                        Directory.CreateDirectory(directory);
                        File.WriteAllText(path, code.Text.Trim());
                        form.DialogResult = DialogResult.OK;
                    }
                    catch (IOException ex) { status.Text = ex.Message; }
                    catch (UnauthorizedAccessException ex) { status.Text = ex.Message; }
                };
                return form.ShowDialog() == DialogResult.OK;
            }
        }
    }
}
