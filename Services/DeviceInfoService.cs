using System;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace LabelPrinterApp.Services
{
    public static class DeviceInfoService
    {
        private static readonly Lazy<string> _cachedDeviceSerial = new Lazy<string>(ResolveDeviceSerialNumber);

        public static string GetDeviceSerialNumber() => _cachedDeviceSerial.Value;

        private static string ResolveDeviceSerialNumber()
        {
            string? biosSerial = TryGetSmbiosSerial(tableType: 1);
            if (IsValidHardwareSerial(biosSerial))
                return biosSerial!.Trim();

            string? boardSerial = TryGetSmbiosSerial(tableType: 2);
            if (IsValidHardwareSerial(boardSerial))
                return boardSerial!.Trim();

            string? machineGuid = TryGetMachineGuid();
            if (!string.IsNullOrWhiteSpace(machineGuid))
                return machineGuid.Trim().ToUpperInvariant();

            return Environment.MachineName;
        }

        private static bool IsValidHardwareSerial(string? value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return false;

            string trimmed = value.Trim();
            if (trimmed.Length < 3)
                return false;

            string lower = trimmed.ToLowerInvariant();
            return lower != "to be filled by o.e.m." &&
                   lower != "default string" &&
                   lower != "system serial number" &&
                   lower != "chassis serial number" &&
                   lower != "base board serial number" &&
                   lower != "not specified" &&
                   lower != "not applicable" &&
                   lower != "none" &&
                   lower != "n/a" &&
                   lower != "na" &&
                   lower != "00000000" &&
                   lower != "123456789";
        }

        private static string? TryGetMachineGuid()
        {
            try
            {
                using var key = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64)
                    .OpenSubKey(@"SOFTWARE\Microsoft\Cryptography");
                return key?.GetValue("MachineGuid")?.ToString();
            }
            catch
            {
                return null;
            }
        }

        private static string? TryGetSmbiosSerial(byte tableType)
        {
            try
            {
                const uint RSMB = 0x52534D42;
                uint size = GetSystemFirmwareTable(RSMB, 0, IntPtr.Zero, 0);
                if (size <= 8)
                    return null;

                byte[] buffer = new byte[size];
                IntPtr ptr = Marshal.AllocHGlobal((int)size);
                try
                {
                    uint read = GetSystemFirmwareTable(RSMB, 0, ptr, size);
                    if (read <= 8)
                        return null;
                    Marshal.Copy(ptr, buffer, 0, (int)read);
                }
                finally
                {
                    Marshal.FreeHGlobal(ptr);
                }

                // RawSMBIOSData header is 8 bytes; table data starts at offset 8
                int offset = 8;
                while (offset + 4 < buffer.Length)
                {
                    byte type = buffer[offset];
                    byte length = buffer[offset + 1];
                    if (length < 4 || offset + length > buffer.Length)
                        break;

                    // Locate double-null terminator after formatted section
                    int strStart = offset + length;
                    int pos = strStart;
                    while (pos + 1 < buffer.Length)
                    {
                        if (buffer[pos] == 0 && buffer[pos + 1] == 0)
                            break;
                        pos++;
                    }

                    if (type == tableType && length > 7)
                    {
                        // Offset 7 in both Type 1 (System) and Type 2 (BaseBoard) is Serial Number string index (1-based)
                        byte serialIndex = buffer[offset + 7];
                        if (serialIndex > 0)
                        {
                            string? serial = ReadSmbiosString(buffer, strStart, pos, serialIndex);
                            if (!string.IsNullOrWhiteSpace(serial))
                                return serial;
                        }
                    }

                    offset = pos + 2;
                    if (type == 127) // End-of-table
                        break;
                }
            }
            catch
            {
                // Ignore firmware table access issues and fall back
            }

            return null;
        }

        private static string? ReadSmbiosString(byte[] buffer, int start, int end, int oneBasedIndex)
        {
            int currentIndex = 1;
            int pos = start;
            while (pos < end)
            {
                int strEnd = pos;
                while (strEnd < end && buffer[strEnd] != 0)
                    strEnd++;

                if (currentIndex == oneBasedIndex)
                    return Encoding.ASCII.GetString(buffer, pos, strEnd - pos).Trim();

                currentIndex++;
                pos = strEnd + 1;
            }
            return null;
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern uint GetSystemFirmwareTable(
            uint firmwareTableProviderSignature,
            uint firmwareTableID,
            IntPtr pFirmwareTableBuffer,
            uint bufferSize);
    }
}
