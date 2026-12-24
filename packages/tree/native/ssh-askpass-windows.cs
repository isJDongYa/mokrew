/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
using System;
using System.Diagnostics;

internal static class SshAskpass
{
    private static int Main(string[] args)
    {
        var program = Environment.GetEnvironmentVariable("MOKREW_SSH_ASKPASS_PROGRAM");
        var cli = Environment.GetEnvironmentVariable("MOKREW_SSH_ASKPASS_CLI");
        if (String.IsNullOrEmpty(program) || String.IsNullOrEmpty(cli) || cli.Contains("\"") || args.Length != 1)
            return 1;

        try
        {
            // OpenSSH invokes an executable directly and reads the answer from its stdout.
            var start = new ProcessStartInfo(program, "\"" + cli + "\" --ssh-askpass");
            start.UseShellExecute = false;
            start.CreateNoWindow = true;
            start.RedirectStandardOutput = true;
            start.EnvironmentVariables["ELECTRON_RUN_AS_NODE"] = "1";
            start.EnvironmentVariables["MOKREW_SSH_ASKPASS_TEXT"] = args[0];
            using (var child = Process.Start(start))
            {
                child.StandardOutput.BaseStream.CopyTo(Console.OpenStandardOutput());
                child.WaitForExit();
                return child.ExitCode;
            }
        }
        catch (System.IO.IOException) { return 1; }
        catch (System.ComponentModel.Win32Exception) { return 1; }
    }
}
