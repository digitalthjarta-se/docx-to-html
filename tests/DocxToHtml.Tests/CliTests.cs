using System.Diagnostics;
using System.IO.Compression;
using static DocxToHtml.Tests.Docx;

namespace DocxToHtml.Tests;

public class CliTests
{
    [Fact]
    public void CliConvertsPackageAndSeparatesDiagnostics()
    {
        string directory = Path.Combine(Path.GetTempPath(), "docx-to-html-cli-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            string input = Path.Combine(directory, "input.docx");
            using (var package = Package(Wrap(P("1. One") + P("2. Two")))) File.WriteAllBytes(input, package.ToArray());
            var root = new DirectoryInfo(AppContext.BaseDirectory);
            while (root is not null && !File.Exists(Path.Combine(root.FullName, "DocxToHtml.slnx"))) root = root.Parent;
            Assert.NotNull(root);
            var configuration = new DirectoryInfo(AppContext.BaseDirectory).Parent!.Name;
            var dll = Path.Combine(root.FullName, "src", "DocxToHtml.Cli", "bin", configuration, "net10.0", "DocxToHtml.Cli.dll");
            var start = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--mode", "inline", "--stdout" }) start.ArgumentList.Add(arg);
            using var process = Process.Start(start)!;
            var html = process.StandardOutput.ReadToEnd();
            var errors = process.StandardError.ReadToEnd();
            process.WaitForExit();
            Assert.Equal(0, process.ExitCode);
            Assert.Equal(2, Html(html).QuerySelectorAll("ol li").Length);
            Assert.Contains("LIST_INFERRED", errors);
            Assert.DoesNotContain("LIST_INFERRED", html);

            var output = Path.Combine(directory, "out.zip");
            var report = Path.Combine(directory, "report.json");
            var zipStart = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--mode", "zip", "--output", output, "--report", report, "--full-document", "--title", "Test" }) zipStart.ArgumentList.Add(arg);
            using var zipProcess = Process.Start(zipStart)!;
            Assert.Equal("", zipProcess.StandardOutput.ReadToEnd());
            _ = zipProcess.StandardError.ReadToEnd();
            zipProcess.WaitForExit();
            Assert.Equal(0, zipProcess.ExitCode);
            using var archive = ZipFile.OpenRead(output);
            using var reader = new StreamReader(archive.GetEntry("index.html")!.Open());
            Assert.Contains("<title>Test</title>", reader.ReadToEnd());
            Assert.Contains("LIST_INFERRED", File.ReadAllText(report));

            var fileOutput = Path.Combine(directory, "out.html");
            var fileStart = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--output", fileOutput }) fileStart.ArgumentList.Add(arg);
            using var fileProcess = Process.Start(fileStart)!;
            Assert.Equal("", fileProcess.StandardOutput.ReadToEnd());
            _ = fileProcess.StandardError.ReadToEnd();
            fileProcess.WaitForExit();
            Assert.Equal(0, fileProcess.ExitCode);
            Assert.Equal(2, Html(File.ReadAllText(fileOutput)).QuerySelectorAll("ol li").Length);

            var failure = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--output", fileOutput }) failure.ArgumentList.Add(arg);
            using var failedProcess = Process.Start(failure)!;
            Assert.Equal("", failedProcess.StandardOutput.ReadToEnd());
            Assert.Contains("already exists", failedProcess.StandardError.ReadToEnd());
            failedProcess.WaitForExit();
            Assert.Equal(1, failedProcess.ExitCode);

            var map = Path.Combine(directory, "classes.json");
            File.WriteAllText(map, "{\"Normal\": \"body\"}");
            var classStart = new ProcessStartInfo("dotnet") { RedirectStandardOutput = true, RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--mode", "inline", "--stdout", "--style-classes", map }) classStart.ArgumentList.Add(arg);
            using var classProcess = Process.Start(classStart)!;
            _ = classProcess.StandardOutput.ReadToEnd();
            var classErrors = classProcess.StandardError.ReadToEnd();
            classProcess.WaitForExit();
            Assert.Equal(0, classProcess.ExitCode);
            Assert.Contains("STYLE_CLASS_UNMATCHED", classErrors);

            File.WriteAllText(map, "not json");
            var badMap = new ProcessStartInfo("dotnet") { RedirectStandardError = true };
            foreach (var arg in new[] { dll, input, "--mode", "inline", "--stdout", "--style-classes", map }) badMap.ArgumentList.Add(arg);
            using var badMapProcess = Process.Start(badMap)!;
            Assert.Contains("Style class map", badMapProcess.StandardError.ReadToEnd());
            badMapProcess.WaitForExit();
            Assert.Equal(2, badMapProcess.ExitCode);

            var invalid = new ProcessStartInfo("dotnet") { RedirectStandardError = true };
            invalid.ArgumentList.Add(dll);
            using var invalidProcess = Process.Start(invalid)!;
            _ = invalidProcess.StandardError.ReadToEnd();
            invalidProcess.WaitForExit();
            Assert.Equal(2, invalidProcess.ExitCode);
        }
        finally { Directory.Delete(directory, true); }
    }
}
