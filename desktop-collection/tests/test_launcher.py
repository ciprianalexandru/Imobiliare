import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]


class LauncherTests(unittest.TestCase):
    def test_parse_runs_without_html_viewer(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            shutil.copyfile(ROOT / "property_viewer.ps1", root / "property_viewer.ps1")
            parsing = root / "ReadData" / "parsing"
            parsing.mkdir(parents=True)
            shutil.copyfile(ROOT / "ReadData" / "parsing" / "run.ps1", parsing / "run.ps1")
            data = root / "Data_files"
            data.mkdir()
            (data / "input.txt").write_text("https://example.test/search\n", encoding="utf-8")
            (parsing / "extract_child_links.py").write_text("print('extraction step')\n", encoding="utf-8")
            (parsing / "parse_child_links.py").write_text("print('parsing step')\n", encoding="utf-8")
            result = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-File",
                 str(root / "property_viewer.ps1"), "-Parse"],
                cwd=root, capture_output=True, text=True, timeout=30,
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
            self.assertIn("extraction step", result.stdout)
            self.assertIn("parsing step", result.stdout)
            self.assertLess(result.stdout.index("extraction step"), result.stdout.index("parsing step"))
            self.assertIn("Collection and parsing complete.", result.stdout)

    def test_launcher_starts_both_desktop_apps(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary)
            shutil.copyfile(ROOT / "property_viewer.ps1", root / "property_viewer.ps1")
            for name in (
                r"desktop-link-viewer\.venv\Scripts\python.exe",
                r"desktop-link-viewer\app.py",
                r"desktop-link-viewer\start.ps1",
                r"desktop-collection\.venv\Scripts\python.exe",
                r"desktop-collection\app.py",
            ):
                path = root / name
                path.parent.mkdir(parents=True, exist_ok=True)
                path.touch()
            collection = root / "ReadData" / "parsing" / "run.ps1"
            collection.parent.mkdir(parents=True)
            collection.write_text("$global:collected = $true\n", encoding="utf-8")
            viewer = root / "viewer" / "run.ps1"
            viewer.parent.mkdir()
            viewer.write_text("param([switch]$OpenBrowser)\n$global:viewer = $OpenBrowser\n",
                              encoding="utf-8")
            script = r"""
                $ErrorActionPreference = 'Stop'
                $global:launched = @()
                $global:collected = $false
                $global:viewer = $false
                function Start-Process {
                    param($FilePath, $ArgumentList, $WorkingDirectory, [switch]$PassThru)
                    $global:launched += [pscustomobject]@{
                        Path = $FilePath; Arguments = $ArgumentList; Directory = $WorkingDirectory
                    }
                    $process = [pscustomobject]@{ ExitCode = 0 }
                    $process | Add-Member -MemberType ScriptMethod -Name WaitForExit -Value {
                        param($milliseconds) return $false
                    }
                    return $process
                }
                & '.\property_viewer.ps1'
                if ($global:collected -or $global:viewer -or $global:launched.Count -ne 2) {
                    throw 'Expected only the two desktop apps.'
                }
                if ($global:launched[0].Arguments -notmatch 'desktop-link-viewer' -or
                    $global:launched[1].Path -notmatch 'desktop-collection' -or
                    $global:launched[1].Arguments -notmatch 'app\.py') {
                    throw 'Unexpected desktop application launch arguments.'
                }
            """
            result = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", script],
                cwd=root, capture_output=True, text=True, timeout=30,
            )
            self.assertEqual(result.returncode, 0, result.stdout + result.stderr)


if __name__ == "__main__":
    unittest.main()
