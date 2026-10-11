using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using CSiAPIv1;

internal static class PluginLauncher
{
    public static void Launch(ref cSapModel SapModel, ref cPluginCallback ISapPlugin)
    {
        try
        {
            string dllPath = System.Reflection.Assembly.GetExecutingAssembly().Location;
            string baseDir = Path.GetDirectoryName(dllPath);
            string exePath = Path.Combine(baseDir, "SAP2000挠度截图工具.exe");
            string scriptPath = Path.Combine(baseDir, "main.py");

            string explicitPython = @"C:\Users\35345\AppData\Local\Programs\Python\Python314\python.exe";

            if (SapModel != null)
            {
                try
                {
                    string modelFile = SapModel.GetModelFilename();
                    int numFrames = 0;
                    string[] frameNames = null;
                    SapModel.FrameObj.GetNameList(ref numFrames, ref frameNames);

                    int numSel = 0;
                    int[] selTypes = null;
                    string[] selNames = null;
                    SapModel.SelectObj.GetSelected(ref numSel, ref selTypes, ref selNames);

                    System.Text.StringBuilder sb = new System.Text.StringBuilder();
                    sb.Append("{\n");
                    sb.AppendFormat("  \"model_file\": \"{0}\",\n", (modelFile ?? "").Replace("\\", "\\\\"));
                    sb.AppendFormat("  \"total_frames\": {0},\n", numFrames);
                    sb.Append("  \"selected_frames\": [");
                    if (selNames != null)
                    {
                        System.Collections.Generic.List<string> selFrames = new System.Collections.Generic.List<string>();
                        for (int i = 0; i < selNames.Length; i++)
                        {
                            if (selTypes[i] == 2)
                            {
                                selFrames.Add("\"" + selNames[i] + "\"");
                            }
                        }
                        sb.Append(string.Join(", ", selFrames.ToArray()));
                    }
                    sb.Append("]\n");
                    sb.Append("}\n");
                    File.WriteAllText(Path.Combine(baseDir, "sap2000_model_data.json"), sb.ToString(), System.Text.Encoding.UTF8);
                }
                catch {}
            }

            if (File.Exists(exePath))
            {
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = exePath;
                psi.WorkingDirectory = baseDir;
                psi.UseShellExecute = true;
                Process.Start(psi);
            }
            else if (File.Exists(scriptPath))
            {
                string pyExe = File.Exists(explicitPython) ? explicitPython : "python.exe";
                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = pyExe;
                psi.Arguments = string.Format("\"{0}\"", scriptPath);
                psi.WorkingDirectory = baseDir;
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;

                string pythonLib = @"C:\Users\35345\AppData\Local\Programs\Python\Python314\Lib\site-packages";
                if (Directory.Exists(pythonLib))
                {
                    psi.EnvironmentVariables["PYTHONPATH"] = pythonLib;
                }

                Process.Start(psi);
            }
            else
            {
                MessageBox.Show(
                    "未找到挠度截图工具程序！\n目录: " + baseDir,
                    "SAP2000 挠度截图插件",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
                if (ISapPlugin != null) ISapPlugin.Finish(1);
                return;
            }

            if (ISapPlugin != null)
            {
                ISapPlugin.Finish(0);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                "启动挠度截图工具失败: \n" + ex.Message,
                "插件启动错误",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error
            );
            if (ISapPlugin != null) ISapPlugin.Finish(1);
        }
    }
}

// 1. 无命名空间根类 cPlugin
public class cPlugin : cPluginContract
{
    public void Main(ref cSapModel SapModel, ref cPluginCallback ISapPlugin)
    {
        PluginLauncher.Launch(ref SapModel, ref ISapPlugin);
    }

    public int Info(ref string Text)
    {
        Text = "SAP2000 挠度截图与OCR提取工具 v1.0";
        return 0;
    }
}

// 2. 匹配插件名称: 挠度截图工具
namespace 挠度截图工具
{
    public class cPlugin : cPluginContract
    {
        public void Main(ref cSapModel SapModel, ref cPluginCallback ISapPlugin)
        {
            PluginLauncher.Launch(ref SapModel, ref ISapPlugin);
        }

        public int Info(ref string Text)
        {
            Text = "SAP2000 挠度截图与OCR提取工具 v1.0";
            return 0;
        }
    }
}

// 3. 匹配插件名称: SAP2000DeflectionPlugin
namespace SAP2000DeflectionPlugin
{
    public class cPlugin : cPluginContract
    {
        public void Main(ref cSapModel SapModel, ref cPluginCallback ISapPlugin)
        {
            PluginLauncher.Launch(ref SapModel, ref ISapPlugin);
        }

        public int Info(ref string Text)
        {
            Text = "SAP2000 挠度截图与OCR提取工具 v1.0";
            return 0;
        }
    }
}

// 4. 匹配插件名称: DeflectionTool
namespace DeflectionTool
{
    public class cPlugin : cPluginContract
    {
        public void Main(ref cSapModel SapModel, ref cPluginCallback ISapPlugin)
        {
            PluginLauncher.Launch(ref SapModel, ref ISapPlugin);
        }

        public int Info(ref string Text)
        {
            Text = "SAP2000 挠度截图与OCR提取工具 v1.0";
            return 0;
        }
    }
}
