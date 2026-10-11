using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

namespace SAP2000DeflectionLauncher
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string scriptPath = Path.Combine(baseDir, "main.py");

                if (!File.Exists(scriptPath))
                {
                    MessageBox.Show(
                        "未找到主程序脚本 main.py，请确保文件位于工具目录中！\n路径: " + scriptPath,
                        "SAP2000 挠度截图工具",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error
                    );
                    return;
                }

                // 优先使用明确安装了所有依赖的 Python 3.14
                string pythonExe = @"C:\Users\35345\AppData\Local\Programs\Python\Python314\python.exe";
                if (!File.Exists(pythonExe))
                {
                    pythonExe = "python.exe";
                }

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = pythonExe;
                psi.Arguments = string.Format("\"{0}\"", scriptPath);
                psi.WorkingDirectory = baseDir;
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;

                // 显式注入 Python 模块搜索路径
                string pythonLib = @"C:\Users\35345\AppData\Local\Programs\Python\Python314\Lib\site-packages";
                if (Directory.Exists(pythonLib))
                {
                    psi.EnvironmentVariables["PYTHONPATH"] = pythonLib;
                }

                Process.Start(psi);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "启动 SAP2000 挠度截图工具失败: \n" + ex.Message,
                    "启动错误",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
        }
    }
}
