using System;
using System.IO;
using System.Reflection;

class Program
{
    static void Main()
    {
        string sapDir = @"D:\Program Files\Computers and Structures\SAP2000 26";
        AppDomain.CurrentDomain.AssemblyResolve += (s, e) =>
        {
            string name = e.Name.Split(',')[0] + ".dll";
            string p = Path.Combine(sapDir, name);
            if (File.Exists(p)) return Assembly.LoadFrom(p);
            return null;
        };

        Assembly asm = Assembly.LoadFrom(Path.Combine(sapDir, "CSiSD.dll"));
        Console.WriteLine("Loaded CSiSD.dll! Exported types:");
        foreach (Type t in asm.GetExportedTypes())
        {
            Console.WriteLine("Type: " + t.FullName);
            foreach (MethodInfo m in t.GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.Instance | BindingFlags.DeclaredOnly))
            {
                Console.WriteLine("   " + m.Name);
            }
        }
    }
}
