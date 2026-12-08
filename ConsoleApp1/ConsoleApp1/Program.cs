using ClosedXML.Excel;
using System;

namespace ConsoleApp1
{
    class Program
    {
        static void Main(string[] args) { 
            Console.Write("Adja meg a fájl nevét!: ");
            var fajlnev = Console.ReadLine();
            Console.Write("Adja meg az órabért (xx/óra): ");
            int oraber = int.Parse(Console.ReadLine());

        }
    }
}
