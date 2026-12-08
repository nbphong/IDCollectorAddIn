using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace IDCollectorAddIn.SubFrameworks
{
    public static class Extension
    {
        private static Random rng = new Random();

        // Hàm mở rộng cho IList (dùng được cho cả Array[] và List<>)
        public static void Shuffle<T>(this IList<T> list)
        {
            int n = list.Count;
            while (n > 1)
            {
                n--;
                int k = rng.Next(n + 1);                
                (list[k], list[n]) = (list[n], list[k]);    // Cú pháp Tuple Swap (C# 7.0 trở lên)
            }
        }
    }
}
