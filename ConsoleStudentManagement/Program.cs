using System;
using System.Collections.Generic;
using System.Linq;
using System.Globalization;
using System.IO;
using System.Text.Json;
using OfficeOpenXml;
using System.Runtime.InteropServices;

namespace ConsoleStudentManagement
{
    public class Student
    {
        public string Name { get; set; }
        public string StudentId { get; set; }
    }

    public class ScoreRecord
    {
        public string StudentId { get; set; }
        public DateTime Date { get; set; }
        public int Delta { get; set; }
    }

    public class StudentManager
    {
        private List<Student> _students = new List<Student>();
        private List<ScoreRecord> _records = new List<ScoreRecord>();
        private readonly string _dataFile = "data.json";

        public void Load()
        {
            if (File.Exists(_dataFile))
            {
                try
                {
                    string json = File.ReadAllText(_dataFile);
                    var data = JsonSerializer.Deserialize<DataContainer>(json);
                    if (data != null)
                    {
                        _students = data.Students ?? new List<Student>();
                        _records = data.Records ?? new List<ScoreRecord>();
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"加载数据失败：{ex.Message}");
                }
            }
        }

        public void Save()
        {
            try
            {
                var data = new DataContainer { Students = _students, Records = _records };
                string json = JsonSerializer.Serialize(data, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(_dataFile, json);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"保存数据失败：{ex.Message}");
            }
        }

        public bool AddStudent(string name, string studentId)
        {
            if (_students.Any(s => s.StudentId == studentId))
            {
                Console.WriteLine($"学号 {studentId} 已存在。");
                return false;
            }
            if (_students.Any(s => s.Name == name))
            {
                Console.WriteLine($"姓名 {name} 已存在。");
                return false;
            }
            _students.Add(new Student { Name = name, StudentId = studentId });
            Save();
            Console.WriteLine($"学生 {name}({studentId}) 添加成功。");
            return true;
        }

        public bool DeleteStudent(string identifier)
        {
            var student = FindStudent(identifier);
            if (student == null)
            {
                Console.WriteLine($"未找到学生：{identifier}");
                return false;
            }
            _students.Remove(student);
            _records.RemoveAll(r => r.StudentId == student.StudentId);
            Save();
            Console.WriteLine($"学生 {student.Name}({student.StudentId}) 已删除。");
            return true;
        }

        public Student FindStudent(string identifier)
        {
            var byId = _students.FirstOrDefault(s => s.StudentId == identifier);
            if (byId != null) return byId;

            var byName = _students.Where(s => s.Name == identifier).ToList();
            if (byName.Count == 1) return byName[0];
            if (byName.Count > 1)
            {
                Console.WriteLine($"姓名 {identifier} 对应多个学生，请使用学号。");
                return null;
            }
            return null;
        }

        public void ListStudents()
        {
            if (!_students.Any())
            {
                Console.WriteLine("暂无学生。");
                return;
            }
            Console.WriteLine("学生列表：");
            foreach (var s in _students.OrderBy(s => s.StudentId))
            {
                Console.WriteLine($"  {s.Name}\t{s.StudentId}");
            }
        }

        public bool AddScore(DateTime date, string studentIdentifier, int delta)
        {
            var student = FindStudent(studentIdentifier);
            if (student == null) return false;

            _records.Add(new ScoreRecord
            {
                StudentId = student.StudentId,
                Date = date.Date,
                Delta = delta
            });
            Save();
            Console.WriteLine($"已为 {student.Name}({student.StudentId}) 在 {date:yyyy-MM-dd} 记录 {(delta >= 0 ? "+" : "")}{delta} 分。");
            return true;
        }

        public int? GetDailyScore(string studentIdentifier, DateTime date)
        {
            var student = FindStudent(studentIdentifier);
            if (student == null) return null;

            var total = _records
                .Where(r => r.StudentId == student.StudentId && r.Date.Date == date.Date)
                .Sum(r => r.Delta);
            return total;
        }

        public int? GetRangeTotal(string studentIdentifier, DateTime start, DateTime end)
        {
            var student = FindStudent(studentIdentifier);
            if (student == null) return null;

            var total = _records
                .Where(r => r.StudentId == student.StudentId && r.Date.Date >= start.Date && r.Date.Date <= end.Date)
                .Sum(r => r.Delta);
            return total;
        }

        public Dictionary<Student, int> GetRangeTotals(DateTime start, DateTime end)
        {
            var dict = new Dictionary<Student, int>();
            var studentDict = _students.ToDictionary(s => s.StudentId);
            var grouped = _records
                .Where(r => r.Date.Date >= start.Date && r.Date.Date <= end.Date)
                .GroupBy(r => r.StudentId)
                .Select(g => new { StudentId = g.Key, Total = g.Sum(r => r.Delta) });

            foreach (var item in grouped)
            {
                if (studentDict.TryGetValue(item.StudentId, out var student))
                {
                    dict[student] = item.Total;
                }
            }
            foreach (var student in _students)
            {
                if (!dict.ContainsKey(student))
                    dict[student] = 0;
            }
            return dict;
        }

        public void ExportToExcel(string fileName)
        {
            if (!fileName.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                fileName += ".xlsx";

            var allDates = _records.Select(r => r.Date.Date).Distinct().OrderBy(d => d).ToList();
            var allStudents = _students.OrderBy(s => s.StudentId).ToList();

            if (!allDates.Any() || !allStudents.Any())
            {
                Console.WriteLine("没有数据可导出。");
                return;
            }

            using (var package = new ExcelPackage())
            {
                var worksheet = package.Workbook.Worksheets.Add("ScoreSheet");

                for (int col = 0; col < allStudents.Count; col++)
                {
                    var student = allStudents[col];
                    worksheet.Cells[1, col + 2].Value = $"{student.Name}({student.StudentId})";
                }
                worksheet.Cells[1, 1].Value = "日期";

                for (int row = 0; row < allDates.Count; row++)
                {
                    var date = allDates[row];
                    worksheet.Cells[row + 2, 1].Value = date.ToString("yyyy-MM-dd");
                    worksheet.Cells[row + 2, 1].Style.Numberformat.Format = "yyyy-mm-dd";

                    for (int col = 0; col < allStudents.Count; col++)
                    {
                        var student = allStudents[col];
                        int total = _records
                            .Where(r => r.StudentId == student.StudentId && r.Date.Date == date)
                            .Sum(r => r.Delta);
                        worksheet.Cells[row + 2, col + 2].Value = total;
                    }
                }

                worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();

                FileInfo fi = new FileInfo(fileName);
                package.SaveAs(fi);
                Console.WriteLine($"已导出到 {fi.FullName}");
            }
        }

        private class DataContainer
        {
            public List<Student> Students { get; set; }
            public List<ScoreRecord> Records { get; set; }
        }
    }

    public class CommandProcessor
    {
        private readonly StudentManager _manager;

        public CommandProcessor(StudentManager manager)
        {
            _manager = manager;
        }

        public void Process(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return;

            var parts = input.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) return;

            string command = parts[0].ToLower();

            try
            {
                switch (command)
                {
                    case "useradd":
                        if (parts.Length != 3)
                        {
                            Console.WriteLine("用法：useradd <姓名> <学号>");
                            return;
                        }
                        _manager.AddStudent(parts[1], parts[2]);
                        break;

                    case "userdel":
                        if (parts.Length != 2)
                        {
                            Console.WriteLine("用法：userdel <姓名或学号>");
                            return;
                        }
                        _manager.DeleteStudent(parts[1]);
                        break;

                    case "ls":
                        _manager.ListStudents();
                        break;

                    case "score":
                        if (parts.Length != 4)
                        {
                            Console.WriteLine("用法：score <日期> <姓名或学号> <分数>");
                            return;
                        }
                        DateTime date;
                        if (!TryParseDate(parts[1], out date))
                        {
                            Console.WriteLine("日期格式错误，应为 yyyy-MM-dd");
                            return;
                        }
                        if (!int.TryParse(parts[3], out int delta))
                        {
                            Console.WriteLine("分数必须为整数（如 +5 或 -3）");
                            return;
                        }
                        _manager.AddScore(date, parts[2], delta);
                        break;

                    case "getscore":
                        if (parts.Length != 3)
                        {
                            Console.WriteLine("用法：getscore <日期> <姓名或学号>");
                            return;
                        }
                        if (!TryParseDate(parts[1], out date))
                        {
                            Console.WriteLine("日期格式错误");
                            return;
                        }
                        var total = _manager.GetDailyScore(parts[2], date);
                        if (total.HasValue)
                        {
                            var student = _manager.FindStudent(parts[2]);
                            Console.WriteLine($"{student.Name}({student.StudentId}) 在 {date:yyyy-MM-dd} 的总分：{total.Value}");
                        }
                        break;

                    case "sumscore":
                        if (parts.Length != 4)
                        {
                            Console.WriteLine("用法：sumscore <姓名或学号> <开始日期> <结束日期>");
                            return;
                        }
                        if (!TryParseDate(parts[2], out DateTime start) || !TryParseDate(parts[3], out DateTime end))
                        {
                            Console.WriteLine("日期格式错误");
                            return;
                        }
                        var rangeTotal = _manager.GetRangeTotal(parts[1], start, end);
                        if (rangeTotal.HasValue)
                        {
                            var student = _manager.FindStudent(parts[1]);
                            Console.WriteLine($"{student.Name}({student.StudentId}) 在 {start:yyyy-MM-dd} 至 {end:yyyy-MM-dd} 的总分：{rangeTotal.Value}");
                        }
                        break;

                    case "top":
                        ProcessTopBottom(parts, true);
                        break;

                    case "bottom":
                        ProcessTopBottom(parts, false);
                        break;

                    case "rank":
                        if (parts.Length != 3)
                        {
                            Console.WriteLine("用法：rank <开始日期> <结束日期>");
                            return;
                        }
                        if (!TryParseDate(parts[1], out start) || !TryParseDate(parts[2], out end))
                        {
                            Console.WriteLine("日期格式错误");
                            return;
                        }
                        var rankDict = _manager.GetRangeTotals(start, end);
                        var rankList = rankDict.OrderByDescending(kv => kv.Value).ToList();
                        Console.WriteLine($"排名（{start:yyyy-MM-dd} 至 {end:yyyy-MM-dd}）：");
                        int rank = 1;
                        foreach (var item in rankList)
                        {
                            Console.WriteLine($"{rank++}. {item.Key.Name}({item.Key.StudentId}) : {item.Value}");
                        }
                        break;

                    case "export":
                        if (parts.Length != 2)
                        {
                            Console.WriteLine("用法：export <文件名>");
                            return;
                        }
                        _manager.ExportToExcel(parts[1]);
                        break;

                    case "help":
                        ShowHelp();
                        break;

                    case "exit":
                    case "quit":
                        Environment.Exit(0);
                        break;

                    default:
                        Console.WriteLine($"未知命令：{command}，输入 help 查看帮助。");
                        break;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"执行命令时出错：{ex.Message}");
            }
        }

        private void ProcessTopBottom(string[] parts, bool isTop)
        {
            string cmdName = isTop ? "top" : "bottom";
            int n = 1;
            DateTime start, end;

            if (parts.Length == 5 && parts[3] == "-n" && int.TryParse(parts[4], out n))
            {
                if (!TryParseDate(parts[1], out start) || !TryParseDate(parts[2], out end))
                {
                    Console.WriteLine("日期格式错误");
                    return;
                }
            }
            else if (parts.Length == 3)
            {
                if (!TryParseDate(parts[1], out start) || !TryParseDate(parts[2], out end))
                {
                    Console.WriteLine("日期格式错误");
                    return;
                }
            }
            else
            {
                Console.WriteLine($"用法：{cmdName} <开始日期> <结束日期> [-n N]");
                return;
            }

            var totals = _manager.GetRangeTotals(start, end);
            var sorted = isTop
                ? totals.OrderByDescending(kv => kv.Value).ThenBy(kv => kv.Key.StudentId).ToList()
                : totals.OrderBy(kv => kv.Value).ThenBy(kv => kv.Key.StudentId).ToList();

            int count = Math.Min(n, sorted.Count);
            if (count == 0)
            {
                Console.WriteLine("没有数据。");
                return;
            }

            Console.WriteLine(isTop ? $"总分最高的{count}名学生：" : $"总分最低的{count}名学生：");
            for (int i = 0; i < count; i++)
            {
                var item = sorted[i];
                Console.WriteLine($"  {i + 1}. {item.Key.Name}({item.Key.StudentId}) : {item.Value}");
            }
        }

        private bool TryParseDate(string input, out DateTime date)
        {
            return DateTime.TryParseExact(input, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out date);
        }

        private void ShowHelp()
        {
            Console.WriteLine(@"
  可用命令：
  useradd <姓名> <学号>                    添加学生
  userdel <姓名或学号>                      删除学生
  ls                                        列出所有学生
  score <日期> <姓名或学号> <分数>          记录分数（分数如 +5 或 -3）
  getscore <日期> <姓名或学号>              查询某天总分
  sumscore <姓名或学号> <开始> <结束>       查询日期范围内总分
  top <开始> <结束> [-n N]                  查询日期范围内总分最高的N名学生（默认N=1）
  bottom <开始> <结束> [-n N]                查询日期范围内总分最低的N名学生
  rank <开始> <结束>                         显示日期范围内所有学生的总分排名
  export <文件名>                            导出数据到Excel文件
  help                                       显示本帮助
  exit                                       退出程序

日期格式：yyyy-MM-dd，例如 2025-10-03
");
        }
    }

    class Program
    {
        // 控制台事件处理相关
        private enum CtrlTypes
        {
            CTRL_C_EVENT = 0,
            CTRL_BREAK_EVENT = 1,
            CTRL_CLOSE_EVENT = 2,
            CTRL_LOGOFF_EVENT = 5,
            CTRL_SHUTDOWN_EVENT = 6
        }

        private delegate bool HandlerRoutine(CtrlTypes CtrlType);

        [DllImport("Kernel32")]
        private static extern bool SetConsoleCtrlHandler(HandlerRoutine Handler, bool Add);

        private static bool ConsoleCtrlHandler(CtrlTypes ctrlType)
        {
            if (ctrlType == CtrlTypes.CTRL_CLOSE_EVENT)
            {
                Console.WriteLine("\n请使用 exit 命令退出程序，数据已自动保存。");
                // 返回 true 表示已处理，系统可能仍会终止进程，但数据已保存
                return true;
            }
            return false;
        }


        static void Main(string[] args)
        {
            // 设置 EPPlus 许可证
            ExcelPackage.License.SetNonCommercialPersonal("Cook");

            var manager = new StudentManager();
            manager.Load();

            var processor = new CommandProcessor(manager);

            Console.WriteLine("学生计分系统已启动，输入 help 查看帮助。");

            while (true)
            {
                Console.Write("> ");
                string input = Console.ReadLine();
                if (input == null) continue;
                processor.Process(input.Trim());
            }
        }
    }
}