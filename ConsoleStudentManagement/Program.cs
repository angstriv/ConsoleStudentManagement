using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using OfficeOpenXml;

namespace StudentScoreSystem
{
    // 学生实体
    public class Student
    {
        [JsonPropertyName("id")]
        public string Id { get; set; }          // 学号
        [JsonPropertyName("name")]
        public string Name { get; set; }        // 姓名
    }

    // 分数记录（每天每个学生只有一条记录，存储当天总分）
    public class ScoreRecord
    {
        [JsonPropertyName("date")]
        public DateTime Date { get; set; }
        [JsonPropertyName("studentId")]
        public string StudentId { get; set; }
        [JsonPropertyName("totalScore")]
        public decimal TotalScore { get; set; }
    }

    // 数据管理类：负责内存数据、JSON 读写、实时保存
    public class DataManager
    {
        private const string StudentsFile = "students.json";
        private const string ScoresFile = "scores.json";

        public List<Student> Students { get; private set; }
        public List<ScoreRecord> Scores { get; private set; }

        public DataManager()
        {
            Load();
        }

        // 加载 JSON 文件，若不存在则初始化空列表
        private void Load()
        {
            Students = LoadFromFile<List<Student>>(StudentsFile) ?? new List<Student>();
            Scores = LoadFromFile<List<ScoreRecord>>(ScoresFile) ?? new List<ScoreRecord>();
        }

        // 通用 JSON 加载
        private T LoadFromFile<T>(string filePath) where T : class
        {
            if (!File.Exists(filePath)) return null;
            try
            {
                var json = File.ReadAllText(filePath);
                return JsonSerializer.Deserialize<T>(json);
            }
            catch
            {
                return null;
            }
        }

        // 实时保存学生数据
        public void SaveStudents()
        {
            var json = JsonSerializer.Serialize(Students, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(StudentsFile, json);
        }

        // 实时保存分数数据
        public void SaveScores()
        {
            var json = JsonSerializer.Serialize(Scores, new JsonSerializerOptions { WriteIndented = true });
            File.WriteAllText(ScoresFile, json);
        }

        // 通过学号或姓名查找学生，返回学生对象（如未找到则返回 null）
        public Student FindStudent(string identifier)
        {
            return Students.FirstOrDefault(s => s.Id == identifier || s.Name == identifier);
        }

        // 添加学生（检查学号唯一性）
        public bool AddStudent(string name, string id)
        {
            if (Students.Any(s => s.Id == id))
            {
                Console.WriteLine($"错误：学号 {id} 已存在。");
                return false;
            }
            Students.Add(new Student { Name = name, Id = id });
            SaveStudents();
            Console.WriteLine($"成功添加学生：{name} ({id})");
            return true;
        }

        // 删除学生及其所有分数记录
        public bool DeleteStudent(string identifier)
        {
            var student = FindStudent(identifier);
            if (student == null)
            {
                Console.WriteLine($"错误：未找到学生 {identifier}");
                return false;
            }
            Students.Remove(student);
            Scores.RemoveAll(s => s.StudentId == student.Id);
            SaveStudents();
            SaveScores();
            Console.WriteLine($"成功删除学生：{student.Name} ({student.Id})，并清除相关分数记录。");
            return true;
        }

        // 为指定学生在指定日期增减分数（分数可正可负）
        public void AddScore(DateTime date, string studentIdentifier, decimal delta)
        {
            var student = FindStudent(studentIdentifier);
            if (student == null)
            {
                Console.WriteLine($"错误：未找到学生 {studentIdentifier}");
                return;
            }

            var record = Scores.FirstOrDefault(s => s.Date == date && s.StudentId == student.Id);
            if (record == null)
            {
                record = new ScoreRecord { Date = date, StudentId = student.Id, TotalScore = 0 };
                Scores.Add(record);
            }
            record.TotalScore += delta;
            SaveScores();
            Console.WriteLine($"成功为 {student.Name} ({student.Id}) 在 {date:yyyy-MM-dd} 增减 {delta} 分，当日总分：{record.TotalScore}");
        }

        // 查询某学生某天的总分
        public decimal? QueryScoreByDate(string studentIdentifier, DateTime date)
        {
            var student = FindStudent(studentIdentifier);
            if (student == null)
            {
                Console.WriteLine($"错误：未找到学生 {studentIdentifier}");
                return null;
            }
            var record = Scores.FirstOrDefault(s => s.Date == date && s.StudentId == student.Id);
            return record?.TotalScore ?? 0;
        }

        // 查询某学生在某段时间内的总分
        public decimal? QueryScoreRange(string studentIdentifier, DateTime startDate, DateTime endDate)
        {
            var student = FindStudent(studentIdentifier);
            if (student == null)
            {
                Console.WriteLine($"错误：未找到学生 {studentIdentifier}");
                return null;
            }
            var total = Scores.Where(s => s.StudentId == student.Id && s.Date >= startDate && s.Date <= endDate)
                              .Sum(s => s.TotalScore);
            return total;
        }

        // 查询某段时间内分数最高的前 n 名学生（返回学生和总分）
        public List<(Student Student, decimal TotalScore)> GetTopN(DateTime startDate, DateTime endDate, int n)
        {
            var scores = Scores.Where(s => s.Date >= startDate && s.Date <= endDate)
                               .GroupBy(s => s.StudentId)
                               .Select(g => new
                               {
                                   StudentId = g.Key,
                                   TotalScore = g.Sum(s => s.TotalScore)
                               })
                               .OrderByDescending(x => x.TotalScore)
                               .Take(n)
                               .ToList();

            var result = new List<(Student, decimal)>();
            foreach (var item in scores)
            {
                var student = Students.FirstOrDefault(s => s.Id == item.StudentId);
                if (student != null)
                    result.Add((student, item.TotalScore));
            }
            return result;
        }

        // 查询某段时间内分数最低的后 n 名学生（返回学生和总分）
        public List<(Student Student, decimal TotalScore)> GetBottomN(DateTime startDate, DateTime endDate, int n)
        {
            var scores = Scores.Where(s => s.Date >= startDate && s.Date <= endDate)
                               .GroupBy(s => s.StudentId)
                               .Select(g => new
                               {
                                   StudentId = g.Key,
                                   TotalScore = g.Sum(s => s.TotalScore)
                               })
                               .OrderBy(x => x.TotalScore)
                               .Take(n)
                               .ToList();

            var result = new List<(Student, decimal)>();
            foreach (var item in scores)
            {
                var student = Students.FirstOrDefault(s => s.Id == item.StudentId);
                if (student != null)
                    result.Add((student, item.TotalScore));
            }
            return result;
        }

        // 导出 Excel 文件
        public void ExportToExcel(string filePath)
        {
            // 收集所有出现的日期，排序
            var allDates = Scores.Select(s => s.Date).Distinct().OrderBy(d => d).ToList();
            if (allDates.Count == 0)
            {
                Console.WriteLine("没有分数数据，无法导出。");
                return;
            }

            // 学生按学号排序
            var sortedStudents = Students.OrderBy(s => s.Id).ToList();

            using var package = new ExcelPackage();
            var worksheet = package.Workbook.Worksheets.Add("Scores");

            // 设置标题行（横坐标）：第 2 列开始依次为 "姓名(学号)"
            worksheet.Cells[1, 1].Value = "日期";
            for (int i = 0; i < sortedStudents.Count; i++)
            {
                var student = sortedStudents[i];
                worksheet.Cells[1, i + 2].Value = $"{student.Name}({student.Id})";
            }

            // 填充数据
            for (int i = 0; i < allDates.Count; i++)
            {
                var date = allDates[i];
                worksheet.Cells[i + 2, 1].Value = date.ToString("yyyy-MM-dd");
                for (int j = 0; j < sortedStudents.Count; j++)
                {
                    var student = sortedStudents[j];
                    var record = Scores.FirstOrDefault(s => s.Date == date && s.StudentId == student.Id);
                    worksheet.Cells[i + 2, j + 2].Value = record?.TotalScore ?? 0;
                }
            }

            // 自动调整列宽
            worksheet.Cells[worksheet.Dimension.Address].AutoFitColumns();

            // 保存文件
            File.WriteAllBytes(filePath, package.GetAsByteArray());
            Console.WriteLine($"成功导出 Excel 文件：{filePath}");
        }

        // 获取统计信息
        public void ShowStats()
        {
            Console.WriteLine($"学生总数：{Students.Count}");
            Console.WriteLine($"分数记录总数：{Scores.Count}");
            var totalScore = Scores.Sum(s => s.TotalScore);
            Console.WriteLine($"全体学生累计总分：{totalScore}");
            if (Students.Any())
            {
                Console.WriteLine($"平均每人得分：{totalScore / Students.Count}");
            }
        }

        // 备份数据文件
        public void Backup()
        {
            string backupDir = "backup";
            if (!Directory.Exists(backupDir))
                Directory.CreateDirectory(backupDir);

            string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
            string studentsBackup = Path.Combine(backupDir, $"students_{timestamp}.json");
            string scoresBackup = Path.Combine(backupDir, $"scores_{timestamp}.json");

            if (File.Exists(StudentsFile))
                File.Copy(StudentsFile, studentsBackup, true);
            if (File.Exists(ScoresFile))
                File.Copy(ScoresFile, scoresBackup, true);

            Console.WriteLine($"备份完成：{studentsBackup}，{scoresBackup}");
        }
    }

    // 命令处理类（封装命令解析和执行）
    public class CommandHandler
    {
        private readonly DataManager _data;

        public CommandHandler(DataManager data)
        {
            _data = data;
        }

        // 主入口：解析用户输入并执行对应操作
        public void Execute(string input)
        {
            var parts = input.Trim().Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 0) return;

            var command = parts[0].ToLower();

            switch (command)
            {
                case "addscore":
                    AddScore(parts);
                    break;
                case "queryscore":
                    QueryScore(parts);
                    break;
                case "queryrange":
                    QueryRange(parts);
                    break;
                case "querytop":
                    QueryTop(parts);
                    break;
                case "querybottom":
                    QueryBottom(parts);
                    break;
                case "querymax":
                    QueryMax(parts);
                    break;
                case "querymin":
                    QueryMin(parts);
                    break;
                case "useradd":
                    UserAdd(parts);
                    break;
                case "userdel":
                    UserDel(parts);
                    break;
                case "ls":
                    ListStudents();
                    break;
                case "export":
                    Export(parts);
                    break;
                case "clear":
                    Console.Clear();
                    break;
                case "stats":
                    _data.ShowStats();
                    break;
                case "backup":
                    _data.Backup();
                    break;
                case "help":
                    ShowHelp();
                    break;
                case "exit":
                    Environment.Exit(0);
                    break;
                default:
                    Console.WriteLine($"未知命令: {command}，输入 help 查看帮助。");
                    break;
            }
        }

        // 加减分命令: addscore <日期> <学号/姓名> <分数>
        private void AddScore(string[] parts)
        {
            if (parts.Length != 4)
            {
                Console.WriteLine("用法: addscore <日期> <学号/姓名> <分数>");
                Console.WriteLine("示例: addscore 2025-10-03 2024001 +0.5");
                Console.WriteLine("      addscore 2025-10-03 张三 -0.3");
                return;
            }

            if (!DateTime.TryParseExact(parts[1], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime date))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd，例如 2025-10-03");
                return;
            }

            var identifier = parts[2];
            if (!decimal.TryParse(parts[3], out decimal delta))
            {
                Console.WriteLine("错误：分数必须为数字，如 +0.5 或 -0.3");
                return;
            }

            _data.AddScore(date, identifier, delta);
        }

        // 查询某天分数: queryscore <学号/姓名> <日期>
        private void QueryScore(string[] parts)
        {
            if (parts.Length != 3)
            {
                Console.WriteLine("用法: queryscore <学号/姓名> <日期>");
                return;
            }
            if (!DateTime.TryParseExact(parts[2], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime date))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd");
                return;
            }
            var score = _data.QueryScoreByDate(parts[1], date);
            if (score.HasValue)
                Console.WriteLine($"学生 {parts[1]} 在 {date:yyyy-MM-dd} 的总分：{score.Value}");
        }

        // 查询范围总分: queryrange <学号/姓名> <开始日期> <结束日期>
        private void QueryRange(string[] parts)
        {
            if (parts.Length != 4)
            {
                Console.WriteLine("用法: queryrange <学号/姓名> <开始日期> <结束日期>");
                return;
            }
            if (!DateTime.TryParseExact(parts[2], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime start) ||
                !DateTime.TryParseExact(parts[3], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime end))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd");
                return;
            }
            var total = _data.QueryScoreRange(parts[1], start, end);
            if (total.HasValue)
                Console.WriteLine($"学生 {parts[1]} 在 {start:yyyy-MM-dd} 至 {end:yyyy-MM-dd} 的总分：{total.Value}");
        }

        // 查询前 n 名: querytop <n> <开始日期> <结束日期>
        private void QueryTop(string[] parts)
        {
            if (parts.Length != 4)
            {
                Console.WriteLine("用法: querytop <n> <开始日期> <结束日期>");
                return;
            }
            if (!int.TryParse(parts[1], out int n) || n <= 0)
            {
                Console.WriteLine("错误：n 必须为正整数");
                return;
            }
            if (!DateTime.TryParseExact(parts[2], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime start) ||
                !DateTime.TryParseExact(parts[3], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime end))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd");
                return;
            }
            var topList = _data.GetTopN(start, end, n);
            Console.WriteLine($"时间段 {start:yyyy-MM-dd} 至 {end:yyyy-MM-dd} 分数最高的前 {n} 名学生：");
            foreach (var (student, totalScore) in topList)
            {
                Console.WriteLine($"  {student.Name}({student.Id}): {totalScore} 分");
            }
        }

        // 查询后 n 名: querybottom <n> <开始日期> <结束日期>
        private void QueryBottom(string[] parts)
        {
            if (parts.Length != 4)
            {
                Console.WriteLine("用法: querybottom <n> <开始日期> <结束日期>");
                return;
            }
            if (!int.TryParse(parts[1], out int n) || n <= 0)
            {
                Console.WriteLine("错误：n 必须为正整数");
                return;
            }
            if (!DateTime.TryParseExact(parts[2], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime start) ||
                !DateTime.TryParseExact(parts[3], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime end))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd");
                return;
            }
            var bottomList = _data.GetBottomN(start, end, n);
            Console.WriteLine($"时间段 {start:yyyy-MM-dd} 至 {end:yyyy-MM-dd} 分数最低的后 {n} 名学生：");
            foreach (var (student, totalScore) in bottomList)
            {
                Console.WriteLine($"  {student.Name}({student.Id}): {totalScore} 分");
            }
        }

        // 查询最高分: querymax <开始日期> <结束日期>
        private void QueryMax(string[] parts)
        {
            if (parts.Length != 3)
            {
                Console.WriteLine("用法: querymax <开始日期> <结束日期>");
                return;
            }
            if (!DateTime.TryParseExact(parts[1], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime start) ||
                !DateTime.TryParseExact(parts[2], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime end))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd");
                return;
            }
            var topList = _data.GetTopN(start, end, 1);
            if (topList.Count == 0)
                Console.WriteLine("没有查询到数据。");
            else
            {
                var (student, totalScore) = topList[0];
                Console.WriteLine($"时间段 {start:yyyy-MM-dd} 至 {end:yyyy-MM-dd} 分数最高的学生：{student.Name}({student.Id})，总分：{totalScore}");
            }
        }

        // 查询最低分: querymin <开始日期> <结束日期>
        private void QueryMin(string[] parts)
        {
            if (parts.Length != 3)
            {
                Console.WriteLine("用法: querymin <开始日期> <结束日期>");
                return;
            }
            if (!DateTime.TryParseExact(parts[1], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime start) ||
                !DateTime.TryParseExact(parts[2], "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime end))
            {
                Console.WriteLine("错误：日期格式必须为 yyyy-MM-dd");
                return;
            }
            var bottomList = _data.GetBottomN(start, end, 1);
            if (bottomList.Count == 0)
                Console.WriteLine("没有查询到数据。");
            else
            {
                var (student, totalScore) = bottomList[0];
                Console.WriteLine($"时间段 {start:yyyy-MM-dd} 至 {end:yyyy-MM-dd} 分数最低的学生：{student.Name}({student.Id})，总分：{totalScore}");
            }
        }

        // 添加学生: useradd <姓名> <学号>
        private void UserAdd(string[] parts)
        {
            if (parts.Length != 3)
            {
                Console.WriteLine("用法: useradd <姓名> <学号>");
                return;
            }
            _data.AddStudent(parts[1], parts[2]);
        }

        // 删除学生: userdel <学号/姓名>
        private void UserDel(string[] parts)
        {
            if (parts.Length != 2)
            {
                Console.WriteLine("用法: userdel <学号/姓名>");
                return;
            }
            _data.DeleteStudent(parts[1]);
        }

        // 列出所有学生: ls
        private void ListStudents()
        {
            if (_data.Students.Count == 0)
            {
                Console.WriteLine("暂无学生。");
                return;
            }
            Console.WriteLine("学号\t姓名");
            foreach (var student in _data.Students.OrderBy(s => s.Id))
            {
                Console.WriteLine($"{student.Id}\t{student.Name}");
            }
        }

        // 导出 Excel: export <文件路径>
        private void Export(string[] parts)
        {
            if (parts.Length != 2)
            {
                Console.WriteLine("用法: export <文件路径>");
                return;
            }
            var filePath = parts[1];
            if (!filePath.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
                filePath += ".xlsx";
            _data.ExportToExcel(filePath);
        }

        // 帮助信息
        private void ShowHelp()
        {
            Console.WriteLine(@"
可用命令:
  addscore <日期> <学号/姓名> <分数>      - 为指定学生在指定日期加减分（分数如 +0.5 或 -0.3）
  queryscore <学号/姓名> <日期>          - 查询某学生某天的总分
  queryrange <学号/姓名> <开始> <结束>   - 查询某学生某时间段的累计总分
  querytop <n> <开始> <结束>             - 查询某时间段内总分最高的前 n 名学生
  querybottom <n> <开始> <结束>          - 查询某时间段内总分最低的后 n 名学生
  querymax <开始> <结束>                 - 查询某时间段内总分最高的学生
  querymin <开始> <结束>                 - 查询某时间段内总分最低的学生
  useradd <姓名> <学号>                  - 添加新学生（学号唯一）
  userdel <学号/姓名>                    - 删除学生及其所有分数记录
  ls                                    - 列出所有学生（学号+姓名）
  export <文件路径>                      - 导出 Excel 报表（横坐标学生，纵坐标日期）
  clear                                 - 清屏
  stats                                 - 显示统计信息（学生数、记录数、总分等）
  backup                                - 备份数据文件到 backup 文件夹
  help                                  - 显示本帮助信息
  exit                                  - 退出程序

日期格式必须为 yyyy-MM-dd，如 2025-10-03。
分数可为小数，支持正负号。
学生标识可使用学号或姓名。
");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // 设置 EPPlus 许可上下文（非商业环境）
            ExcelPackage.License.SetNonCommercialPersonal("Tim");

            var dataManager = new DataManager();
            var handler = new CommandHandler(dataManager);

            Console.WriteLine("学生计分系统启动。输入 help 查看帮助。");

            while (true)
            {
                Console.Write("> ");
                var input = Console.ReadLine();
                if (string.IsNullOrWhiteSpace(input))
                    continue;
                handler.Execute(input);
            }
        }
    }
}