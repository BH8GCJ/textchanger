using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace ConsoleApp1
{
    internal static class Program
    {
        private static void Main()
        {
            try
            {
                Console.WriteLine("=== Word 任意内容替换工具 ===");

                // 获取用户输入
                var (oldText, newText) = GetUserInputForMonth();
                Console.WriteLine($"将替换所有 {oldText} 为 {newText}\n");
                // 获取文件列表
                var files = GetWordFiles(Directory.GetCurrentDirectory());
                if (files.Length == 0)
                {
                    Console.WriteLine("没有找到任何文件");
                    return;
                }
                Console.WriteLine($"找到 {files.Length} 个文件");

                // 处理文件
                ProcessFiles(files, oldText, newText);

                Console.WriteLine("\n处理完成!");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"\n发生错误:{ex.Message}");
            }
            finally
            {
                Console.WriteLine("按任意键退出...");
                Console.ReadKey();
            }
        }

        static (string oldText, string newText) GetUserInputForMonth()
        {
            Console.Write("请输入要替换的内容: ");
            var oldText = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(oldText))
            throw new ArgumentException("无效的内容");

            Console.Write("请输入新的内容: ");
            var newText = Console.ReadLine();
            if (string.IsNullOrWhiteSpace(newText))
            throw new ArgumentException("无效的内容");

            if (oldText == newText)
            throw new ArgumentException("新旧内容不能相同");

            return (oldText, newText);
        }

        static FileInfo[] GetWordFiles(string directory)
        {
            var dirInfo = new DirectoryInfo(directory);
            return dirInfo.GetFiles("*.doc?", SearchOption.AllDirectories) // 匹配 .docx 和 .docm
                         .Where(f => (f.Attributes & FileAttributes.Hidden) == 0)
                         .ToArray();
        }

        private static void ProcessFiles(FileInfo[] files, string oldText, string newText)
        {
            var processed = 0;
            foreach (var file in files)
            {
                processed++;
                Console.Write($"\r处理进度: {processed}/{files.Length} 当前文件: {file.Name}");

                var tempPath = Path.Combine(
                    file.DirectoryName!,
                    Path.GetFileNameWithoutExtension(file.Name) + "_temp.docx");

                try
                {
                    var contentModified = ProcessFileContent(file.FullName, tempPath, oldText, newText);

                    if (contentModified)
                    {
                        File.Delete(file.FullName);
                        File.Move(tempPath, file.FullName);
                        Console.WriteLine($"\n文件已更新: {file.Name}");
                    }
                    else
                    {
                        File.Delete(tempPath);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"\n处理文件 {file.Name} 时发生错误: {ex.Message}");
                    if (File.Exists(tempPath)) File.Delete(tempPath);
                }  
            }
        }

        static bool ProcessFileContent(string sourcePath, string tempPath, string oldText, string newText)
        {
            var modified = false;
            File.Copy(sourcePath, tempPath, true);

            using var doc = WordprocessingDocument.Open(tempPath, true);
            // 处理正文
            modified |= ReplaceContent(doc.MainDocumentPart, oldText, newText);

            // 处理页眉
            modified = (doc.MainDocumentPart?.HeaderParts!).Aggregate(modified, (current, header) => current | ReplaceContent(header, oldText, newText));

            // 处理页脚

            return doc.MainDocumentPart!.FooterParts.Aggregate(modified, (current, footer) => current | ReplaceContent(footer, oldText.ToString(), newText.ToString()));
        }

        private static bool ReplaceContent(HeaderPart header, string oldText, string newText)
        {
            return ReplaceContent((OpenXmlPart)header, oldText, newText, null, null);
        }

        private static bool ReplaceContent(FooterPart footer, string oldText, string newText)
        {
            return ReplaceContent((OpenXmlPart)footer, oldText, newText, null, null);
        }

        private static bool ReplaceContent(MainDocumentPart? mainDocumentPart, string oldText, string newText)
        {
            return ReplaceContent((OpenXmlPart)mainDocumentPart!, oldText, newText, null, null);
        }

        // 使用 OpenXML SDK 替换文档内容
        private static bool ReplaceContent(OpenXmlPart? part, string oldText, string newText, string? oldYear, string? newYear)
        {
            var modified = false;

            // 替换内容
            var textSearch = $"{oldText}";
            var textReplace = $"{newText}";


            foreach (var text in part!.RootElement?.Descendants<Text>()!)
            {
                // 合并分割的文本节点
                var originalText = text.Text;

                // 替换内容
                if (!originalText.Contains(textSearch)) continue;
                text.Text = originalText.Replace(textSearch, textReplace);
                modified = true;
            }

            return modified;
        }
    }
}
