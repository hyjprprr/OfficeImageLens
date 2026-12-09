using System;
using System.Collections.Generic;
using System.IO;

namespace ImageLens
{
    /// <summary>轻量日志，用来定位加载项在 Office 启动阶段到底炸在哪。</summary>
    internal static class Logger
    {
        private static readonly string DirectoryPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "ImageLens");

        private static readonly string FilePath = Path.Combine(DirectoryPath, "imagelens.log");
        private static readonly Dictionary<string, DateTime> LastWrite = new Dictionary<string, DateTime>();

        /// <summary>按 key 节流写日志，避免 200ms 定时器刷屏。</summary>
        public static void WriteThrottled(string key, string message, int seconds = 3)
        {
            DateTime now = DateTime.Now;
            lock (LastWrite)
            {
                DateTime last;
                if (LastWrite.TryGetValue(key, out last) && (now - last).TotalSeconds < seconds) return;
                LastWrite[key] = now;
            }
            Write(message);
        }

        public static void Write(string message)
        {
            try
            {
                System.IO.Directory.CreateDirectory(DirectoryPath);
                File.AppendAllText(
                    FilePath,
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + message + Environment.NewLine);
            }
            catch
            {
                // 日志失败绝不影响插件
            }
        }

        public static void Error(string context, Exception ex)
        {
            if (ex == null)
            {
                Write(context + ": unknown error");
                return;
            }

            Write(context + ": " + ex.GetType().FullName + ": " + ex.Message);
            if (!string.IsNullOrEmpty(ex.StackTrace))
            {
                Write(ex.StackTrace);
            }

            Exception inner = ex.InnerException;
            while (inner != null)
            {
                Write("  inner: " + inner.GetType().FullName + ": " + inner.Message);
                inner = inner.InnerException;
            }
        }
    }
}
