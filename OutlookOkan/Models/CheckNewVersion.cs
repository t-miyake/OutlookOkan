using System;
using System.Net;
using System.Reflection;

namespace OutlookOkan.Models
{
    /// <summary>
    /// 新しいバージョンの有無を確認する。
    /// </summary>
    internal sealed class CheckNewVersion
    {
        /// <summary>
        /// 新バージョンのダウンロード可否を返す。
        /// </summary>
        /// <returns>新バージョンのダウンロード可否</returns>
        internal bool IsCanDownloadNewVersion()
        {
            using (var client = new WebClient())
            {
                try
                {
                    ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;

                    client.Encoding = System.Text.Encoding.UTF8;
                    var versionFile = client.DownloadString("https://raw.githubusercontent.com/t-miyake/OutlookOkan/master/version");
                    if (string.IsNullOrEmpty(versionFile)) return false;

                    return IsNewVersion(versionFile, Assembly.GetExecutingAssembly().GetName().Version);
                }
                catch (Exception)
                {
                    return false;
                }
            }
        }

        /// <summary>
        /// 公開されているバージョンが、現在使用しているアドインのバージョンより新しいか否かを返す。
        /// </summary>
        /// <param name="versionFile">公開されているversionファイルの内容</param>
        /// <param name="currentVersion">現在使用しているアドインのバージョン</param>
        /// <returns>新しいか否か</returns>
        private static bool IsNewVersion(string versionFile, Version currentVersion)
        {
            //2.8.3.1.1以前は番号の数字をつなげて比べるため、versionファイルは2.8.4.00のように4つ目を2桁で書く。
            return Version.Parse(versionFile) > currentVersion;
        }
    }
}