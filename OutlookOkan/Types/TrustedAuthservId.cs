using CsvHelper.Configuration;

namespace OutlookOkan.Types
{
    /// <summary>
    /// メールヘッダ解析で信頼する受信サーバーのauthserv-id(Authentication-Resultsの先頭にある識別子)
    /// 受信サーバーが、受信したメールに元からある同じauthserv-idのAuthentication-Resultsを削除すること(RFC 8601 5章)が前提。
    /// </summary>
    public sealed class TrustedAuthservId
    {
        public string AuthservId { get; set; }
    }

    public sealed class TrustedAuthservIdMap : ClassMap<TrustedAuthservId>
    {
        public TrustedAuthservIdMap()
        {
            _ = Map(m => m.AuthservId).Index(0);
        }
    }
}