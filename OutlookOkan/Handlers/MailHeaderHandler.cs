using OutlookOkan.Types;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OutlookOkan.Handlers
{
    /// <summary>
    /// メールヘッダの解析を行う
    /// </summary>
    internal static class MailHeaderHandler
    {
        /// <summary>
        /// ヘッダ解析の警告の種類
        /// </summary>
        internal enum Warning
        {
            SpoofingRisk,
            SpfFail,
            DkimFail
        }

        /// <summary>
        /// ヘッダ解析の警告の対象外となる理由
        /// </summary>
        internal enum Exclusion
        {
            None,
            ExceptionAddress,
            InternalMail
        }

        private static readonly Regex MethodResultRegex = new Regex(@"^\s*(?<method>[A-Za-z0-9_-]+)(?:\s*/\s*1(?!\d))?\s*=\s*(?<result>[A-Za-z0-9_-]+)", RegexOptions.Compiled);
        private static readonly Regex SpfIpRegex = new Regex(@"(?:sender IP is|designates?|use of)\s+(?<ip>\d{1,3}(?:\.\d{1,3}){3}|[0-9A-Fa-f]*:[0-9A-Fa-f:.]+)(?![\w.:@-])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ReceivedSpfResultRegex = new Regex(@"^\s*(?<result>pass|fail|softfail|neutral|none|temperror|permerror)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ReceivedSpfDomainRegex = new Regex(@"\bdomain of (?:transitioning )?(?<domain>[^\s()]+)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex KeyValueRegex = new Regex(@"""(?:[^""\\]|\\.)*""|(?<![A-Za-z0-9_.-])(?<key>[A-Za-z0-9_.-]+)\s*=\s*(?:""(?<quoted>(?:[^""\\]|\\.)*)""(?<domain>@[^\s;""]+)?|(?<token>[^\s;""]+))", RegexOptions.Compiled);
        private static readonly Regex AuthservIdTokenRegex = new Regex(@"^\s*(?:""(?<quoted>(?:[^""\\]|\\.)*)""|(?<token>[^\s""]+))", RegexOptions.Compiled);
        private const char CommentMask = '\u0001';
        private static readonly Regex TrustedAuthservIdRegex = new Regex(@"^\s*(?<id>[^\s;()""\\]+)(?:\s+1)?\s*$", RegexOptions.Compiled);
        private static readonly HashSet<string> AuthenticationHeaderNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "Authentication-Results", "Received-SPF", "ARC-Authentication-Results", "Authentication-Results-Original" };

        /// <summary>
        /// メールヘッダを解析し、SPF、DKIM、DMARCなどの検証結果を返す
        /// </summary>
        /// <param name="emailHeader">メールヘッダ</param>
        /// <returns>解析結果</returns>
        internal static Dictionary<string, string> ValidateEmailHeader(string emailHeader)
        {
            return ValidateEmailHeader(emailHeader, null);
        }

        /// <summary>
        /// メールヘッダを解析し、SPF、DKIM、DMARCなどの検証結果を返す
        /// </summary>
        /// <param name="emailHeader">メールヘッダ</param>
        /// <param name="trustedAuthservIds">信頼するauthserv-id(大文字と小文字を区別する)。nullまたは空の場合は、ヘッダの位置から判断する</param>
        /// <returns>解析結果</returns>
        internal static Dictionary<string, string> ValidateEmailHeader(string emailHeader, ICollection<string> trustedAuthservIds)
        {
            if (string.IsNullOrEmpty(emailHeader))
            {
                return null;
            }

            var results = new Dictionary<string, string>
            {
                ["From Domain"] = "NONE",
                ["From Address"] = "NONE",
                ["ReturnPath Domain"] = "NONE",
                ["SPF"] = "NONE",
                ["SPF IP"] = "NONE",
                ["SPF Alignment"] = "NONE",
                ["DKIM"] = "NONE",
                ["DKIM Domain"] = "NONE",
                ["DKIM Alignment"] = "NONE",
                ["DMARC"] = "NONE",
                ["Authserv-ID"] = "NONE",
                ["Auth Headers"] = "FALSE",
                ["Internal"] = "FALSE"
            };

            var fields = ParseHeaderFields(emailHeader);

            // Exchangeが組織内からのメールに付与する認証元。(Exchangeのメールボックスでのみ信頼できる)
            var authAs = fields.Where(x => x.Key.Equals("X-MS-Exchange-Organization-AuthAs", StringComparison.OrdinalIgnoreCase)).Select(x => x.Value.Trim()).ToList();
            if (authAs.Count != 0 && authAs.All(x => x.Equals("Internal", StringComparison.OrdinalIgnoreCase)))
            {
                results["Internal"] = "TRUE";
            }

            if (fields.Any(x => AuthenticationHeaderNames.Contains(x.Key)))
            {
                results["Auth Headers"] = "TRUE";
            }

            var fromAddress = ExtractFromAddress(fields);
            var fromDomain = DomainOf(fromAddress);
            if (fromDomain != null)
            {
                results["From Address"] = fromAddress;
                results["From Domain"] = fromDomain;
            }

            var returnPath = FirstValue(fields, "Return-Path") is string returnPathValue ? StripComments(returnPathValue) : null;
            var returnPathDomain = DomainOf(returnPath);
            if (returnPathDomain != null)
            {
                results["ReturnPath Domain"] = returnPathDomain;
            }

            // 差出人(MAIL FROM)が空のメールでは、HELO の検証結果が MAIL FROM の検証結果になる。(RFC 7208 2.4)
            var isNullReversePath = returnPath != null && Regex.IsMatch(returnPath, @"^\s*<\s*>\s*$");

            var trustedResults = GetTrustedAuthenticationResults(fields, trustedAuthservIds, out var trustedRangeStart, out var trustedRangeEnd);
            if (trustedResults.Count != 0)
            {
                results["Authserv-ID"] = trustedResults[0].AuthservId.Length != 0 ? trustedResults[0].AuthservId : "(empty)";
            }

            // SPF検証
            var spfDomain = returnPathDomain;
            var spf = FindMailFromSpfResult(trustedResults, isNullReversePath);
            if (spf != null)
            {
                results["SPF"] = spf.Result;
                // Authentication-Results に IP が無い場合は、受信サーバーの Received-SPF から補う。(表示用)
                results["SPF IP"] = ExtractSpfIp(spf.RawText) ?? ExtractSpfIp(FindReceiverReceivedSpf(fields, true, trustedRangeStart, trustedRangeEnd, isNullReversePath)) ?? "NONE";
                spfDomain = DomainOf(spf.GetProperty("smtp.mailfrom")) ?? (isNullReversePath ? DomainOf(spf.GetProperty("smtp.helo")) : null) ?? DescribedSpfDomain(spf.RawText) ?? returnPathDomain;
            }
            else
            {
                // 信頼するauthserv-idが設定されている場合、位置だけで選んだReceived-SPFは使わない。
                var isTrustedAuthservIdConfigured = trustedAuthservIds != null && trustedAuthservIds.Count != 0;
                var receivedSpf = FindReceiverReceivedSpf(fields, isTrustedAuthservIdConfigured || trustedResults.Count != 0, trustedRangeStart, trustedRangeEnd, isNullReversePath);
                var receivedSpfMatch = receivedSpf is null ? Match.Empty : ReceivedSpfResultRegex.Match(receivedSpf);
                if (receivedSpfMatch.Success)
                {
                    results["SPF"] = receivedSpfMatch.Groups["result"].Value.ToUpperInvariant();
                    results["SPF IP"] = ExtractSpfIp(receivedSpf) ?? "NONE";
                    var envelopeFrom = GetPropertyValue(receivedSpf, "envelope-from")?.Trim();

                    // HELO を検証した結果と、差出人(MAIL FROM)が空のメールの結果は、HELO のドメインを検証したもの。(RFC 7208 2.4)
                    var isHeloDomainResult = "helo".Equals(GetPropertyValue(receivedSpf, "identity"), StringComparison.OrdinalIgnoreCase) || envelopeFrom == "" || envelopeFrom == "<>";
                    spfDomain = isHeloDomainResult
                        ? DomainOf(GetPropertyValue(receivedSpf, "helo"))
                        : DomainOf(envelopeFrom) ?? DescribedSpfDomain(receivedSpf) ?? returnPathDomain;
                }
            }

            // SPFアライメント検証
            if (spfDomain != null && fromDomain != null)
            {
                results["SPF Alignment"] = IsAligned(spfDomain, fromDomain) ? "PASS" : "FAIL";
            }

            // DKIM検証
            var dkimResults = FirstMethodResults(trustedResults, "dkim");
            if (dkimResults.Count != 0)
            {
                var passedDkimDomains = dkimResults.Where(x => x.Result == "PASS").Select(DkimDomainOf).ToList();
                results["DKIM"] = passedDkimDomains.Count != 0 ? "PASS" : dkimResults[0].Result;

                var dkimDomains = dkimResults.Select(DkimDomainOf).Where(x => x != null).Distinct().ToList();
                if (dkimDomains.Count != 0)
                {
                    results["DKIM Domain"] = string.Join(", ", dkimDomains);
                }

                // DKIMアライメント検証
                if (passedDkimDomains.Any(x => IsAligned(x, fromDomain)))
                {
                    results["DKIM Alignment"] = "PASS";
                }
                else if (dkimResults.Any(x => x.Result != "NONE"))
                {
                    results["DKIM Alignment"] = "FAIL";
                }
            }

            // DMARC検証
            var dmarc = FirstMethodResults(trustedResults, "dmarc").FirstOrDefault();
            if (dmarc != null)
            {
                results["DMARC"] = dmarc.Result;
            }

            return results;
        }

        /// <summary>
        /// 解析結果から、ヘッダ解析の警告の対象外か否かを判定する。(自動の警告と手動のヘッダ検証で共通)
        /// </summary>
        /// <param name="analysisResults">ValidateEmailHeader の解析結果</param>
        /// <param name="senderAddress">Outlook から取得した送信者のアドレス(取得できない場合は null)</param>
        /// <param name="exceptionAddresses">ヘッダ解析の例外アドレス(小文字)</param>
        /// <param name="isExchangeStore">メールがExchangeのストア(メールボックス等)にあるか。判定できない場合はnull(内部メールとしない)</param>
        /// <param name="internalDomains">内部ドメイン</param>
        /// <param name="setting">受信メールのセキュリティ設定</param>
        /// <returns>対象外となる理由</returns>
        internal static Exclusion DetermineExclusion(Dictionary<string, string> analysisResults, string senderAddress, ICollection<string> exceptionAddresses, bool? isExchangeStore, IEnumerable<string> internalDomains, SecurityForReceivedMail setting)
        {
            //例外アドレス(なりすまし判定の対象外)からの受信メールは警告しない。
            //送信者SMTPが取得できなかった場合の保険として、ヘッダ上のFromアドレスでも例外判定する。
            if (IsExceptionAddress(senderAddress, exceptionAddresses) || (analysisResults["From Address"] != "NONE" && IsExceptionAddress(analysisResults["From Address"], exceptionAddresses)))
            {
                return Exclusion.ExceptionAddress;
            }

            //内部から内部へのメールの場合、警告は行わない。
            //Exchangeのメールボックスでは、Exchangeが組織内からと判定し、かつ認証結果が無いメールを内部とする。(外部からのメールのこのヘッダはExchangeが除去する)
            if (isExchangeStore == true && analysisResults["SPF"] == "NONE" && analysisResults["DKIM"] == "NONE" && analysisResults["DMARC"] == "NONE" && analysisResults["Internal"] == "TRUE")
            {
                return Exclusion.InternalMail;
            }

            //Exchange以外では、設定が有効な場合のみ、認証結果が無い内部ドメインからのメールを内部とする。
            if (isExchangeStore == false && setting.IsExcludeInternalDomainWithoutAuthenticationResults && analysisResults["Auth Headers"] == "FALSE" && IsInternalDomain(analysisResults["From Domain"], internalDomains))
            {
                return Exclusion.InternalMail;
            }

            return Exclusion.None;
        }

        /// <summary>
        /// 内部ドメインか否かの判定(「@」で始まる登録は完全一致、「.」で始まる登録はサブドメインのみ、それ以外は両方)
        /// </summary>
        /// <param name="domain">ドメイン</param>
        /// <param name="internalDomains">内部ドメイン</param>
        /// <returns>判定結果</returns>
        private static bool IsInternalDomain(string domain, IEnumerable<string> internalDomains)
        {
            if (string.IsNullOrEmpty(domain) || domain == "NONE") return false;

            foreach (var internalDomain in internalDomains.Where(x => !string.IsNullOrWhiteSpace(x)).Select(x => x.Trim()))
            {
                if (internalDomain.StartsWith("@"))
                {
                    if (domain.Equals(internalDomain.Substring(1), StringComparison.OrdinalIgnoreCase)) return true;
                }
                else if (domain.Equals(internalDomain, StringComparison.OrdinalIgnoreCase) || domain.EndsWith(internalDomain.StartsWith(".") ? internalDomain : "." + internalDomain, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        /// <summary>
        /// 解析結果と設定から、表示する警告を判定する。(自動の警告と手動のヘッダ検証で共通)
        /// </summary>
        /// <param name="analysisResults">ValidateEmailHeader の解析結果</param>
        /// <param name="setting">受信メールのセキュリティ設定</param>
        /// <returns>表示する警告</returns>
        internal static List<Warning> DetermineWarnings(Dictionary<string, string> analysisResults, SecurityForReceivedMail setting)
        {
            var warnings = new List<Warning>();

            //「なりすまし(送信元偽装)の危険性がある場合に警告する。」機能が有効な場合、SPFやDKIM単独の確認は行わない。
            if (setting.IsShowWarningWhenSpoofingRisk)
            {
                // From を解析できない場合は、受信サーバーの DMARC の判定にかかわらず警告する。(DMARC が検証した From と、表示される From が異なるおそれがある)
                var isFromUnparsable = analysisResults["From Domain"] == "NONE";

                if (setting.IsShowWarningWhenDmarcNotImplemented)
                {
                    //DMARCがPASSでない場合、常に警告
                    if (isFromUnparsable || analysisResults["DMARC"] != "PASS") warnings.Add(Warning.SpoofingRisk);
                }
                else if (isFromUnparsable || IsSpoofingRisk(analysisResults))
                {
                    warnings.Add(Warning.SpoofingRisk);
                }

                return warnings;
            }

            //SPFレコードの検証に失敗した場合に警告を表示する。
            if (setting.IsShowWarningWhenSpfFails && analysisResults["SPF"] != "PASS")
            {
                warnings.Add(Warning.SpfFail);
            }

            //DKIMレコードの検証に失敗した場合に警告を表示する。
            if (setting.IsShowWarningWhenDkimFails && analysisResults["DKIM"] == "FAIL")
            {
                warnings.Add(Warning.DkimFail);
            }

            return warnings;
        }

        /// <summary>
        /// なりすましの危険性を判定する。
        /// 受信サーバーの DMARC の判定(pass / fail)があればそれに従い、判定が無い(送信元が DMARC を導入していない、または一時的・恒久的なエラー)場合だけ独自判定する。
        /// </summary>
        private static bool IsSpoofingRisk(Dictionary<string, string> analysisResults)
        {
            switch (analysisResults["DMARC"])
            {
                case "PASS":
                case "BESTGUESSPASS":
                    return false;
                case "NONE":
                case "TEMPERROR":
                case "PERMERROR":
                    return DetermineDmarcResult(analysisResults["SPF"], analysisResults["SPF Alignment"], analysisResults["DKIM"], analysisResults["DKIM Alignment"]) == "FAIL";
                default:
                    return true;
            }
        }

        private static bool IsExceptionAddress(string address, ICollection<string> exceptionAddresses)
        {
            return !string.IsNullOrWhiteSpace(address) && exceptionAddresses.Contains(address.Trim().ToLowerInvariant());
        }

        /// <summary>
        /// DMARCの検証結果を独自判定する
        /// </summary>
        /// <param name="spfResult"></param>
        /// <param name="spfAlignmentResult"></param>
        /// <param name="dkimResult"></param>
        /// <param name="dkimAlignmentResult"></param>
        /// <returns>DMARCの検証結果</returns>
        public static string DetermineDmarcResult(string spfResult, string spfAlignmentResult, string dkimResult, string dkimAlignmentResult)
        {
            if (string.IsNullOrEmpty(spfResult) || string.IsNullOrEmpty(spfAlignmentResult) || string.IsNullOrEmpty(dkimResult) || string.IsNullOrEmpty(dkimAlignmentResult))
            {
                return "FAIL";
            }

            // NONEはFAILとして扱う
            // SOFTFAIL など、PASS 以外の結果もすべて FAIL として扱う(DMARC は PASS だけを認証の成功とする)
            spfResult = spfResult.ToUpper() == "PASS" ? "PASS" : "FAIL";
            spfAlignmentResult = spfAlignmentResult.ToUpper() == "PASS" ? "PASS" : "FAIL";
            dkimResult = dkimResult.ToUpper() == "PASS" ? "PASS" : "FAIL";
            dkimAlignmentResult = dkimAlignmentResult.ToUpper() == "PASS" ? "PASS" : "FAIL";

            var key = $"{spfResult}_{spfAlignmentResult}_{dkimResult}_{dkimAlignmentResult}";

            //SPF認証_SPFアライメント_DKIM認証_DKIMアライメント
            var dmarcResults = new Dictionary<string, string>
            {
                { "PASS_PASS_PASS_PASS", "PASS" }, // 両方の認証とアライメントが成功
                { "PASS_PASS_PASS_FAIL", "PASS" }, // SPFの認証とアライメントが成功、DKIMの認証が成功
                { "PASS_PASS_FAIL_PASS", "PASS" }, // SPFの認証とアライメントが成功、DKIMのアライメントが成功
                { "PASS_PASS_FAIL_FAIL", "PASS" }, // SPFの認証とアライメントが成功
                { "PASS_FAIL_PASS_PASS", "PASS" }, // SPFの認証が成功、DKIMの認証とアライメントが成功
                { "FAIL_PASS_PASS_PASS", "PASS" }, // SPFのアライメントが成功、DKIMの認証とアライメントが成功
                { "FAIL_FAIL_PASS_PASS", "PASS" }, // DKIMの認証とアライメントが成功

                { "PASS_FAIL_PASS_FAIL", "FAIL" }, // SPFの認証が成功、DKIMの認証が成功
                { "PASS_FAIL_FAIL_PASS", "FAIL" }, // SPFの認証が成功、DKIMのアライメントが成功
                { "PASS_FAIL_FAIL_FAIL", "FAIL" }, // SPFの認証が成功
                { "FAIL_PASS_PASS_FAIL", "FAIL" }, // SPFのアライメントが成功、DKIMの認証が成功
                { "FAIL_PASS_FAIL_PASS", "FAIL" }, // SPFのアライメントが成功、DKIMのアライメントが成功
                { "FAIL_PASS_FAIL_FAIL", "FAIL" }, // SPFのアライメントが成功
                { "FAIL_FAIL_PASS_FAIL", "FAIL" }, // DKIMの認証が成功
                { "FAIL_FAIL_FAIL_PASS", "FAIL" }, // DKIMのアライメントが成功
                { "FAIL_FAIL_FAIL_FAIL", "FAIL" }  // すべて失敗
            };
            return dmarcResults.TryGetValue(key, out var result) ? result : "FAIL";
        }

        private static List<KeyValuePair<string, string>> ParseHeaderFields(string emailHeader)
        {
            var fields = new List<KeyValuePair<string, string>>();
            string name = null;
            var value = new StringBuilder();

            foreach (var line in emailHeader.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None))
            {
                if (line.Length != 0 && (line[0] == ' ' || line[0] == '\t'))
                {
                    if (name != null)
                    {
                        _ = value.Append(' ').Append(line.Trim());
                    }
                    continue;
                }

                if (name != null)
                {
                    fields.Add(new KeyValuePair<string, string>(name, value.ToString().Trim()));
                }

                name = null;
                _ = value.Clear();

                // 空行はヘッダの終端。
                if (line.Length == 0)
                {
                    if (fields.Count != 0) break;
                    continue;
                }

                var colonIndex = line.IndexOf(':');
                if (colonIndex <= 0) continue;

                var fieldName = line.Substring(0, colonIndex);
                if (fieldName.Any(char.IsWhiteSpace)) continue;

                name = fieldName;
                _ = value.Append(line.Substring(colonIndex + 1));
            }

            if (name != null)
            {
                fields.Add(new KeyValuePair<string, string>(name, value.ToString().Trim()));
            }

            return fields;
        }

        private static string FirstValue(IEnumerable<KeyValuePair<string, string>> fields, string fieldName)
        {
            return fields.Where(x => x.Key.Equals(fieldName, StringComparison.OrdinalIgnoreCase)).Select(x => x.Value).FirstOrDefault();
        }

        /// <summary>
        /// 受信サーバーが付与した(信頼する) Authentication-Results を返す。
        /// 最上位の Authentication-Results から、その下にある最初の Received の手前までを受信サーバーの範囲とし、
        /// その範囲にある最上位と同じ authserv-id のものだけを信頼する。
        /// 送信者が偽造したヘッダは受信サーバーが付与した Received より下にしか置けないため、この範囲に含まれない。
        /// ただし、すべての Received より上にある Received-SPF(最終的な受信サーバーが付与したもの)より下に、
        /// Received を挟んで置かれた Authentication-Results は、受信サーバーより下(送信者側)にあるものとみなし、信頼しない。
        /// 信頼するauthserv-idが設定されている場合は、そのauthserv-idを持つ最上位のAuthentication-Resultsから次のReceivedの手前までにある、同じauthserv-idのものだけを信頼する。
        /// 範囲の外に設定したauthserv-idのものがある場合や、範囲の中に設定した別のauthserv-idのものがある場合は、何も信頼しない。
        /// ARC-Authentication-Results や Authentication-Results-Original は対象外。
        /// </summary>
        /// <param name="fields">ヘッダのフィールド一覧(上から順)</param>
        /// <param name="trustedAuthservIds">信頼するauthserv-id(大文字と小文字を区別する)。nullまたは空の場合は、ヘッダの位置から判断する</param>
        /// <param name="trustedRangeStart">受信サーバーの範囲の始端(信頼する最上位の Authentication-Results の位置)</param>
        /// <param name="trustedRangeEnd">受信サーバーの範囲の終端(この位置より前のフィールドが範囲内)</param>
        private static List<AuthenticationResultsField> GetTrustedAuthenticationResults(IList<KeyValuePair<string, string>> fields, ICollection<string> trustedAuthservIds, out int trustedRangeStart, out int trustedRangeEnd)
        {
            var trustedResults = new List<AuthenticationResultsField>();
            trustedRangeStart = fields.Count;
            trustedRangeEnd = fields.Count;

            if (trustedAuthservIds != null && trustedAuthservIds.Count != 0)
            {
                for (var i = 0; i < fields.Count; i++)
                {
                    if (!fields[i].Key.Equals("Authentication-Results", StringComparison.OrdinalIgnoreCase) || !IsTrustedAuthservId(fields[i].Value, trustedAuthservIds)) continue;

                    var trustedResult = ParseAuthenticationResults(fields[i].Value);
                    if (trustedResults.Count == 0)
                    {
                        trustedRangeStart = i;
                        var receivedIndex = IndexOfField(fields, "Received", i + 1);
                        if (receivedIndex >= 0) trustedRangeEnd = receivedIndex;
                    }
                    else if (i >= trustedRangeEnd || !trustedResult.AuthservId.Equals(trustedResults[0].AuthservId, StringComparison.Ordinal))
                    {
                        // 範囲の外や、範囲の中に別のauthserv-idのものがある場合は、偽造が残っているとみなして何も信頼しない。
                        trustedResults.Clear();
                        trustedRangeStart = fields.Count;
                        trustedRangeEnd = fields.Count;
                        break;
                    }

                    trustedResults.Add(trustedResult);
                }

                return trustedResults;
            }

            var firstIndex = IndexOfField(fields, "Authentication-Results", 0);
            if (firstIndex < 0) return trustedResults;

            var receivedSpfIndex = IndexOfField(fields, "Received-SPF", 0);
            var topReceivedIndex = IndexOfField(fields, "Received", 0);
            if (receivedSpfIndex >= 0 && receivedSpfIndex < topReceivedIndex && topReceivedIndex < firstIndex) return trustedResults;

            trustedRangeStart = firstIndex;
            var nextReceivedIndex = IndexOfField(fields, "Received", firstIndex + 1);
            if (nextReceivedIndex >= 0) trustedRangeEnd = nextReceivedIndex;

            var first = ParseAuthenticationResults(fields[firstIndex].Value);
            trustedResults.Add(first);

            for (var i = firstIndex + 1; i < trustedRangeEnd; i++)
            {
                if (!fields[i].Key.Equals("Authentication-Results", StringComparison.OrdinalIgnoreCase)) continue;

                var authenticationResults = ParseAuthenticationResults(fields[i].Value);
                if (authenticationResults.AuthservId.Equals(first.AuthservId, StringComparison.Ordinal))
                {
                    trustedResults.Add(authenticationResults);
                }
            }

            return trustedResults;
        }

        /// <summary>
        /// 信頼するauthserv-idか否かの判定
        /// 受信サーバーと異なる解釈をしないよう、前後にコメントや別の語があるものは信頼しない。(既定のバージョン1は許す)
        /// </summary>
        /// <param name="fieldValue">Authentication-Resultsの値</param>
        /// <param name="trustedAuthservIds">信頼するauthserv-id(大文字と小文字を区別する)</param>
        /// <returns>判定結果</returns>
        private static bool IsTrustedAuthservId(string fieldValue, ICollection<string> trustedAuthservIds)
        {
            var match = TrustedAuthservIdRegex.Match(SplitOutsideComments(fieldValue, ';')[0]);
            return match.Success && trustedAuthservIds.Contains(match.Groups["id"].Value);
        }

        /// <summary>
        /// 受信サーバーが付与したとみなせる Received-SPF を返す。
        /// 信頼するauthserv-idが未設定で、信頼するAuthentication-Resultsも無い場合は、最上位のReceived-SPFを使う。それ以外の場合は、すべてのReceivedより上にあるもの、
        /// または信頼するAuthentication-Resultsと同じ範囲(その下から次のReceivedまで)にあるものを使う。
        /// これらの範囲の外にあるReceived-SPFは、送信者が偽造できるため使わない。
        /// </summary>
        private static string FindReceiverReceivedSpf(IList<KeyValuePair<string, string>> fields, bool hasTrustedResults, int trustedRangeStart, int trustedRangeEnd, bool isNullReversePath)
        {
            var firstIndex = IndexOfField(fields, "Received-SPF", 0);
            if (firstIndex < 0) return null;

            var topReceivedIndex = IndexOfField(fields, "Received", 0);
            if (topReceivedIndex < 0) topReceivedIndex = fields.Count;

            // 信頼するauthserv-idが未設定で、信頼するAuthentication-Resultsも無い場合は、最上位のReceived-SPFから次のReceivedの手前までを受信サーバーの範囲とする。
            var receivedSpfRangeEnd = IndexOfField(fields, "Received", firstIndex + 1);
            if (receivedSpfRangeEnd < 0) receivedSpfRangeEnd = fields.Count;

            for (var i = firstIndex; i < fields.Count; i++)
            {
                if (!fields[i].Key.Equals("Received-SPF", StringComparison.OrdinalIgnoreCase)) continue;

                var isReceiverRange = hasTrustedResults ? i < topReceivedIndex || (i > trustedRangeStart && i < trustedRangeEnd) : i < receivedSpfRangeEnd;
                if (!isReceiverRange) continue;

                // HELO だけを検証した結果は使わない。(受信サーバーの範囲より下は探さない)
                if (!isNullReversePath && "helo".Equals(GetPropertyValue(fields[i].Value, "identity"), StringComparison.OrdinalIgnoreCase)) continue;

                return fields[i].Value;
            }

            return null;
        }

        /// <summary>
        /// 信頼する Authentication-Results のうち spf を含む最上位のものから、MAIL FROM の SPF の結果を返す。
        /// DMARC が使うのは MAIL FROM の SPF だけなので、smtp.mailfrom の結果を優先し、HELO だけを検証した結果は使わない。
        /// ただし差出人(MAIL FROM)が空のメールでは、HELO の検証結果を使う。
        /// </summary>
        private static MethodResult FindMailFromSpfResult(IEnumerable<AuthenticationResultsField> trustedResults, bool isNullReversePath)
        {
            var spfResults = FirstMethodResults(trustedResults, "spf");
            return spfResults.FirstOrDefault(x => x.GetProperty("smtp.mailfrom") != null) ??
                   spfResults.FirstOrDefault(x => x.GetProperty("smtp.helo") is null) ??
                   (isNullReversePath ? spfResults.FirstOrDefault() : null);
        }

        private static int IndexOfField(IList<KeyValuePair<string, string>> fields, string fieldName, int startIndex)
        {
            for (var i = startIndex; i < fields.Count; i++)
            {
                if (fields[i].Key.Equals(fieldName, StringComparison.OrdinalIgnoreCase)) return i;
            }

            return -1;
        }

        /// <summary>
        /// 指定した認証方式の結果を、その方式を含む最上位の Authentication-Results から取得する。
        /// </summary>
        private static List<MethodResult> FirstMethodResults(IEnumerable<AuthenticationResultsField> trustedResults, string method)
        {
            foreach (var authenticationResults in trustedResults)
            {
                var methodResults = authenticationResults.Results.Where(x => x.Method == method).ToList();
                if (methodResults.Count != 0) return methodResults;
            }

            return new List<MethodResult>();
        }

        private static AuthenticationResultsField ParseAuthenticationResults(string value)
        {
            var authenticationResults = new AuthenticationResultsField();
            var segments = SplitOutsideComments(value, ';');

            var startIndex = 0;
            if (segments.Count != 0)
            {
                // 最初の区切りが方式の結果でなければ authserv-id とする。引用符で囲まれたものは引用符の中の全体を authserv-id とする。
                var firstSegment = StripComments(segments[0]);
                if (!MethodResultRegex.IsMatch(firstSegment))
                {
                    var authservIdMatch = AuthservIdTokenRegex.Match(firstSegment);
                    authenticationResults.AuthservId = authservIdMatch.Success ? KeyValueOf(authservIdMatch) : "";
                    startIndex = 1;
                }
            }

            for (var i = startIndex; i < segments.Count; i++)
            {
                var text = StripComments(segments[i]);
                var methodMatch = MethodResultRegex.Match(text);
                if (!methodMatch.Success) continue;

                var methodResult = new MethodResult
                {
                    Method = methodMatch.Groups["method"].Value.ToLowerInvariant(),
                    Result = methodMatch.Groups["result"].Value.ToUpperInvariant(),
                    RawText = segments[i]
                };

                foreach (Match propertyMatch in KeyValueRegex.Matches(text.Substring(methodMatch.Length)))
                {
                    if (!propertyMatch.Groups["key"].Success) continue;

                    var propertyName = propertyMatch.Groups["key"].Value.ToLowerInvariant();
                    if (!methodResult.Properties.ContainsKey(propertyName))
                    {
                        methodResult.Properties[propertyName] = KeyValueOf(propertyMatch);
                    }
                }

                authenticationResults.Results.Add(methodResult);
            }

            return authenticationResults;
        }

        private static List<string> SplitOutsideComments(string value, char separator)
        {
            var segments = new List<string>();
            var current = new StringBuilder();
            var commentDepth = 0;
            var inQuote = false;

            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                if ((inQuote || commentDepth > 0) && c == '\\' && i + 1 < value.Length)
                {
                    _ = current.Append(c).Append(value[++i]);
                    continue;
                }

                if (inQuote)
                {
                    if (c == '"') inQuote = false;
                }
                else if (c == '(')
                {
                    commentDepth++;
                }
                else if (c == ')' && commentDepth > 0)
                {
                    commentDepth--;
                }
                else if (commentDepth == 0 && c == '"')
                {
                    inQuote = true;
                }
                else if (commentDepth == 0 && c == separator)
                {
                    segments.Add(current.ToString());
                    _ = current.Clear();
                    continue;
                }

                _ = current.Append(c);
            }

            segments.Add(current.ToString());
            return segments;
        }

        private static string StripComments(string value)
        {
            var stripped = new StringBuilder();
            var commentDepth = 0;
            var inQuote = false;

            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                if ((inQuote || commentDepth > 0) && c == '\\' && i + 1 < value.Length)
                {
                    if (commentDepth == 0) _ = stripped.Append(c).Append(value[i + 1]);
                    i++;
                    continue;
                }

                if (inQuote)
                {
                    if (c == '"') inQuote = false;
                }
                else if (c == '(')
                {
                    commentDepth++;
                    _ = stripped.Append(' ');
                    continue;
                }
                else if (c == ')' && commentDepth > 0)
                {
                    commentDepth--;
                    continue;
                }
                else if (commentDepth == 0 && c == '"')
                {
                    inQuote = true;
                }

                if (commentDepth == 0) _ = stripped.Append(c);
            }

            return stripped.ToString();
        }

        /// <summary>
        /// Fromヘッダから差出人のメールアドレスを取り出す。
        /// 表示名(引用符・コメント)の中にあるアドレスには惑わされず、山括弧内のアドレスを採用する。
        /// From が無い・複数ある・複数のアドレスを含む・解析できない場合は null を返す。
        /// </summary>
        private static string ExtractFromAddress(IEnumerable<KeyValuePair<string, string>> fields)
        {
            var fromValues = fields.Where(x => x.Key.Equals("From", StringComparison.OrdinalIgnoreCase)).Select(x => x.Value).ToList();
            if (fromValues.Count != 1) return null;

            var value = fromValues[0];

            // 引用符内の文字を \0、コメント内の文字を CommentMask に置き換えた文字列で、構文上の記号を探す。
            var masked = new StringBuilder(value.Length);
            var commentDepth = 0;
            var inQuote = false;
            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                if ((inQuote || commentDepth > 0) && c == '\\' && i + 1 < value.Length)
                {
                    _ = masked.Append(inQuote ? '\0' : CommentMask, 2);
                    i++;
                    continue;
                }

                if (inQuote)
                {
                    _ = masked.Append(c == '"' ? '"' : '\0');
                    if (c == '"') inQuote = false;
                    continue;
                }

                if (c == '(')
                {
                    commentDepth++;
                    _ = masked.Append(CommentMask);
                    continue;
                }

                if (commentDepth > 0)
                {
                    if (c == ')') commentDepth--;
                    _ = masked.Append(CommentMask);
                    continue;
                }

                if (c == '"') inQuote = true;
                _ = masked.Append(c);
            }

            if (inQuote || commentDepth > 0) return null;

            var maskedValue = masked.ToString();
            string address;
            var openIndex = maskedValue.IndexOf('<');
            var closeIndex = maskedValue.IndexOf('>');
            if (openIndex >= 0 || closeIndex >= 0)
            {
                // 山括弧は一組だけで、その後ろに何も無いものに限る。(複数のアドレスや余分な構文を含む From は解析不能とする)
                if (openIndex < 0 || closeIndex < openIndex || maskedValue.LastIndexOf('<') != openIndex || maskedValue.LastIndexOf('>') != closeIndex) return null;
                if (maskedValue.Substring(0, openIndex).IndexOfAny(new[] { ',', ';' }) >= 0 || maskedValue.Substring(closeIndex + 1).Any(x => x != CommentMask && !char.IsWhiteSpace(x))) return null;

                address = RemoveMasked(value.Substring(openIndex + 1, closeIndex - openIndex - 1), maskedValue.Substring(openIndex + 1, closeIndex - openIndex - 1), keepQuoted: true).Trim();
            }
            else
            {
                address = RemoveMasked(value, maskedValue, keepQuoted: true).Trim();
            }

            // 引用符の外に空白・カンマ・セミコロンがあるもの(表示名とアドレスが山括弧なしで並んでいる、複数のアドレスを含む等)と、@ が一つでないものは解析不能とする。
            var unquoted = RemoveMasked(address, MaskQuoted(address), keepQuoted: false);
            if (address.Length == 0 || unquoted.Any(x => char.IsWhiteSpace(x) || x == ',' || x == ';') || unquoted.Count(x => x == '@') != 1) return null;

            var atIndex = address.LastIndexOf('@');
            if (atIndex <= 0 || atIndex == address.Length - 1) return null;

            return address;
        }

        /// <summary>
        /// masked で CommentMask(コメント)に置き換えた文字を取り除く。keepQuoted が true なら引用符内の文字は残す。
        /// </summary>
        private static string RemoveMasked(string original, string masked, bool keepQuoted)
        {
            var builder = new StringBuilder(original.Length);
            for (var i = 0; i < original.Length; i++)
            {
                var m = masked[i];
                if (m == '\0')
                {
                    if (keepQuoted) _ = builder.Append(original[i]);
                    continue;
                }

                if (m == CommentMask) continue;
                if (m == '"' && !keepQuoted) continue;
                _ = builder.Append(original[i]);
            }

            return builder.ToString();
        }

        private static string MaskQuoted(string value)
        {
            var masked = new StringBuilder(value.Length);
            var inQuote = false;
            for (var i = 0; i < value.Length; i++)
            {
                var c = value[i];
                if (inQuote && c == '\\' && i + 1 < value.Length)
                {
                    _ = masked.Append("\0\0");
                    i++;
                    continue;
                }

                if (c == '"')
                {
                    inQuote = !inQuote;
                    _ = masked.Append('"');
                    continue;
                }

                _ = masked.Append(inQuote ? '\0' : c);
            }

            return masked.ToString();
        }

        private static string DomainOf(string addressOrDomain)
        {
            if (string.IsNullOrWhiteSpace(addressOrDomain)) return null;

            var value = addressOrDomain.Trim().Trim('<', '>').Trim();
            var atIndex = value.LastIndexOf('@');
            var domain = (atIndex >= 0 ? value.Substring(atIndex + 1) : value).Trim().TrimEnd('.');

            if (domain.Length == 0 || domain.Any(c => char.IsWhiteSpace(c) || c == '<' || c == '>' || c == '"' || c == '@')) return null;
            return domain.ToLowerInvariant();
        }

        private static string DkimDomainOf(MethodResult dkimResult)
        {
            var domain = DomainOf(dkimResult.GetProperty("header.d")) ?? DomainOf(dkimResult.GetProperty("header.i"));
            return domain == "none" ? null : domain;
        }

        /// <summary>
        /// ドメインが一致する、またはどちらかが他方のサブドメインである場合にアライメントが取れているとみなす。
        /// </summary>
        private static bool IsAligned(string authenticatedDomain, string fromDomain)
        {
            if (string.IsNullOrEmpty(authenticatedDomain) || string.IsNullOrEmpty(fromDomain)) return false;

            return authenticatedDomain.Equals(fromDomain, StringComparison.OrdinalIgnoreCase) ||
                   authenticatedDomain.EndsWith("." + fromDomain, StringComparison.OrdinalIgnoreCase) ||
                   fromDomain.EndsWith("." + authenticatedDomain, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// 説明文の「domain of ...」から、SPF で検証したドメインを返す。引用されたローカル部の中の空白で切れないよう、引用符の中を伏せてから探す。
        /// </summary>
        private static string DescribedSpfDomain(string text)
        {
            var match = ReceivedSpfDomainRegex.Match(MaskQuoted(text));
            return match.Success ? DomainOf(text.Substring(match.Groups["domain"].Index, match.Groups["domain"].Length)) : null;
        }

        /// <summary>
        /// SPF で検証した IP を返す。トップレベルの client-ip を優先し、無ければ説明文の「sender IP is」などの後ろから取る。(引用符の中は送信者が決められるため使わない)
        /// </summary>
        private static string ExtractSpfIp(string text)
        {
            if (text is null) return null;

            var clientIp = GetPropertyValue(text, "client-ip");
            if (!string.IsNullOrWhiteSpace(clientIp)) return clientIp.Trim();

            var match = SpfIpRegex.Match(MaskQuoted(text));
            return match.Success ? match.Groups["ip"].Value : null;
        }

        /// <summary>
        /// key=value の値を返す。コメントの中や、引用符で囲まれた値の中にある key=value は対象にしない。
        /// </summary>
        private static string GetPropertyValue(string text, string propertyName)
        {
            foreach (Match match in KeyValueRegex.Matches(StripComments(text)))
            {
                if (!match.Groups["key"].Success || !match.Groups["key"].Value.Equals(propertyName, StringComparison.OrdinalIgnoreCase)) continue;

                return KeyValueOf(match);
            }

            return null;
        }

        private static string KeyValueOf(Match keyValueMatch)
        {
            return keyValueMatch.Groups["quoted"].Success ? Regex.Replace(keyValueMatch.Groups["quoted"].Value, @"\\(.)", "$1") + keyValueMatch.Groups["domain"].Value : keyValueMatch.Groups["token"].Value;
        }

        private sealed class AuthenticationResultsField
        {
            public string AuthservId { get; set; } = "";
            public List<MethodResult> Results { get; } = new List<MethodResult>();
        }

        private sealed class MethodResult
        {
            public string Method { get; set; }
            public string Result { get; set; }
            public string RawText { get; set; }
            public Dictionary<string, string> Properties { get; } = new Dictionary<string, string>();

            public string GetProperty(string propertyName)
            {
                return Properties.TryGetValue(propertyName, out var value) ? value : null;
            }
        }
    }
}
