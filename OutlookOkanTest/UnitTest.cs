using Microsoft.VisualStudio.TestTools.UnitTesting;
using OutlookOkan.Models;
using OutlookOkan.Properties;
using OutlookOkan.Types;
using OutlookOkanTest.Types;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using OutlookOkan.Handlers;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookOkanTest
{
    [TestClass]
    public class UnitTest
    {
        #region _GenerateCheckList

        #region GetSenderAndSenderDomain

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetSenderAndSenderDomain")]
        public void 送信元のアドレスとドメインの取得_通常送信_送信元がExchangeのCN()
        {
            //NOTE テストを実行する環境で正常に情報取得可能なExchangeアカウントでのみテストが成功するため、環境によって適切なアドレスに変更すること。
            const string exchangeEmailAddress = "/o=ExchangeLabs/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=97915151601144a1a18a149c879b05ad-mailbox1";
            const string plainEmailAddress = "miyake@noraneko.co.jp";

            var testMailItem = new TestMailItem { SenderEmailType = "EX", SenderEmailAddress = exchangeEmailAddress };
            var checkList = new CheckList();

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testMailItem, checkList };
            var result = (CheckList)privateObject.Invoke("GetSenderAndSenderDomain", new[] { typeof(Outlook.MailItem), typeof(CheckList) }, args, new[] { typeof(Outlook.MailItem) });

            Console.WriteLine(@"Sender email address：" + result.Sender);
            Console.WriteLine(@"Sender domain：" + result.SenderDomain);

            Assert.AreEqual(plainEmailAddress, result.Sender);
            Assert.AreEqual(plainEmailAddress.Substring(checkList.Sender.IndexOf("@", StringComparison.Ordinal)), result.SenderDomain);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetSenderAndSenderDomain")]
        public void 送信元のアドレスとドメインの取得_通常送信_送信元がExchange以外()
        {
            const string senderEmailAddress = "test@example.com";

            var testMailItem = new TestMailItem { SenderEmailAddress = senderEmailAddress };
            var checkList = new CheckList();

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testMailItem, checkList };
            var result = (CheckList)privateObject.Invoke("GetSenderAndSenderDomain", new[] { typeof(Outlook.MailItem), typeof(CheckList) }, args, new[] { typeof(Outlook.MailItem) });

            Console.WriteLine(@"Sender email address：" + result.Sender);
            Console.WriteLine(@"Sender domain：" + result.SenderDomain);

            Assert.AreEqual(senderEmailAddress, result.Sender);
            Assert.AreEqual(senderEmailAddress.Substring(checkList.Sender.IndexOf("@", StringComparison.Ordinal)), result.SenderDomain);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetSenderAndSenderDomain")]
        public void 送信元のアドレスとドメインの取得_代理送信_xxx()
        {
            //TODO
        }

        #endregion

        #region MailHeaderHandler

        private static Dictionary<string, string> InvokeValidateEmailHeader(string header)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            return (Dictionary<string, string>)privateType.InvokeStatic("ValidateEmailHeader", new object[] { header });
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_From行から表示名付きアドレスとドメインを抽出()
        {
            const string header = "Received: from mail.example.com (mail.example.com [192.0.2.1])\r\n" +
                                  "From: \"Example User\" <user@example.com>\r\n" +
                                  "To: me@example.co.jp\r\n" +
                                  "Subject: test\r\n";

            var result = InvokeValidateEmailHeader(header);

            Assert.IsNotNull(result);
            Assert.AreEqual("user@example.com", result["From Address"]);
            Assert.AreEqual("example.com", result["From Domain"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_From行が裸のアドレスでもアドレスを抽出()
        {
            const string header = "From: noreply@notice.example.com\r\n" +
                                  "To: me@example.co.jp\r\n" +
                                  "Subject: test\r\n";

            var result = InvokeValidateEmailHeader(header);

            Assert.IsNotNull(result);
            Assert.AreEqual("noreply@notice.example.com", result["From Address"]);
            Assert.AreEqual("notice.example.com", result["From Domain"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_空ヘッダはnullを返す()
        {
            var result = InvokeValidateEmailHeader("");
            Assert.IsNull(result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void DMARC独自判定_SPFの認証とアライメントが成功ならPASS()
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            var result = (string)privateType.InvokeStatic("DetermineDmarcResult", new object[] { "PASS", "PASS", "FAIL", "FAIL" });
            Assert.AreEqual("PASS", result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void DMARC独自判定_全て失敗ならFAIL()
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            var result = (string)privateType.InvokeStatic("DetermineDmarcResult", new object[] { "FAIL", "FAIL", "FAIL", "FAIL" });
            Assert.AreEqual("FAIL", result);
        }

        private static string Header(params string[] lines)
        {
            return string.Join("\r\n", lines) + "\r\n";
        }

        private static string InvokeDetermineDmarcResult(Dictionary<string, string> result)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            return (string)privateType.InvokeStatic("DetermineDmarcResult", new object[] { result["SPF"], result["SPF Alignment"], result["DKIM"], result["DKIM Alignment"] });
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_ExchangeOnline形式の認証結果を読み取る()
        {
            var header = Header(
                "Received: from OS0PR01MB0000.jpnprd01.prod.outlook.com (::1) by OS0PR01MB0001.jpnprd01.prod.outlook.com with HTTPS; Thu, 15 Oct 2026 01:08:46 +0000",
                "ARC-Authentication-Results: i=2; mx.microsoft.com 1; spf=fail (sender ip is",
                " 198.51.100.99) smtp.mailfrom=other.example; dkim=pass (signature was verified)",
                " header.d=other.example; arc=none",
                "Authentication-Results: mx.microsoft.com 1; spf=pass (sender IP is",
                " 192.0.2.10) smtp.mailfrom=sender.example; dkim=pass (signature was verified)",
                " header.d=sender.example;dmarc=pass action=none",
                " header.from=sender.example;compauth=pass reason=100",
                "Received-SPF: Pass (protection.outlook.com: domain of sender.example",
                " designates 192.0.2.10 as permitted sender)",
                " receiver=protection.outlook.com; client-ip=192.0.2.10;",
                " helo=mail.sender.example; pr=C",
                "Received: from mail.sender.example (192.0.2.10) by OS0PEPF0000.mail.protection.outlook.com (10.167.240.38) with Microsoft SMTP Server; Thu, 15 Oct 2026 01:08:45 +0000",
                "Authentication-Results-Original: mail.sender.example; dkim=fail header.d=sender.example",
                "DKIM-Signature: v=1; a=rsa-sha256; c=relaxed/relaxed; d=sender.example; s=s1; h=from:to:subject; bh=AAAA; b=BBBB",
                "From: \"Sender\" <user@sender.example>",
                "To: <me@example.jp>",
                "Return-Path: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("sender.example", result["From Domain"]);
            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("192.0.2.10", result["SPF IP"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("sender.example", result["DKIM Domain"]);
            Assert.AreEqual("PASS", result["DKIM Alignment"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_authservIdの無いExchangeOnline形式の認証結果を読み取る()
        {
            var header = Header(
                "Authentication-Results: spf=softfail (sender IP is 198.51.100.7)",
                " smtp.mailfrom=sender.example; dkim=none (message not signed)",
                " header.d=none;dmarc=fail action=none header.from=sender.example;compauth=fail",
                " reason=001",
                "Received-SPF: SoftFail (protection.outlook.com: domain of transitioning",
                " sender.example discourages use of 198.51.100.7 as permitted sender)",
                "From: <user@sender.example>",
                "Return-Path: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("SOFTFAIL", result["SPF"]);
            Assert.AreEqual("198.51.100.7", result["SPF IP"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DKIM Domain"]);
            Assert.AreEqual("NONE", result["DKIM Alignment"]);
            Assert.AreEqual("FAIL", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_Gmail形式の認証結果を読み取る()
        {
            var header = Header(
                "Delivered-To: me@example.jp",
                "Received: by 2002:a05:7022:fe0b:b0:17e:f1a2:8c92 with SMTP id vc11csp6498958dlb; Mon, 19 Oct 2026 20:08:12 -0700 (PDT)",
                "ARC-Authentication-Results: i=1; mx.google.com;",
                "       dkim=pass header.i=@other.example header.s=s1 header.b=AbCdEfGh;",
                "       spf=pass (google.com: domain of bounce@other.example designates 198.51.100.5 as permitted sender) smtp.mailfrom=bounce@other.example;",
                "       dmarc=pass (p=REJECT sp=REJECT dis=NONE) header.from=other.example",
                "Return-Path: <info@return.mail.sender.example>",
                "Received: from mta011.sender.example (mta011.sender.example. [203.0.113.37])",
                "        by mx.google.com with ESMTPS id d9443c01a7336-2ea151921d0si41216875ad.150.2026.10.19.20.08.11",
                "        for <me@example.jp>; Mon, 19 Oct 2026 20:08:12 -0700 (PDT)",
                "Received-SPF: pass (google.com: domain of info@return.mail.sender.example designates 203.0.113.37 as permitted sender) client-ip=203.0.113.37;",
                "Authentication-Results: mx.google.com;",
                "       dkim=pass header.i=@mail.sender.example header.s=s1738226124176 header.b=KgB6JuYi;",
                "       spf=pass (google.com: domain of info@return.mail.sender.example designates 203.0.113.37 as permitted sender) smtp.mailfrom=info@return.mail.sender.example;",
                "       dmarc=pass (p=REJECT sp=REJECT dis=NONE) header.from=mail.sender.example",
                "DKIM-Signature: v=1; a=rsa-sha256;c=relaxed/relaxed;",
                "   d=mail.sender.example; s=s1738226124176; t=1792465690;",
                "   h=to:from:date:subject; bh=AAAA; b=BBBB",
                "To: me@example.jp",
                "From: =?UTF-8?B?44Gu44KJ44Gt44GT?=",
                " <info@mail.sender.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("info@mail.sender.example", result["From Address"]);
            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("203.0.113.37", result["SPF IP"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("mail.sender.example", result["DKIM Domain"]);
            Assert.AreEqual("PASS", result["DKIM Alignment"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_Authentication_Results内のspfを読み取る_Received_SPFが無い環境()
        {
            var header = Header(
                "Return-Path: <user@sender.example>",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mail.example.jp (Postfix) with ESMTPS id 4A1B2C3D for <me@example.jp>; Thu, 15 Oct 2026 10:08:10 +0900 (JST)",
                "Authentication-Results: mail.example.jp;",
                "\tdkim=pass header.d=sender.example header.s=selector header.b=XXXXXXXX;",
                "\tspf=pass (mail.example.jp: domain of user@sender.example",
                "\tdesignates 192.0.2.1 as permitted sender) smtp.mailfrom=user@sender.example;",
                "\tdmarc=pass (policy=quarantine) header.from=sender.example",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("192.0.2.1", result["SPF IP"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_SPFのみの送信元はAuthentication_ResultsのspfでDMARC独自判定がPASSになる()
        {
            var header = Header(
                "Return-Path: <user@sender.example>",
                "Authentication-Results: mail.example.jp;",
                "\tspf=pass (mail.example.jp: domain of user@sender.example designates 192.0.2.1 as permitted sender) smtp.mailfrom=user@sender.example;",
                "\tdmarc=none header.from=sender.example",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
            Assert.AreEqual("PASS", InvokeDetermineDmarcResult(result));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_key_value形式のReceived_SPFを読み取る()
        {
            var header = Header(
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=198.51.100.20; helo=mail.sender.example; envelope-from=bounce@sender.example; receiver=<UNKNOWN>",
                "Received: from mail.sender.example (mail.sender.example [198.51.100.20]) by mail.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: Sender <info@sender.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("198.51.100.20", result["SPF IP"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_Received_SPFのみの場合はReturn_PathよりもSPFで検証したドメインでアライメントを判定する()
        {
            var header = Header(
                "Received-SPF: Pass (protection.outlook.com: domain of evil.example designates 203.0.113.66 as permitted sender) receiver=protection.outlook.com; client-ip=203.0.113.66; helo=mail.evil.example;",
                "From: <ceo@bank.example>",
                "Return-Path: <bounce@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("203.0.113.66", result["SPF IP"]);
            Assert.AreEqual("bank.example", result["ReturnPath Domain"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_SoftFailのReceived_SPFをNONEにしない()
        {
            var header = Header(
                "Received-SPF: SoftFail (protection.outlook.com: domain of transitioning",
                " sender.example discourages use of 2001:db8:1::25 as permitted sender)",
                "From: user@sender.example",
                "Return-Path: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("SOFTFAIL", result["SPF"]);
            Assert.AreEqual("2001:db8:1::25", result["SPF IP"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_ARC_Authentication_ResultsとAuthentication_Results_Originalは使わない()
        {
            var header = Header(
                "ARC-Authentication-Results: i=1; mx.example.jp; spf=pass smtp.mailfrom=sender.example; dkim=pass header.d=sender.example; dmarc=pass header.from=sender.example",
                "Authentication-Results-Original: mail.sender.example; spf=pass smtp.mailfrom=sender.example; dkim=pass header.d=sender.example; dmarc=pass header.from=sender.example",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_最上位と異なるauthservIdの偽造された認証結果は使わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=fail smtp.mailfrom=evil.example; dmarc=fail header.from=bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Authentication-Results: mx.bank.example; spf=pass smtp.mailfrom=bank.example; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>",
                "Return-Path: <bounce@evil.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("FAIL", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_受信サーバーの結果に無い方式を偽造ヘッダで補わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=evil.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Authentication-Results: evil.example; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
            Assert.AreEqual("FAIL", InvokeDetermineDmarcResult(result));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_受信サーバーのReceivedより下にある同じauthservIdの認証結果は使わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=evil.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Authentication-Results: mx.example.jp; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_認証結果にspfが無い場合は受信サーバーのReceived_SPFを使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; dkim=pass header.d=sender.example",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1; helo=mail.sender.example; envelope-from=user@sender.example; receiver=mx.example.jp",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp (Postfix) with ESMTPS id 4A1B2C3D",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("192.0.2.1", result["SPF IP"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_受信サーバーのReceivedより下にある偽造されたReceived_SPFは使わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; dkim=none",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example",
                "From: <ceo@bank.example>",
                "Return-Path: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("FAIL", InvokeDetermineDmarcResult(result));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_Received_SPFだけを付与する受信サーバーの下に偽造された認証結果は使わない()
        {
            var header = Header(
                "Received-SPF: Fail (mx.example.jp: domain of victim.example does not designate 203.0.113.66 as permitted sender) receiver=mx.example.jp; client-ip=203.0.113.66; helo=mail.evil.example;",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: x; spf=pass smtp.mailfrom=victim.example; dkim=pass header.d=victim.example; dmarc=pass header.from=victim.example",
                "From: <ceo@victim.example>",
                "Return-Path: <ceo@victim.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("203.0.113.66", result["SPF IP"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_末尾に付与された受信サーバーの認証結果は上に偽造されたReceived_SPFがあっても信頼する()
        {
            var header = Header(
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mail.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@victim.example",
                "Received: from forged.example by forged.example with SMTP",
                "From: <ceo@victim.example>",
                "Subject: test",
                "Authentication-Results: mail.example.jp;",
                "\tspf=fail (mail.example.jp: domain of bounce@evil.example does not designate 203.0.113.66 as permitted sender) smtp.mailfrom=bounce@evil.example;",
                "\tdkim=none;",
                "\tdmarc=fail (policy=reject) header.from=victim.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("203.0.113.66", result["SPF IP"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("FAIL", result["DMARC"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Fail (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example", "pass", "FAIL", "PASS", "SpoofingRisk", "SpfFail")]
        [DataRow("SoftFail (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example", "pass", "SOFTFAIL", "PASS", "SpoofingRisk", "SpfFail")]
        [DataRow("Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=bounce@evil.example", "pass", "PASS", "FAIL", "SpoofingRisk", "")]
        [DataRow("Pass (helo) identity=helo; client-ip=203.0.113.66; helo=bank.example", "pass", "NONE", "NONE", "SpoofingRisk", "")]
        [DataRow("Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1; envelope-from=ceo@bank.example", "pass", "PASS", "PASS", "", "")]
        [DataRow("Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example", "fail", "PASS", "PASS", "SpoofingRisk", "SpfFail")]
        public void 判定_Received_SPFとの間にReceivedを挟んで下に認証結果がある場合はどちらかに問題があれば警告する(string receivedSpf, string authenticationResult, string expectedReceivedSpf, string expectedAlignment, string expectedSpoofingWarning, string expectedSpfWarning)
        {
            var header = Header(
                "Received: from mx.example.jp by mailbox.example.jp with LMTP",
                "Received-SPF: " + receivedSpf,
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: CEO <ceo@bank.example>",
                $"Authentication-Results: mx.example.jp; spf={authenticationResult} smtp.mailfrom=bank.example; dkim={authenticationResult} header.d=bank.example; dmarc={authenticationResult} header.from=bank.example; compauth={authenticationResult}");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual(authenticationResult.ToUpperInvariant(), result["SPF"]);
            Assert.AreEqual(authenticationResult.ToUpperInvariant(), result["DMARC"]);
            Assert.AreEqual(expectedReceivedSpf, result["Received-SPF"]);
            Assert.AreEqual(expectedAlignment, result["Received-SPF Alignment"]);
            Assert.AreEqual(expectedSpoofingWarning, InvokeDetermineWarnings(result, new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true }));
            Assert.AreEqual(expectedSpoofingWarning, InvokeDetermineWarnings(result, new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenDmarcNotImplemented = true }));
            Assert.AreEqual(expectedSpfWarning, InvokeDetermineWarnings(result, new SecurityForReceivedMail { IsShowWarningWhenSpfFails = true }));
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Received", "Received-SPF", "Authentication-Results", "Received")]
        [DataRow("Received", "Received-SPF", "Authentication-Results")]
        [DataRow("Received", "Authentication-Results", "Received-SPF", "Received")]
        public void 判定_Received_SPFと認証結果の間にReceivedが無い場合は認証結果だけで判定する(params string[] fieldNames)
        {
            var values = new Dictionary<string, string>
            {
                ["Received"] = "from a.example by b.example with ESMTP",
                ["Received-SPF"] = "Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1; envelope-from=bounce@delivery.example",
                ["Authentication-Results"] = "mx.example.jp; dkim=pass header.d=sender.example; dmarc=pass header.from=sender.example"
            };
            var header = Header(fieldNames.Select(x => $"{x}: {values[x]}").Concat(new[] { "From: info@sender.example" }).ToArray());

            var result = InvokeValidateEmailHeader(header);

            Assert.IsFalse(result.ContainsKey("Received-SPF"));
            Assert.AreEqual("", InvokeDetermineWarnings(result, new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true }));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void 判定_Received_SPFの結果もある場合はExchangeの内部メールとして扱わない()
        {
            var header = Header(
                "Received: from mx.example.jp by mailbox.example.jp with LMTP",
                "Received-SPF: Fail (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: x; none",
                "X-MS-Exchange-Organization-AuthAs: Internal",
                "From: CEO <ceo@bank.example>");

            var result = InvokeDetermineExclusion(InvokeValidateEmailHeader(header), null, new HashSet<string>(), true);

            Assert.AreEqual("None", result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdの認証結果を使う場合は途中のReceived_SPFでは判定しない()
        {
            var header = Header(
                "Received: from mx.example.jp by mailbox.example.jp with LMTP",
                "Received-SPF: Fail (mailfrom) identity=mailfrom; client-ip=198.51.100.1; envelope-from=user@sender.example",
                "Received: from gateway.example.jp by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: gateway.example.jp; spf=pass smtp.mailfrom=sender.example; dmarc=pass header.from=sender.example",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "gateway.example.jp" });

            Assert.IsFalse(result.ContainsKey("Received-SPF"));
            Assert.AreEqual("", InvokeDetermineWarnings(result, new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true }));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_認証結果にspfが無くても受信サーバーのReceivedより下にあるReceived_SPFは使わない()
        {
            var header = Header(
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mail.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@victim.example",
                "From: <ceo@victim.example>",
                "Authentication-Results: mail.example.jp; dkim=none; dmarc=none header.from=victim.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("FAIL", InvokeDetermineDmarcResult(result));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_同じauthservIdの複数の認証結果は方式ごとに上位のものを使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; dmarc=fail (p=reject dis=none) header.from=sender.example",
                "Authentication-Results: mx.example.jp; dkim=pass (2048-bit key; unprotected) header.d=sender.example header.i=@sender.example header.b=\"abcd\"",
                "Authentication-Results: mx.example.jp; dmarc=pass header.from=sender.example",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["DMARC"]);
            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("sender.example", result["DKIM Domain"]);
            Assert.AreEqual("PASS", result["DKIM Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_DKIMアライメントは検証に成功した署名のドメインで判定する()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; dkim=pass header.d=evil.example; dkim=fail (bad signature) header.d=bank.example; spf=pass smtp.mailfrom=evil.example",
                "DKIM-Signature: v=1; a=rsa-sha256; d=evil.example; s=s1; h=from; bh=AAAA; b=BBBB",
                "DKIM-Signature: v=1; a=rsa-sha256; d=bank.example; s=s1; h=from; bh=AAAA; b=CCCC",
                "From: <ceo@bank.example>",
                "Return-Path: <bounce@evil.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("evil.example, bank.example", result["DKIM Domain"]);
            Assert.AreEqual("FAIL", result["DKIM Alignment"]);
            Assert.AreEqual("FAIL", InvokeDetermineDmarcResult(result));
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_検証結果の無いDKIM_Signatureだけではアライメントを成功にしない()
        {
            var header = Header(
                "DKIM-Signature: v=1; a=rsa-sha256; d=e; s=s1; h=from; bh=AAAA; b=BBBB",
                "DKIM-Signature: v=1; a=rsa-sha256; d=bank.example; s=s1; h=from; bh=AAAA; b=CCCC",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DKIM Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("example.com", "example.com", "PASS")]
        [DataRow("mail.example.com", "example.com", "PASS")]
        [DataRow("example.com", "news.example.com", "PASS")]
        [DataRow("nk.example", "bank.example", "FAIL")]
        [DataRow("bank.example", "nk.example", "FAIL")]
        [DataRow("example.com.evil.example", "example.com", "FAIL")]
        [DataRow("bounce.example.com", "news.example.com", "FAIL")]
        public void ヘッダ解析_アライメントはドメインの一致またはサブドメインで判定する(string dkimDomain, string fromDomain, string expected)
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; dkim=pass header.d=" + dkimDomain,
                "From: <user@" + fromDomain + ">");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual(expected, result["DKIM Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_表示名の中のアドレスではなく山括弧内のアドレスを差出人とする()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=evil.example",
                "From: \"<ceo@bank.example>\" <attacker@evil.example>",
                "Return-Path: <bounce@evil.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("attacker@evil.example", result["From Address"]);
            Assert.AreEqual("evil.example", result["From Domain"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("From: user@sender.example (Sender Name)")]
        [DataRow("From: user(note with spaces)@sender.example")]
        [DataRow("From: \"Sender\" <user@sender.example> (comment with spaces)")]
        public void ヘッダ解析_コメント付きのFromからアドレスを取り出す(string fromLine)
        {
            var header = Header(fromLine);

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("user@sender.example", result["From Address"]);
            Assert.AreEqual("sender.example", result["From Domain"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_表示名にカンマや記号を含むFromからアドレスを取り出す()
        {
            var header = Header("From: \"Doe, John (Sales) <sales@other.example>\" <john@sender.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("john@sender.example", result["From Address"]);
            Assert.AreEqual("sender.example", result["From Domain"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("From: a@sender.example, b@other.example")]
        [DataRow("From: A <a@sender.example>, B <b@other.example>")]
        [DataRow("From: Sender user@sender.example")]
        [DataRow("From: \"Sender <user@sender.example>")]
        [DataRow("From: <>")]
        [DataRow("From: undisclosed")]
        [DataRow("To: me@example.jp")]
        [DataRow("From: a@sender.example\r\nFrom: b@other.example")]
        [DataRow("From: <attacker@evil.example> <allowed@bank.example>")]
        [DataRow("From: Sender <user@sender.example> trailing")]
        [DataRow("From: user@sender.example>")]
        [DataRow("From: <ceo@bank.example,attacker@evil.example>")]
        [DataRow("From: ceo@bank.example;attacker@evil.example")]
        [DataRow("From: ceo@bank.example@evil.example")]
        [DataRow("From: CEO <ceo@bank.example@evil.example>")]
        [DataRow("From: attacker@evil.example; <allowed@bank.example>")]
        public void ヘッダ解析_解析できないFromは差出人をNONEにする(string fromLines)
        {
            var header = Header(fromLines, "Subject: test");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["From Address"]);
            Assert.AreEqual("NONE", result["From Domain"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_mbox形式のFrom行はFromヘッダとして扱わない()
        {
            var header = Header(
                "From bounce@other.example Thu Oct 15 10:08:10 2026",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("user@sender.example", result["From Address"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_空のReturn_Pathでもsmtp_mailfromでSPFアライメントを判定する()
        {
            var header = Header(
                "Return-Path: <>",
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=bounce@sender.example",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["ReturnPath Domain"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        private static Dictionary<string, string> AnalysisResults(string spf, string spfAlignment, string dkim, string dkimAlignment, string dmarc, string internalMail = "FALSE", string fromAddress = "user@sender.example", string authHeaders = "TRUE", string compositeAuthentication = "NONE")
        {
            return new Dictionary<string, string>
            {
                ["From Domain"] = fromAddress.Contains("@") ? fromAddress.Substring(fromAddress.LastIndexOf('@') + 1) : "NONE",
                ["From Address"] = fromAddress,
                ["SPF"] = spf,
                ["SPF Alignment"] = spfAlignment,
                ["DKIM"] = dkim,
                ["DKIM Alignment"] = dkimAlignment,
                ["DMARC"] = dmarc,
                ["Composite Authentication"] = compositeAuthentication,
                ["Auth Headers"] = authHeaders,
                ["Exchange Internal"] = internalMail
            };
        }

        private static Dictionary<string, string> InvokeValidateEmailHeader(string header, ICollection<string> trustedAuthservIds)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            return (Dictionary<string, string>)privateType.InvokeStatic("ValidateEmailHeader", new[] { typeof(string), typeof(ICollection<string>) }, new object[] { header, trustedAuthservIds });
        }

        private static string InvokeDetermineWarnings(Dictionary<string, string> analysisResults, SecurityForReceivedMail setting)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            var warnings = (System.Collections.IEnumerable)privateType.InvokeStatic("DetermineWarnings", new[] { typeof(Dictionary<string, string>), typeof(SecurityForReceivedMail) }, new object[] { analysisResults, setting });
            return string.Join(",", warnings.Cast<object>().Select(x => x.ToString()));
        }

        private static string InvokeDetermineManualWarnings(Dictionary<string, string> analysisResults, SecurityForReceivedMail setting)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            var warnings = (System.Collections.IEnumerable)privateType.InvokeStatic("DetermineManualWarnings", new[] { typeof(Dictionary<string, string>), typeof(SecurityForReceivedMail) }, new object[] { analysisResults, setting });
            return string.Join(",", warnings.Cast<object>().Select(x => x.ToString()));
        }

        private static string InvokeDetermineExclusion(Dictionary<string, string> analysisResults, string senderAddress, ICollection<string> exceptionAddresses, bool? isExchangeStore = false, IEnumerable<string> internalDomains = null, SecurityForReceivedMail setting = null)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            var parameterTypes = new[] { typeof(Dictionary<string, string>), typeof(string), typeof(ICollection<string>), typeof(bool?), typeof(IEnumerable<string>), typeof(SecurityForReceivedMail) };
            var args = new object[] { analysisResults, senderAddress, exceptionAddresses, isExchangeStore, internalDomains ?? new List<string>(), setting ?? new SecurityForReceivedMail() };
            return privateType.InvokeStatic("DetermineExclusion", parameterTypes, args).ToString();
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("PASS", "PASS", "NONE", "NONE", "PASS", "")]
        [DataRow("PASS", "PASS", "NONE", "NONE", "BESTGUESSPASS", "")]
        [DataRow("PASS", "PASS", "NONE", "NONE", "FAIL", "SpoofingRisk")]
        [DataRow("PASS", "PASS", "NONE", "NONE", "NONE", "")]
        [DataRow("PASS", "FAIL", "PASS", "FAIL", "NONE", "SpoofingRisk")]
        [DataRow("NONE", "NONE", "NONE", "NONE", "NONE", "SpoofingRisk")]
        [DataRow("FAIL", "FAIL", "PASS", "PASS", "TEMPERROR", "")]
        [DataRow("FAIL", "FAIL", "FAIL", "FAIL", "PERMERROR", "SpoofingRisk")]
        [DataRow("PASS", "PASS", "NONE", "NONE", "UNKNOWN", "")]
        [DataRow("PASS", "FAIL", "PASS", "FAIL", "UNKNOWN", "SpoofingRisk")]
        public void 判定_なりすまし警告は受信サーバーのDMARC判定を優先し判定が無い場合だけ独自判定する(string spf, string spfAlignment, string dkim, string dkimAlignment, string dmarc, string expected)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true };

            var result = InvokeDetermineWarnings(AnalysisResults(spf, spfAlignment, dkim, dkimAlignment, dmarc), setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("NONE", "PASS", false, "")]
        [DataRow("TEMPERROR", "PASS", false, "")]
        [DataRow("PERMERROR", "PASS", false, "")]
        [DataRow("UNKNOWN", "PASS", false, "")]
        [DataRow("NONE", "SOFTPASS", false, "SpoofingRisk")]
        [DataRow("NONE", "NONE", false, "SpoofingRisk")]
        [DataRow("NONE", "FAIL", false, "SpoofingRisk")]
        [DataRow("FAIL", "PASS", false, "SpoofingRisk")]
        [DataRow("NONE", "PASS", true, "SpoofingRisk")]
        public void 判定_DMARCの合否が無くcompauthがpassならなりすまし警告しない(string dmarc, string compositeAuthentication, bool isShowWarningWhenDmarcNotImplemented, string expected)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenDmarcNotImplemented = isShowWarningWhenDmarcNotImplemented };

            var result = InvokeDetermineWarnings(AnalysisResults("PASS", "FAIL", "NONE", "NONE", dmarc, compositeAuthentication: compositeAuthentication), setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow(true, false, "user@sender.example", "NoAuthenticationResults")]
        [DataRow(true, true, "user@sender.example", "NoAuthenticationResults")]
        [DataRow(false, false, "user@sender.example", "")]
        [DataRow(false, true, "user@sender.example", "")]
        [DataRow(true, false, "NONE", "SpoofingRisk")]
        [DataRow(false, false, "NONE", "SpoofingRisk")]
        public void 判定_認証結果のヘッダが無いメールは設定が有効な場合だけ警告する(bool isShowWarningWhenNoAuthenticationResults, bool isShowWarningWhenDmarcNotImplemented, string fromAddress, string expected)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenDmarcNotImplemented = isShowWarningWhenDmarcNotImplemented, IsShowWarningWhenNoAuthenticationResults = isShowWarningWhenNoAuthenticationResults };

            var result = InvokeDetermineWarnings(AnalysisResults("NONE", "NONE", "NONE", "NONE", "NONE", fromAddress: fromAddress, authHeaders: "FALSE"), setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Authentication-Results: mx.example.jp; none", true)]
        [DataRow("Authentication-Results: mx.example.jp; none", false)]
        [DataRow("Authentication-Results:", true)]
        [DataRow("Authentication-Results:", false)]
        [DataRow("ARC-Authentication-Results: i=1; mx.example.jp; dmarc=pass header.from=sender.example", true)]
        [DataRow("ARC-Authentication-Results: i=1; mx.example.jp; dmarc=pass header.from=sender.example", false)]
        public void 判定_認証結果のヘッダに使える結果が無い場合は設定にかかわらずなりすましの警告をする(string line, bool isShowWarningWhenNoAuthenticationResults)
        {
            var header = Header("Received: from mail.sender.example by mx.example.jp with ESMTP id 4A1B2C3D", line, "From: user@sender.example");
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenNoAuthenticationResults = isShowWarningWhenNoAuthenticationResults };

            Assert.AreEqual("SpoofingRisk", InvokeDetermineWarnings(InvokeValidateEmailHeader(header), setting));
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow(true, true)]
        [DataRow(true, false)]
        [DataRow(false, true)]
        [DataRow(false, false)]
        public void 判定_手動のヘッダ検証では設定にかかわらず認証結果のヘッダが無いことを知らせる(bool isShowWarningWhenSpoofingRisk, bool isShowWarningWhenNoAuthenticationResults)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = isShowWarningWhenSpoofingRisk, IsShowWarningWhenNoAuthenticationResults = isShowWarningWhenNoAuthenticationResults };

            var result = InvokeDetermineManualWarnings(AnalysisResults("NONE", "NONE", "NONE", "NONE", "NONE", authHeaders: "FALSE"), setting);

            Assert.AreEqual("NoAuthenticationResults", result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void 設定_認証結果のヘッダが無い場合の警告は既定で有効()
        {
            Assert.IsTrue(new SecurityForReceivedMail().IsShowWarningWhenNoAuthenticationResults);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("PASS", "")]
        [DataRow("BESTGUESSPASS", "SpoofingRisk")]
        [DataRow("NONE", "SpoofingRisk")]
        [DataRow("FAIL", "SpoofingRisk")]
        public void 判定_DMARC未導入でも警告する設定ではDMARCがPASS以外なら警告する(string dmarc, string expected)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenDmarcNotImplemented = true };

            var result = InvokeDetermineWarnings(AnalysisResults("PASS", "PASS", "PASS", "PASS", dmarc), setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("PASS", false)]
        [DataRow("BESTGUESSPASS", false)]
        [DataRow("PASS", true)]
        public void 判定_Fromを解析できない場合は受信サーバーのDMARC判定にかかわらずなりすまし警告する(string dmarc, bool isShowWarningWhenDmarcNotImplemented)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenDmarcNotImplemented = isShowWarningWhenDmarcNotImplemented };

            var result = InvokeDetermineWarnings(AnalysisResults("PASS", "PASS", "PASS", "PASS", dmarc, fromAddress: "NONE"), setting);

            Assert.AreEqual("SpoofingRisk", result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void 判定_Fromが複数あるメールは受信サーバーのDMARCがpassでもなりすまし警告する()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=bank.example; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>",
                "From: <attacker@evil.example>");
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true };

            var result = InvokeDetermineWarnings(InvokeValidateEmailHeader(header), setting);

            Assert.AreEqual("SpoofingRisk", result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("PASS", "PASS", "")]
        [DataRow("SOFTFAIL", "PASS", "SpfFail")]
        [DataRow("HARDFAIL", "PASS", "SpfFail")]
        [DataRow("PERMERROR", "PASS", "SpfFail")]
        [DataRow("POLICY", "PASS", "SpfFail")]
        [DataRow("NEUTRAL", "PASS", "")]
        [DataRow("NONE", "PASS", "")]
        [DataRow("TEMPERROR", "PASS", "")]
        [DataRow("PASS", "FAIL", "DkimFail")]
        [DataRow("PASS", "NONE", "")]
        [DataRow("FAIL", "FAIL", "SpfFail,DkimFail")]
        public void 判定_SPFとDKIMの単独の警告(string spf, string dkim, string expected)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpfFails = true, IsShowWarningWhenDkimFails = true };

            var result = InvokeDetermineWarnings(AnalysisResults(spf, "PASS", dkim, "PASS", "NONE"), setting);

            Assert.AreEqual(expected, result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void 判定_なりすまし警告が有効な場合はSPFとDKIMの単独の警告を行わない()
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = true, IsShowWarningWhenSpfFails = true, IsShowWarningWhenDkimFails = true };

            var result = InvokeDetermineWarnings(AnalysisResults("FAIL", "FAIL", "FAIL", "FAIL", "PASS"), setting);

            Assert.AreEqual("", result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void 判定_警告の種類が無効なら警告しない()
        {
            var result = InvokeDetermineWarnings(AnalysisResults("FAIL", "FAIL", "FAIL", "FAIL", "FAIL"), new SecurityForReceivedMail());

            Assert.AreEqual("", result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow(false, false, false, "PASS", "NONE", "FAIL", "SpoofingRisk")]
        [DataRow(false, true, false, "PASS", "NONE", "FAIL", "SpoofingRisk")]
        [DataRow(false, false, true, "PASS", "NONE", "FAIL", "SpoofingRisk")]
        [DataRow(false, true, false, "FAIL", "NONE", "FAIL", "SpoofingRisk,SpfFail")]
        [DataRow(false, true, false, "FAIL", "NONE", "PASS", "SpfFail")]
        [DataRow(false, true, true, "PASS", "NONE", "PASS", "")]
        [DataRow(true, true, true, "FAIL", "NONE", "FAIL", "SpoofingRisk")]
        [DataRow(false, true, true, "FAIL", "FAIL", "FAIL", "SpoofingRisk,SpfFail,DkimFail")]
        [DataRow(false, false, true, "PASS", "FAIL", "PASS", "DkimFail")]
        public void 判定_手動のヘッダ検証では有効な警告の種類に加えてなりすましの危険性も判定する(bool isSpoofing, bool isSpf, bool isDkim, string spf, string dkim, string dmarc, string expected)
        {
            var setting = new SecurityForReceivedMail { IsShowWarningWhenSpoofingRisk = isSpoofing, IsShowWarningWhenSpfFails = isSpf, IsShowWarningWhenDkimFails = isDkim };

            var result = InvokeDetermineManualWarnings(AnalysisResults(spf, "FAIL", dkim, "NONE", dmarc), setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("User@Sender.Example", "user@sender.example", "ExceptionAddress")]
        [DataRow(null, "user@sender.example", "ExceptionAddress")]
        [DataRow(null, "other@sender.example", "None")]
        [DataRow("other@sender.example", "NONE", "None")]
        public void 判定_例外アドレスは送信者とFromのどちらでも大文字小文字を区別せず判定する(string senderAddress, string fromAddress, string expected)
        {
            var exceptionAddresses = new HashSet<string> { "user@sender.example", "none" };

            var result = InvokeDetermineExclusion(AnalysisResults("PASS", "PASS", "PASS", "PASS", "PASS", fromAddress: fromAddress), senderAddress, exceptionAddresses);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow(true, "TRUE", "NONE", "NONE", "NONE", "InternalMail")]
        [DataRow(true, "FALSE", "NONE", "NONE", "NONE", "None")]
        [DataRow(false, "TRUE", "NONE", "NONE", "NONE", "None")]
        [DataRow(null, "TRUE", "NONE", "NONE", "NONE", "None")]
        [DataRow(true, "TRUE", "FAIL", "NONE", "NONE", "None")]
        [DataRow(true, "TRUE", "NONE", "PASS", "NONE", "None")]
        [DataRow(true, "TRUE", "NONE", "NONE", "FAIL", "None")]
        public void 判定_Exchangeのメールボックスでは組織内と判定され認証結果が無いメールを対象外にする(bool? isExchangeStore, string internalMail, string spf, string dkim, string dmarc, string expected)
        {
            var result = InvokeDetermineExclusion(AnalysisResults(spf, "NONE", dkim, "NONE", dmarc, internalMail: internalMail), null, new HashSet<string>(), isExchangeStore);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow(false, true, "FALSE", "user@example.jp", "InternalMail")]
        [DataRow(false, false, "FALSE", "user@example.jp", "None")]
        [DataRow(false, true, "TRUE", "user@example.jp", "None")]
        [DataRow(false, true, "FALSE", "user@other.example", "None")]
        [DataRow(true, true, "FALSE", "user@example.jp", "None")]
        [DataRow(null, true, "FALSE", "user@example.jp", "None")]
        public void 判定_設定が有効なら認証結果ヘッダの無い内部ドメインからのメールを対象外にする(bool? isExchangeStore, bool isEnabled, string authHeaders, string fromAddress, string expected)
        {
            var setting = new SecurityForReceivedMail { IsExcludeInternalDomainWithoutAuthenticationResults = isEnabled };

            var result = InvokeDetermineExclusion(AnalysisResults("NONE", "NONE", "NONE", "NONE", "NONE", fromAddress: fromAddress, authHeaders: authHeaders), null, new HashSet<string>(), isExchangeStore, new List<string> { "@example.jp" }, setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("@example.jp", "user@example.jp", "InternalMail")]
        [DataRow("@example.jp", "user@mail.example.jp", "None")]
        [DataRow("example.jp", "user@example.jp", "InternalMail")]
        [DataRow("example.jp", "user@mail.example.jp", "InternalMail")]
        [DataRow("corp.example", "user@badcorp.example", "None")]
        [DataRow(".example.jp", "user@mail.example.jp", "InternalMail")]
        [DataRow(".example.jp", "user@example.jp", "None")]
        [DataRow(".corp.example", "user@badcorp.example", "None")]
        [DataRow("@Example.JP", "user@example.jp", "InternalMail")]
        public void 判定_内部ドメインは先頭の有無でドメインの完全一致とサブドメインを含む一致を使い分ける(string internalDomain, string fromAddress, string expected)
        {
            var setting = new SecurityForReceivedMail { IsExcludeInternalDomainWithoutAuthenticationResults = true };

            var result = InvokeDetermineExclusion(AnalysisResults("NONE", "NONE", "NONE", "NONE", "NONE", fromAddress: fromAddress, authHeaders: "FALSE"), null, new HashSet<string>(), false, new List<string> { internalDomain }, setting);

            Assert.AreEqual(expected, result);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("spf=pass (sender IP is 192.0.2.1) smtp.mailfrom=bounce.example; dkim=none (message not signed) header.d=none;dmarc=none action=none header.from=sender.example;compauth=pass reason=109", "PASS")]
        [DataRow("spf=pass (sender IP is 192.0.2.1) smtp.mailfrom=bounce.example; dmarc=none action=none header.from=sender.example;compauth=softpass reason=202", "SOFTPASS")]
        [DataRow("spf=pass (sender IP is 192.0.2.1) smtp.mailfrom=bounce.example; dmarc=none action=none header.from=sender.example", "NONE")]
        [DataRow("spf=pass (compauth=pass) smtp.mailfrom=bounce.example; dmarc=none header.from=\"compauth=pass; compauth=pass\"", "NONE")]
        public void ヘッダ解析_受信サーバーのcompauthを読み取る(string authenticationResults, string expected)
        {
            var header = Header(
                $"Authentication-Results: {authenticationResults}",
                "Received: from mail.bounce.example (192.0.2.1) by mx.example.jp with SMTP",
                "Authentication-Results: spf=pass smtp.mailfrom=sender.example;compauth=pass reason=100",
                "From: user@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual(expected, result["Composite Authentication"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow(false)]
        [DataRow(true)]
        public void ヘッダ解析_Received_SPFのすぐ下にある認証結果は信頼する(bool hasReceivedAbove)
        {
            var lines = new List<string>
            {
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1; envelope-from=info@sender.example",
                "Authentication-Results: mx.example.jp; dkim=pass header.d=sender.example; dmarc=pass header.from=sender.example",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: info@sender.example"
            };
            if (hasReceivedAbove) lines.Insert(0, "Received: from mx.example.jp by mailbox.example.jp with LMTP");

            var result = InvokeValidateEmailHeader(Header(lines.ToArray()));

            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("X-MS-Exchange-Organization-AuthAs: Internal", "TRUE")]
        [DataRow("x-ms-exchange-organization-authas: internal", "TRUE")]
        [DataRow("X-MS-Exchange-Organization-AuthAs: Anonymous", "FALSE")]
        [DataRow("X-MS-Exchange-Organization-AuthAs: Internal\r\nX-MS-Exchange-Organization-AuthAs: Anonymous", "FALSE")]
        [DataRow("X-Other: value", "FALSE")]
        public void ヘッダ解析_Exchangeの認証元が組織内の場合だけExchange_InternalをTRUEにする(string authAsLines, string expected)
        {
            var header = Header("From: user@example.jp", authAsLines);

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual(expected, result["Exchange Internal"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=example.jp", "TRUE")]
        [DataRow("Received-SPF: None (mx.example.jp: domain of example.jp does not designate permitted sender hosts)", "TRUE")]
        [DataRow("ARC-Authentication-Results: i=1; mx.example.jp; spf=pass", "TRUE")]
        [DataRow("Authentication-Results-Original: mx.example.jp; spf=pass", "TRUE")]
        [DataRow("authentication-results: mx.example.jp; spf=pass", "TRUE")]
        [DataRow("Authentication-Results: mx.example.jp; none", "TRUE")]
        [DataRow("Authentication-Results:", "TRUE")]
        [DataRow("X-Other: value", "FALSE")]
        public void ヘッダ解析_認証結果のヘッダの有無を判定する(string line, string expected)
        {
            var header = Header("Received: from mail.example.jp by mx.example.jp with ESMTP id 4A1B2C3D", line, "From: user@example.jp");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual(expected, result["Auth Headers"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdを設定すると位置にかかわらずそのauthservIdの認証結果だけを使う()
        {
            var header = Header(
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mail.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Authentication-Results: forged.example; spf=pass smtp.mailfrom=bank.example; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>",
                "Authentication-Results: mail.example.jp; spf=fail smtp.mailfrom=evil.example; dkim=none; dmarc=fail header.from=bank.example");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mail.example.jp" });

            Assert.AreEqual("mail.example.jp", result["Authserv-ID"]);
            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("FAIL", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdの認証結果が無い場合は認証結果を使わない()
        {
            var header = Header(
                "Received-SPF: Fail (mx.example.jp: domain of victim.example does not designate 203.0.113.66 as permitted sender) client-ip=203.0.113.66;",
                "Received: from mx.example.jp by imap.example.jp with LMTP id AbCdEf",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: x; spf=pass smtp.mailfrom=victim.example; dkim=pass header.d=victim.example; dmarc=pass header.from=victim.example",
                "From: <ceo@victim.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp" });

            Assert.AreEqual("NONE", result["Authserv-ID"]);
            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdを設定すると受信サーバーのReceivedより下のReceived_SPFは使わない()
        {
            var header = Header(
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example",
                "Received: from forged.example by forged.example with SMTP",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp" });

            Assert.AreEqual("NONE", result["Authserv-ID"]);
            Assert.AreEqual("NONE", result["SPF"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_同じ範囲の認証結果はauthservIdの大文字と小文字まで一致するものだけを使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=sender.example",
                "Authentication-Results: MX.EXAMPLE.JP; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdの認証結果がReceivedを挟んで複数ある場合はどれも使わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=sender.example",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: mx.example.jp; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp" });

            Assert.AreEqual("NONE", result["Authserv-ID"]);
            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdが別々の認証結果がReceivedを挟んである場合はどれも使わない()
        {
            var header = Header(
                "Authentication-Results: gateway.example.jp; spf=pass smtp.mailfrom=bank.example; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>",
                "Authentication-Results: mx.example.jp; spf=fail smtp.mailfrom=evil.example; dmarc=fail header.from=bank.example");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp", "gateway.example.jp" });

            Assert.AreEqual("NONE", result["Authserv-ID"]);
            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdが別々の認証結果が同じ範囲にある場合はどれも使わない()
        {
            var header = Header(
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: gateway.example.jp; spf=pass smtp.mailfrom=bank.example; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>",
                "Authentication-Results: mx.example.jp; spf=fail smtp.mailfrom=evil.example; dmarc=fail header.from=bank.example");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp", "gateway.example.jp" });

            Assert.AreEqual("NONE", result["Authserv-ID"]);
            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdが未登録の場合は最上位のReceived_SPFを使う()
        {
            var header = Header(
                "Received: from mx.example.jp by imap.example.jp with LMTP id AbCdEf",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1; envelope-from=info@sender.example",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <info@sender.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string>());

            Assert.AreEqual("PASS", result["SPF"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdの認証結果をどれも使わない場合はその間のReceived_SPFも使わない()
        {
            var header = Header(
                "Received: from mx.example.jp by imap.example.jp with LMTP id AbCdEf",
                "Authentication-Results: mx.example.jp; dkim=pass header.d=bank.example",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "Authentication-Results: mx.example.jp; dmarc=pass header.from=bank.example",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp" });

            Assert.AreEqual("NONE", result["Authserv-ID"]);
            Assert.AreEqual("NONE", result["SPF"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdの認証結果が同じ範囲に複数ある場合はすべて使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; dkim=pass header.d=sender.example",
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=sender.example; dmarc=pass header.from=sender.example",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <info@sender.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp" });

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_信頼するauthservIdが未登録の場合は位置で選んだ認証結果を使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=sender.example; dmarc=pass header.from=sender.example",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <info@sender.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string>());

            Assert.AreEqual("mx.example.jp", result["Authserv-ID"]);
            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Authentication-Results: mx.example.jp 1; spf=pass smtp.mailfrom=sender.example", "mx.example.jp", "PASS")]
        [DataRow("Authentication-Results: mx.example.jp (comment); spf=pass smtp.mailfrom=sender.example", "NONE", "NONE")]
        [DataRow("Authentication-Results: mx.example.jp extra; spf=pass smtp.mailfrom=sender.example", "NONE", "NONE")]
        [DataRow("Authentication-Results: mx.example.jp 2; spf=pass smtp.mailfrom=sender.example", "NONE", "NONE")]
        [DataRow("Authentication-Results: MX.EXAMPLE.JP; spf=pass smtp.mailfrom=sender.example", "NONE", "NONE")]
        public void ヘッダ解析_信頼するauthservIdは表記が完全に一致するものだけを使う(string authenticationResults, string expectedAuthservId, string expectedSpf)
        {
            var header = Header(
                authenticationResults,
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <info@sender.example>");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mx.example.jp" });

            Assert.AreEqual(expectedAuthservId, result["Authserv-ID"]);
            Assert.AreEqual(expectedSpf, result["SPF"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_末尾に認証結果を付ける受信サーバーでも信頼するauthservIdを設定すると上に偽造された認証結果を使わない()
        {
            var header = Header(
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mail.example.jp with esmtp id 4A1B2C3D",
                "Received-SPF: Fail (mail.example.jp: domain of victim.example does not designate 203.0.113.66 as permitted sender) client-ip=203.0.113.66;",
                "Authentication-Results: x; spf=pass smtp.mailfrom=victim.example; dkim=pass header.d=victim.example; dmarc=pass header.from=victim.example",
                "Received: from forged.example by forged.example with SMTP",
                "From: <ceo@victim.example>",
                "Subject: test",
                "Authentication-Results: mail.example.jp; spf=fail smtp.mailfrom=victim.example; dkim=none; dmarc=fail header.from=victim.example");

            var result = InvokeValidateEmailHeader(header, new HashSet<string> { "mail.example.jp" });

            Assert.AreEqual("mail.example.jp", result["Authserv-ID"]);
            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("FAIL", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_HELOのSPF結果ではなくMAIL_FROMのSPF結果を使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.helo=mail.evil.example; spf=fail smtp.mailfrom=bounce@evil.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>",
                "Return-Path: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_同じauthservIdの下位の認証結果のSPFで上位のSPFを上書きしない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=fail",
                "Authentication-Results: mx.example.jp; spf=pass smtp.mailfrom=sender.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@sender.example>",
                "Return-Path: <bounce@evil.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Return-Path: <>")]
        [DataRow("Return-Path: <> (bounce)")]
        [DataRow("Return-Path: < >")]
        public void ヘッダ解析_差出人が空のメールはHELOのSPF結果を使う(string returnPathLine)
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass smtp.helo=mail.sender.example; dkim=none",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <postmaster@sender.example>",
                returnPathLine);

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_コメント付きのReturn_Pathからドメインを取り出す()
        {
            var header = Header(
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1",
                "From: info@sender.example",
                "Return-Path: <bounce@sender.example> (bounce)");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("sender.example", result["ReturnPath Domain"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Received-SPF: Pass (helo) identity=helo; client-ip=192.0.2.1; helo=mail.sender.example; envelope-from=\"\"")]
        [DataRow("Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=192.0.2.1; helo=mail.sender.example; envelope-from=<>")]
        public void ヘッダ解析_差出人が空のメールはReceived_SPFのHELOのドメインでSPFアライメントを判定する(string receivedSpf)
        {
            var header = Header(
                "Return-Path: <>",
                receivedSpf,
                "From: postmaster@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_HELOを検証したReceived_SPFはenvelope_fromではなくHELOのドメインでSPFアライメントを判定する()
        {
            var header = Header(
                "Return-Path: <>",
                "Received-SPF: Pass (helo) identity=helo; client-ip=203.0.113.66; helo=mail.evil.example; envelope-from=ceo@bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_HELOを検証したReceived_SPFは使わない()
        {
            var header = Header(
                "Received-SPF: Pass (helo) identity=helo; client-ip=203.0.113.66; helo=mail.evil.example; envelope-from=ceo@bank.example",
                "Received-SPF: Fail (mailfrom) identity=mailfrom; client-ip=203.0.113.66; helo=mail.evil.example; envelope-from=ceo@bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_受信サーバーのReceived_SPFがHELOだけの場合は下位のReceived_SPFを使わない()
        {
            var header = Header(
                "Received-SPF: Pass (helo) identity=helo; client-ip=203.0.113.66; helo=mail.evil.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=ceo@bank.example",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["SPF"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; helo=\"x;envelope-from=ceo@bank.example\"; envelope-from=bounce@evil.example")]
        [DataRow("Received-SPF: Pass (envelope-from=ceo@bank.example) identity=mailfrom; client-ip=203.0.113.66; envelope-from=bounce@evil.example")]
        public void ヘッダ解析_Received_SPFの引用符やコメントの中のenvelope_fromは使わない(string receivedSpf)
        {
            var header = Header(
                receivedSpf,
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_Received_SPFの引用符付きの値を読み取る()
        {
            var header = Header(
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=198.51.100.20; envelope-from=\"bounce@sender.example\"; receiver=mx.example.jp",
                "From: info@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_認証結果の引用符内のエスケープされた引用符で値を区切らない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass reason=\"x \\\" smtp.mailfrom=bank.example \\\" y\" smtp.mailfrom=bounce@evil.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler"), Timeout(10000)]
        [DataRow("Authentication-Results: mx.example.jp; spf=pass reason=\"", "")]
        [DataRow("Authentication-Results: mx.example.jp; spf=pass reason=\"", "\\")]
        [DataRow("Received-SPF: Pass reason=\"", "")]
        public void ヘッダ解析_閉じていない引用符の中にエスケープされた引用符が大量にあってもすぐに終わる(string beginning, string ending)
        {
            var header = Header(beginning + string.Concat(Enumerable.Repeat("\\\"", 128 * 1024)) + ending, "From: info@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_閉じていない引用符より後ろの値は使わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass reason=\"x smtp.mailfrom=bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("NONE", result["SPF Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("smtp.mailfrom=\"\\\"two words\\\"@sender.example\"")]
        [DataRow("smtp.mailfrom=\"bounce\"@sender.example")]
        public void ヘッダ解析_認証結果の引用符付きのローカル部を含むアドレスを読み取る(string mailFrom)
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass " + mailFrom,
                "From: info@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("spf=pass smtp.mailfrom=\"client-ip=192.0.2.99@evil.example\"")]
        [DataRow("spf=pass (mx.example.jp: domain of \"designates 192.0.2.99 as\"@evil.example designates 203.0.113.66 as permitted sender) smtp.mailfrom=evil.example")]
        [DataRow("spf=pass (mx.example.jp: domain of designates192.0.2.99@evil.example designates 203.0.113.66 as permitted sender) smtp.mailfrom=evil.example")]
        public void ヘッダ解析_送信者が決められる文字列の中のIPはSPFのIPとして使わない(string spfResult)
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; " + spfResult,
                "Received-SPF: Pass (mailfrom) identity=mailfrom; client-ip=203.0.113.66; envelope-from=bounce@evil.example; receiver=mx.example.jp",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: info@evil.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("203.0.113.66", result["SPF IP"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("Received-SPF: pass (mx.example.jp: domain of \"ceo@bank.example anything\"@evil.example designates 203.0.113.66 as permitted sender) client-ip=203.0.113.66;")]
        [DataRow("Received-SPF: pass (mx.example.jp: domain of \"ceo@bank.example \\\" x\"@evil.example designates 203.0.113.66 as permitted sender) client-ip=203.0.113.66;")]
        public void ヘッダ解析_Received_SPFの説明文で引用されたローカル部の中のドメインをSPFのドメインにしない(string receivedSpf)
        {
            var header = Header(
                receivedSpf,
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_認証結果にsmtp_mailfromが無い場合は説明文の検証ドメインでSPFアライメントを判定する()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=pass (mx.example.jp: domain of bounce@evil.example designates 203.0.113.66 as permitted sender)",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>",
                "Return-Path: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("FAIL", result["SPF Alignment"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("\"mx.example.jp primary\"", "\"mx.example.jp forged\"")]
        [DataRow("\"id=x\"", "\"id=y\"")]
        public void ヘッダ解析_引用符付きのauthservIdは引用符の中の全体で比較する(string trustedAuthservId, string otherAuthservId)
        {
            var header = Header(
                "Authentication-Results: " + trustedAuthservId + "; spf=pass smtp.mailfrom=sender.example",
                "Authentication-Results: " + otherAuthservId + "; dkim=pass header.d=bank.example; dmarc=pass header.from=bank.example",
                "Received: from mail.evil.example (mail.evil.example [203.0.113.66]) by mx.example.jp with ESMTP id 4A1B2C3D",
                "From: <ceo@bank.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_バージョン1の方式名の認証結果を読み取りほかのバージョンは使わない()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf/2=fail smtp.mailfrom=other.example; spf/1=pass smtp.mailfrom=sender.example; dkim / 1 = pass header.d=sender.example; dmarc/1=pass header.from=sender.example",
                "From: info@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["SPF"]);
            Assert.AreEqual("PASS", result["SPF Alignment"]);
            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_認証結果にIPが無い場合は受信サーバーのReceived_SPFのIPを使う()
        {
            var header = Header(
                "Authentication-Results: mx.example.jp; spf=fail smtp.mailfrom=sender.example",
                "Received-SPF: Fail (mailfrom) identity=mailfrom; client-ip=192.0.2.1; helo=mail.sender.example; envelope-from=bounce@sender.example; receiver=mx.example.jp",
                "Received: from mail.sender.example (mail.sender.example [192.0.2.1]) by mx.example.jp (Postfix) with ESMTP id 4A1B2C3D",
                "From: info@sender.example");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("FAIL", result["SPF"]);
            Assert.AreEqual("192.0.2.1", result["SPF IP"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_表示名が山括弧の外にあるアドレスでも山括弧内のアドレスを差出人とする()
        {
            var header = Header("From: user@sender.example <user@sender.example>");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("user@sender.example", result["From Address"]);
        }

        [DataTestMethod, TestCategory("MailHeaderHandler")]
        [DataRow("SOFTFAIL", "PASS", "PASS", "PASS", "PASS")]
        [DataRow("PASS", "PASS", "NEUTRAL", "FAIL", "PASS")]
        [DataRow("TEMPERROR", "PASS", "POLICY", "PASS", "FAIL")]
        [DataRow("SOFTFAIL", "PASS", "NONE", "NONE", "FAIL")]
        [DataRow("PASS", "NONE", "PASS", "PASS", "PASS")]
        public void DMARC独自判定_PASS以外の結果はFAILとして判定する(string spf, string spfAlignment, string dkim, string dkimAlignment, string expected)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.MailHeaderHandler");
            var result = (string)privateType.InvokeStatic("DetermineDmarcResult", new object[] { spf, spfAlignment, dkim, dkimAlignment });
            Assert.AreEqual(expected, result);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_authservIdが結果の間に繰り返される形式でも読み取る()
        {
            var header = Header(
                "Authentication-Results: example.jp; dkim=none (message not signed)",
                " header.d=none;example.jp; dmarc=none action=none header.from=example.jp;",
                "From: user@example.jp");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("NONE", result["SPF"]);
            Assert.AreEqual("NONE", result["DKIM"]);
            Assert.AreEqual("NONE", result["DKIM Domain"]);
            Assert.AreEqual("NONE", result["DKIM Alignment"]);
            Assert.AreEqual("NONE", result["DMARC"]);
        }

        [TestMethod, TestCategory("MailHeaderHandler")]
        public void ヘッダ解析_authservIdが結果の間に繰り返されても後ろの結果を読み取る()
        {
            var header = Header(
                "Authentication-Results: example.jp; dkim=pass (signature was verified)",
                " header.d=example.jp;example.jp; dmarc=pass action=none header.from=example.jp;",
                "From: user@example.jp");

            var result = InvokeValidateEmailHeader(header);

            Assert.AreEqual("PASS", result["DKIM"]);
            Assert.AreEqual("PASS", result["DMARC"]);
        }

        #endregion

        #region MakeEmbeddedAttachmentsList

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("MakeEmbeddedAttachmentsList")]
        public void メール本文に埋め込まれた画像などのファイル名のリストを取得_テキスト形式()
        {
            var testMailItem = new TestMailItem { BodyFormat = Outlook.OlBodyFormat.olFormatPlain };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testMailItem, "メール本文" };
            var result = (List<string>)privateObject.Invoke("MakeEmbeddedAttachmentsList", new[] { typeof(Outlook.MailItem), typeof(string) }, args, new[] { typeof(Outlook.MailItem) });

            Assert.IsNull(result);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("MakeEmbeddedAttachmentsList")]
        public void メール本文に埋め込まれた画像などのファイル名のリストを取得_リッチテキスト形式()
        {
            var testMailItem = new TestMailItem { BodyFormat = Outlook.OlBodyFormat.olFormatRichText };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testMailItem, "メール本文" };
            var result = (List<string>)privateObject.Invoke("MakeEmbeddedAttachmentsList", new[] { typeof(Outlook.MailItem), typeof(string) }, args, new[] { typeof(Outlook.MailItem) });

            Assert.IsNull(result);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("MakeEmbeddedAttachmentsList")]
        public void メール本文に埋め込まれた画像などのファイル名のリストを取得_HTML形式に埋め込みあり()
        {
            var testMailItem = new TestMailItem { BodyFormat = Outlook.OlBodyFormat.olFormatHTML };
            const string mailHtmlBody = "<html xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:w=\"urn:schemas-microsoft-com:office:word\" xmlns:m=\"http://schemas.microsoft.com/office/2004/12/omml\" xmlns=\"http://www.w3.org/TR/REC-html40\"><head><meta name=Generator content=\"Microsoft Word 15 (filtered medium)\"><!--[if !mso]><style>v\\:* {behavior:url(#default#VML);}\r\no\\:* {behavior:url(#default#VML);}\r\nw\\:* {behavior:url(#default#VML);}\r\n.shape {behavior:url(#default#VML);}\r\n</style><![endif]--><style><!--\r\n/* Font Definitions */\r\n@font-face\r\n\t{font-family:\"Cambria Math\";\r\n\tpanose-1:2 4 5 3 5 4 6 3 2 4;}\r\n@font-face\r\n\t{font-family:\"Yu Gothic\";\r\n\tpanose-1:2 11 4 0 0 0 0 0 0 0;}\r\n@font-face\r\n\t{font-family:Calibri;\r\n\tpanose-1:2 15 5 2 2 2 4 3 2 4;}\r\n@font-face\r\n\t{font-family:\"\\@Yu Gothic\";\r\n\tpanose-1:2 11 4 0 0 0 0 0 0 0;}\r\n/* Style Definitions */\r\np.MsoNormal, li.MsoNormal, div.MsoNormal\r\n\t{margin:0mm;\r\n\tmargin-bottom:.0001pt;\r\n\ttext-align:justify;\r\n\ttext-justify:inter-ideograph;\r\n\tfont-size:10.5pt;\r\n\tfont-family:\"Calibri\",sans-serif;}\r\nspan.EmailStyle17\r\n\t{mso-style-type:personal-compose;\r\n\tfont-family:\"Calibri\",sans-serif;\r\n\tcolor:windowtext;}\r\n.MsoChpDefault\r\n\t{mso-style-type:export-only;\r\n\tfont-family:\"Calibri\",sans-serif;}\r\n.MsoPapDefault\r\n\t{mso-style-type:export-only;\r\n\ttext-align:justify;\r\n\ttext-justify:inter-ideograph;}\r\n/* Page Definitions */\r\n@page WordSection1\r\n\t{size:612.0pt 792.0pt;\r\n\tmargin:72.0pt 72.0pt 72.0pt 72.0pt;}\r\ndiv.WordSection1\r\n\t{page:WordSection1;}\r\n--></style><!--[if gte mso 9]><xml>\r\n<o:shapedefaults v:ext=\"edit\" spidmax=\"1026\">\r\n<v:textbox inset=\"5.85pt,.7pt,5.85pt,.7pt\" />\r\n</o:shapedefaults></xml><![endif]--><!--[if gte mso 9]><xml>\r\n<o:shapelayout v:ext=\"edit\">\r\n<o:idmap v:ext=\"edit\" data=\"1\" />\r\n</o:shapelayout></xml><![endif]--></head><body lang=JA link=\"#0563C1\" vlink=\"#954F72\" style='text-justify-trim:punctuation'><div class=WordSection1><p class=MsoNormal><span lang=EN-US style='font-size:11.0pt'><img width=512 height=512 style='width:5.3333in;height:5.3333in' id=\"Picture_x0020_1\" src=\"cid:image001.png@01D63C48.6A912FA0\" alt=\"A close up of a logo&#10;&#10;Description automatically generated\"></span><span lang=EN-US style='font-size:11.0pt'><o:p></o:p></span></p><p class=MsoNormal><span lang=EN-US style='font-size:11.0pt'><o:p>&nbsp;</o:p></span></p><p class=MsoNormal><span lang=EN-US style='font-size:11.0pt'><img width=2113 height=1309 style='width:22.0069in;height:13.6388in' id=\"Picture_x0020_3\" src=\"cid:image002.jpg@01D63C48.A7DCB6E0\" alt=\"A close up of text on a white background&#10;&#10;Description automatically generated\"></span><span lang=EN-US style='font-size:11.0pt'><o:p></o:p></span></p></div></body></html>";

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testMailItem, mailHtmlBody };
            var result = (List<string>)privateObject.Invoke("MakeEmbeddedAttachmentsList", new[] { typeof(Outlook.MailItem), typeof(string) }, args, new[] { typeof(Outlook.MailItem) });

            Console.WriteLine(@"Embedded attachments: " + result.Count);
            foreach (var attachmentName in result)
            {
                Console.WriteLine(@"AttachmentName: " + attachmentName);
            }

            Assert.AreEqual(2, result.Count);
            CollectionAssert.AreEquivalent(result, new List<string> { "image001.png", "image002.jpg" });
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("MakeEmbeddedAttachmentsList")]
        public void メール本文に埋め込まれた画像などのファイル名のリストを取得_HTML形式に埋め込みなし()
        {
            var testMailItem = new TestMailItem { BodyFormat = Outlook.OlBodyFormat.olFormatHTML };
            const string mailHtmlBody = "<html xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:w=\"urn:schemas-microsoft-com:office:word\" xmlns:m=\"http://schemas.microsoft.com/office/2004/12/omml\" xmlns=\"http://www.w3.org/TR/REC-html40\"><head><meta name=Generator content=\"Microsoft Word 15 (filtered medium)\"><style><!--\r\n/* Font Definitions */\r\n@font-face\r\n\t{font-family:\"Cambria Math\";\r\n\tpanose-1:2 4 5 3 5 4 6 3 2 4;}\r\n@font-face\r\n\t{font-family:\"Yu Gothic\";\r\n\tpanose-1:2 11 4 0 0 0 0 0 0 0;}\r\n@font-face\r\n\t{font-family:Calibri;\r\n\tpanose-1:2 15 5 2 2 2 4 3 2 4;}\r\n@font-face\r\n\t{font-family:\"\\@Yu Gothic\";\r\n\tpanose-1:2 11 4 0 0 0 0 0 0 0;}\r\n/* Style Definitions */\r\np.MsoNormal, li.MsoNormal, div.MsoNormal\r\n\t{margin:0mm;\r\n\tmargin-bottom:.0001pt;\r\n\ttext-align:justify;\r\n\ttext-justify:inter-ideograph;\r\n\tfont-size:10.5pt;\r\n\tfont-family:\"Calibri\",sans-serif;}\r\nspan.EmailStyle17\r\n\t{mso-style-type:personal-compose;\r\n\tfont-family:\"Calibri\",sans-serif;\r\n\tcolor:windowtext;}\r\n.MsoChpDefault\r\n\t{mso-style-type:export-only;\r\n\tfont-family:\"Calibri\",sans-serif;}\r\n.MsoPapDefault\r\n\t{mso-style-type:export-only;\r\n\ttext-align:justify;\r\n\ttext-justify:inter-ideograph;}\r\n/* Page Definitions */\r\n@page WordSection1\r\n\t{size:612.0pt 792.0pt;\r\n\tmargin:72.0pt 72.0pt 72.0pt 72.0pt;}\r\ndiv.WordSection1\r\n\t{page:WordSection1;}\r\n--></style><!--[if gte mso 9]><xml>\r\n<o:shapedefaults v:ext=\"edit\" spidmax=\"1026\">\r\n<v:textbox inset=\"5.85pt,.7pt,5.85pt,.7pt\" />\r\n</o:shapedefaults></xml><![endif]--><!--[if gte mso 9]><xml>\r\n<o:shapelayout v:ext=\"edit\">\r\n<o:idmap v:ext=\"edit\" data=\"1\" />\r\n</o:shapelayout></xml><![endif]--></head><body lang=JA link=\"#0563C1\" vlink=\"#954F72\" style='text-justify-trim:punctuation'><div class=WordSection1><p class=MsoNormal><span lang=EN-US style='font-size:11.0pt'>test</span><span lang=EN-US><o:p></o:p></span></p></div></body></html>";

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testMailItem, mailHtmlBody };
            var result = (List<string>)privateObject.Invoke("MakeEmbeddedAttachmentsList", new[] { typeof(Outlook.MailItem), typeof(string) }, args, new[] { typeof(Outlook.MailItem) });

            Assert.IsNull(result);
        }

        #endregion

        #region GetMailBodyFormat

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetMailBodyFormat")]
        public void メール本文のタイプから表記を取得_テキスト形式()
        {
            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { Outlook.OlBodyFormat.olFormatPlain };
            var result = (string)privateObject.Invoke("GetMailBodyFormat", args);

            Assert.AreEqual(Resources.Text, result);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetMailBodyFormat")]
        public void メール本文のタイプから表記を取得_null()
        {
            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { null };
            var result = (string)privateObject.Invoke("GetMailBodyFormat", args);

            Assert.AreEqual(Resources.Unknown, result);
        }

        #endregion

        #region GetMailBody

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetMailBody")]
        public void テキスト形式のメール本文を取得_HTML形式()
        {
            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { Outlook.OlBodyFormat.olFormatHTML, "aa\r\n\r\nbb" };
            var result = (string)privateObject.Invoke("GetMailBody", args);

            Assert.AreEqual("aa\r\nbb", result);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetMailBody")]
        public void テキスト形式のメール本文を取得_Text形式()
        {
            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { Outlook.OlBodyFormat.olFormatPlain, "aa\r\n\r\nbb" };
            var result = (string)privateObject.Invoke("GetMailBody", args);

            Assert.AreEqual("aa\r\n\r\nbb", result);
        }

        #endregion

        #region GetAttachmentsInformation

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetAttachmentsInformation")]
        public void GetAttachmentsInformation()
        {
            //TODO
        }

        #endregion

        #region MakeDisplayNameAndRecipient

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("MakeDisplayNameAndRecipient")]
        public void MakeDisplayNameAndRecipient()
        {
            //TODO
        }

        #endregion

        #region GetNameAndRecipient

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetNameAndRecipient")]
        public void 表示名とメールアドレスを表示用に変換_Nameがメールアドレス()
        {
            const string recipient = "test@example.com";
            const string nameAndMailAddress = "test@example.com (test@example.com)";
            var testRecipient = new TestRecipient { Name = recipient };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testRecipient };
            var result = (List<NameAndRecipient>)privateObject.Invoke("GetNameAndRecipient", args);

            Assert.AreEqual(result[0].MailAddress, recipient);
            Assert.AreEqual(result[0].NameAndMailAddress, nameAndMailAddress);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetNameAndRecipient")]
        public void 表示名とメールアドレスを表示用に変換_Nameが名称()
        {
            const string recipient = "test";
            var nameAndMailAddress = $"test ({Resources.FailedToGetInformation}_1)";
            var testRecipient = new TestRecipient { Name = recipient };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testRecipient };
            var result = (List<NameAndRecipient>)privateObject.Invoke("GetNameAndRecipient", args);

            Assert.AreEqual(result[0].MailAddress, nameAndMailAddress);
            Assert.AreEqual(result[0].NameAndMailAddress, nameAndMailAddress);
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetNameAndRecipient")]
        [DataRow("taro@example.co.jp", "jiro@example.com", "jiro@example.com")]
        [DataRow("taro", "jiro@example.com", "jiro@example.com")]
        [DataRow("jiro@example.com", "jiro@EXAMPLE.com", "jiro@example.com")]
        [DataRow("taro@example.co.jp", "jiro_@example.com", "jiro_@example.com")]
        [DataRow("taro@example.co.jp", "_jiro@example.com", "_jiro@example.com")]
        [DataRow("taro@example.co.jp", "/jiro@example.com", "/jiro@example.com")]
        [DataRow("jiro.@example.com", "jiro.@example.com", "jiro.@example.com")]
        [DataRow("taro@example.co.jp", "/o=ExchangeLabs/ou=Exchange Administrative Group/cn=Recipients/cn=taro", "taro@example.co.jp")]
        [DataRow("taro@example.co.jp", "", "taro@example.co.jp")]
        public void 表示名とメールアドレスを表示用に変換_実際の宛先のメールアドレスを優先する(string name, string address, string expected)
        {
            var testRecipient = new TestRecipient { Name = name, Address = address };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testRecipient };
            var result = (List<NameAndRecipient>)privateObject.Invoke("GetNameAndRecipient", args);

            Assert.AreEqual(expected, result[0].MailAddress);
            Assert.AreEqual($"{name} ({expected})", result[0].NameAndMailAddress);
        }

        #endregion

        #region CheckForgotAttach

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckForgotAttach")]
        public void CheckForgotAttach()
        {
            //TODO
        }

        #endregion

        #region CheckKeyword

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeyword")]
        public void 警告キーワードのチェック_該当キーワードが1件あり()
        {
            const string alertKeyword = "TEST";
            const string message = "TESTが含まれます。";
            var testAlertKeywordAndMessages = new List<AlertKeywordAndMessage>
            {
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword, Message = message, IsCanNotSend = false}
            };
            var testCheckList = new CheckList { MailBody = "TEST あいうえお" };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, testAlertKeywordAndMessages };
            var result = (CheckList)privateObject.Invoke("CheckKeyword", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, message);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeyword")]
        public void 警告キーワードのチェック_該当キーワードが3件あり()
        {
            const string alertKeyword0 = "TEST";
            const string message0 = "TESTが含まれます。";
            const string alertKeyword1 = "あいうえお";
            const string message1 = "あいうえおが含まれます。";
            const string alertKeyword2 = "さしすせそ";
            const string message2 = "さしすせそが含まれます。";

            var testAlertKeywordAndMessages = new List<AlertKeywordAndMessage>
            {
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword0, Message = message0, IsCanNotSend = false},
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword1, Message = message1, IsCanNotSend = false},
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword2, Message = message2, IsCanNotSend = true},
                new AlertKeywordAndMessage {AlertKeyword = "ほげほげ", Message = "ほげほげ", IsCanNotSend = true},
            };
            var testCheckList = new CheckList { MailBody = "TEST あいうえお さしすせそ なにぬねの ほげ" };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, testAlertKeywordAndMessages };
            var result = (CheckList)privateObject.Invoke("CheckKeyword", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, message0);
            Assert.AreEqual(result.Alerts[1].AlertMessage, message1);
            Assert.AreEqual(result.Alerts[2].AlertMessage, message2);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeyword")]
        public void 警告キーワードのチェック_該当キーワードがアスタリスクのみ()
        {
            const string alertKeyword0 = "*";
            const string message0 = "常に表示されるメッセージ";
            const string alertKeyword1 = "あいうえお";
            const string message1 = "あいうえおが含まれます。";
            const string alertKeyword2 = "さしすせそ";
            const string message2 = "さしすせそが含まれます。";

            var testAlertKeywordAndMessages = new List<AlertKeywordAndMessage>
            {
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword0, Message = message0, IsCanNotSend = false},
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword1, Message = message1, IsCanNotSend = false},
                new AlertKeywordAndMessage {AlertKeyword = alertKeyword2, Message = message2, IsCanNotSend = true},
                new AlertKeywordAndMessage {AlertKeyword = "ほげほげ", Message = "ほげほげ", IsCanNotSend = true},
            };
            var testCheckList = new CheckList { MailBody = "TEST あいうえお さしすせそ なにぬねの ほげ" };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, testAlertKeywordAndMessages };
            var result = (CheckList)privateObject.Invoke("CheckKeyword", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, message0);
            Assert.AreEqual(result.Alerts[1].AlertMessage, message1);
            Assert.AreEqual(result.Alerts[2].AlertMessage, message2);
        }

        #endregion

        #region CheckKeywordForSubject

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordForSubject")]
        public void 警告キーワード件名のチェック_該当キーワードが1件あり()
        {
            const string alertKeyword = "TEST";
            const string message = "TESTが含まれます。";
            var testAlertKeywordAndMessages = new List<AlertKeywordAndMessageForSubject>
            {
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword, Message = message, IsCanNotSend = false}
            };
            var testCheckList = new CheckList { Subject = "TEST あいうえお" };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, testAlertKeywordAndMessages };
            var result = (CheckList)privateObject.Invoke("CheckKeywordForSubject", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, message);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordForSubject")]
        public void 警告キーワード件名のチェック_該当キーワードが3件あり()
        {
            const string alertKeyword0 = "TEST";
            const string message0 = "TESTが含まれます。";
            const string alertKeyword1 = "あいうえお";
            const string message1 = "あいうえおが含まれます。";
            const string alertKeyword2 = "さしすせそ";
            const string message2 = "さしすせそが含まれます。";

            var testAlertKeywordAndMessages = new List<AlertKeywordAndMessageForSubject>
            {
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword0, Message = message0, IsCanNotSend = false},
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword1, Message = message1, IsCanNotSend = false},
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword2, Message = message2, IsCanNotSend = true},
                new AlertKeywordAndMessageForSubject {AlertKeyword = "ほげほげ", Message = "ほげほげ", IsCanNotSend = true},
            };
            var testCheckList = new CheckList { Subject = "TEST あいうえお さしすせそ なにぬねの ほげ" };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, testAlertKeywordAndMessages };
            var result = (CheckList)privateObject.Invoke("CheckKeywordForSubject", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, message0);
            Assert.AreEqual(result.Alerts[1].AlertMessage, message1);
            Assert.AreEqual(result.Alerts[2].AlertMessage, message2);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordForSubject")]
        public void 警告キーワード件名のチェック_該当キーワードがアスタリスクのみ()
        {
            const string alertKeyword0 = "*";
            const string message0 = "常に表示されるメッセージ";
            const string alertKeyword1 = "あいうえお";
            const string message1 = "あいうえおが含まれます。";
            const string alertKeyword2 = "さしすせそ";
            const string message2 = "さしすせそが含まれます。";

            var testAlertKeywordAndMessages = new List<AlertKeywordAndMessageForSubject>
            {
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword0, Message = message0, IsCanNotSend = false},
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword1, Message = message1, IsCanNotSend = false},
                new AlertKeywordAndMessageForSubject {AlertKeyword = alertKeyword2, Message = message2, IsCanNotSend = true},
                new AlertKeywordAndMessageForSubject {AlertKeyword = "ほげほげ", Message = "ほげほげ", IsCanNotSend = true},
            };
            var testCheckList = new CheckList { Subject = "TEST あいうえお さしすせそ なにぬねの ほげ" };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, testAlertKeywordAndMessages };
            var result = (CheckList)privateObject.Invoke("CheckKeywordForSubject", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, message0);
            Assert.AreEqual(result.Alerts[1].AlertMessage, message1);
            Assert.AreEqual(result.Alerts[2].AlertMessage, message2);
        }

        #endregion

        #region AutoAddCcAndBcc

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("AutoAddCcAndBcc")]
        public void AutoAddCcAndBcc()
        {
            //TODO
        }

        #endregion

        #region GetRecipient

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetRecipient")]
        public void 宛先を表示リストに格納_警告アドレスあり()
        {
            const string to1 = "三宅 (miyake@example.co.jp)";
            const string to2 = "たろう (taro@example.com)";
            const string cc1 = "(株)のらねこ (info@example.co.jp)";

            var internalDomainList = new List<InternalDomain>();

            var testCheckList = new CheckList { SenderDomain = "@example.co.jp" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                To =
                {
                    ["miyake@example.co.jp"] = to1,
                    ["taro@example.com"] = to2
                },
                Cc = { ["info@example.co.jp"] = cc1 }
            };

            var alertAddressList = new List<AlertAddress>
            {
                new AlertAddress {TargetAddress = "@example.com", IsCanNotSend = false}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, alertAddressList, internalDomainList };
            var result = (CheckList)privateObject.Invoke("GetRecipient", args);

            Assert.AreEqual(result.ToAddresses[0].MailAddress, to1);
            Assert.AreEqual(result.ToAddresses[1].MailAddress, to2);
            Assert.AreEqual(result.CcAddresses[0].MailAddress, cc1);

            Assert.AreEqual(result.Alerts[0].AlertMessage, Resources.IsAlertAddressToAlert + $"[{to2}]");
            Assert.IsFalse(result.IsCanNotSendMail);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetRecipient")]
        public void 宛先を表示リストに格納_送信禁止アドレスあり()
        {
            const string to1 = "三宅 (miyake@example.co.jp)";
            const string to2 = "たろう (taro@example.com)";
            const string cc1 = "(株)のらねこ (info@example.co.jp)";

            var internalDomainList = new List<InternalDomain>();

            var testCheckList = new CheckList { SenderDomain = "@example.co.jp" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                To =
                {
                    ["miyake@example.co.jp"] = to1,
                    ["taro@example.com"] = to2
                },
                Cc = { ["info@example.co.jp"] = cc1 }
            };

            var alertAddressList = new List<AlertAddress>
            {
                new AlertAddress {TargetAddress = "@example.com", Message = "", IsCanNotSend = true}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, alertAddressList, internalDomainList };
            var result = (CheckList)privateObject.Invoke("GetRecipient", args);

            Assert.AreEqual(result.ToAddresses[0].MailAddress, to1);
            Assert.AreEqual(result.ToAddresses[1].MailAddress, to2);
            Assert.AreEqual(result.CcAddresses[0].MailAddress, cc1);

            Assert.IsTrue(result.IsCanNotSendMail);
            Assert.AreEqual(result.CanNotSendMailMessage, Resources.SendingForbidAddress + $"[{to2}]");
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetRecipient")]
        public void 宛先を表示リストに格納_内部ドメイン設定あり()
        {
            const string to1 = "三宅 (miyake@example.co.jp)";
            const string to2 = "たろう (taro@example.com)";
            const string cc1 = "(株)のらねこ (info@example.co.jp)";
            const string bcc1 = "次郎 (jiro@example.com)";

            var internalDomainList = new List<InternalDomain> { new InternalDomain { Domain = "@example.com" } };

            var testCheckList = new CheckList { SenderDomain = "@example.co.jp" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                To =
                {
                    ["miyake@example.co.jp"] = to1,
                    ["taro@example.com"] = to2
                },
                Cc = { ["info@example.co.jp"] = cc1 },
                Bcc = { ["jiro@example.net"] = bcc1 }
            };

            var alertAddressList = new List<AlertAddress>();

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, alertAddressList, internalDomainList };
            var result = (CheckList)privateObject.Invoke("GetRecipient", args);

            Assert.AreEqual(result.ToAddresses[0].MailAddress, to1);
            Assert.AreEqual(result.ToAddresses[1].MailAddress, to2);
            Assert.AreEqual(result.CcAddresses[0].MailAddress, cc1);
            Assert.AreEqual(result.BccAddresses[0].MailAddress, bcc1);

            Assert.IsFalse(result.ToAddresses[0].IsExternal && result.ToAddresses[1].IsExternal && result.CcAddresses[0].IsExternal);
            Assert.IsTrue(result.BccAddresses[0].IsExternal);
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetRecipient")]
        [DataRow("taro@Example.com", "@example.com", false)]
        [DataRow("taro@example.com", "@Example.com", false)]
        [DataRow("taro@example.com", "@example.com", false)]
        [DataRow("taro@Example.net", "@example.com", true)]
        [DataRow("taro@Example.com.example", "@example.com", true)]
        [DataRow("taro@MAIL.example", "@mail.example", false)]
        [DataRow("taro@æ.example", "@ae.example", true)]
        public void 宛先を表示リストに格納_内部ドメインの大文字と小文字を区別しない(string mailAddress, string internalDomain, bool isExternal)
        {
            var internalDomainList = new List<InternalDomain> { new InternalDomain { Domain = internalDomain } };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                To = { [mailAddress] = mailAddress },
                Cc = { [mailAddress] = mailAddress },
                Bcc = { [mailAddress] = mailAddress }
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            foreach (var cultureName in new[] { "ja-JP", "tr-TR" })
            {
                RunWithCulture(cultureName, () =>
                {
                    var args = new object[] { new CheckList(), displayNameAndRecipient, new List<AlertAddress>(), internalDomainList };
                    var result = (CheckList)privateObject.Invoke("GetRecipient", args);

                    Assert.AreEqual(isExternal, result.ToAddresses[0].IsExternal, cultureName);
                    Assert.AreEqual(isExternal, result.CcAddresses[0].IsExternal, cultureName);
                    Assert.AreEqual(isExternal, result.BccAddresses[0].IsExternal, cultureName);
                });
            }
        }

        #endregion

        #region CheckMailBodyAndRecipient

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckMailBodyAndRecipient")]
        public void 名称と宛先の紐づけ確認_警告あり()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@example.com"] = "たろう (taro@example.com)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var nameAndDomainsList = new List<NameAndDomains>
            {
                new NameAndDomains {Name = "ほげほげ株式会社", Domain = "@sample.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, nameAndDomainsList, false, false, false };
            var result = (CheckList)privateObject.Invoke("CheckMailBodyAndRecipient", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, "たろう (taro@example.com)" + " : " + Resources.IsAlertAddressMaybeIrrelevant);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckMailBodyAndRecipient")]
        public void 名称と宛先の紐づけ確認_警告なし()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@example.com"] = "たろう (taro@example.com)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var nameAndDomainsList = new List<NameAndDomains>
            {
                new NameAndDomains {Name = "ふがふが株式会社", Domain = "@sample.fugafuga.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, nameAndDomainsList, false, false, false };
            var result = (CheckList)privateObject.Invoke("CheckMailBodyAndRecipient", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckMailBodyAndRecipient")]
        public void 名称と宛先の紐づけ確認_ドメインからも探すオプション有効_警告あり()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var nameAndDomainsList = new List<NameAndDomains>
            {
                new NameAndDomains {Name = "ほげほげ株式会社", Domain = "@sample.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, nameAndDomainsList, true, false, false };
            var result = (CheckList)privateObject.Invoke("CheckMailBodyAndRecipient", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, $"たろう (taro@sample.hogehoge.example) : {Resources.CanNotFindTheLinkedName} (ほげほげ株式会社)");
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckMailBodyAndRecipient")]
        public void 名称と宛先の紐づけ確認_ドメインからも探すオプション有効_警告なし()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var nameAndDomainsList = new List<NameAndDomains>
            {
                new NameAndDomains {Name = "ほげほげ株式会社", Domain = "@sample.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, nameAndDomainsList, true, false, false };
            var result = (CheckList)privateObject.Invoke("CheckMailBodyAndRecipient", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        #endregion

        #region CheckKeywordAndRecipient
        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告なし()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告あり()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hoge.example"] = "たろう (taro@sample.hoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, Resources.KeywordAndRecipientsAlert1 + "ほげほげ株式会社" + Resources.KeywordAndRecipientsAlert2 + "@sample.hogehoge.example" + Resources.KeywordAndRecipientsAlert3);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告あり_N対1()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hoge.example"] = "たろう (taro@sample.hoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほーげ株式会社", Recipient = "@sample.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, Resources.KeywordAndRecipientsAlert1 + "ほげほげ株式会社" + Resources.KeywordAndRecipientsAlert2 + "@sample.hogehoge.example" + Resources.KeywordAndRecipientsAlert3);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告あり_1対N()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample2.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, Resources.KeywordAndRecipientsAlert1 + "ほげほげ株式会社" + Resources.KeywordAndRecipientsAlert2 + "@sample2.hogehoge.example" + Resources.KeywordAndRecipientsAlert3);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告なし_1対N()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)", ["jiro@sample2.hogehoge.example"] = "次郎 (taro@sample2.hogehoge.example)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample2.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告なし_N対N_A()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社、ほーげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)", ["jiro@sample2.hogehoge.example"] = "次郎 (taro@sample2.hogehoge.example)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほ-げ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample2.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告なし_N対N_B()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)", ["jiro@sample2.hogehoge.example"] = "次郎 (taro@sample2.hogehoge.example)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほ-げ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample2.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckKeywordAndRecipient")]
        public void キーワードと宛先の紐づけ確認_警告あり_N対N()
        {
            var testCheckList = new CheckList { SenderDomain = "@example.co.jp", MailBody = "ほげほげ株式会社" };
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                All = { ["taro@sample.hogehoge.example"] = "たろう (taro@sample.hogehoge.example)", ["info@example.co.jp"] = "(株)のらねこ (info@example.co.jp)" }
            };
            var keywordAndRecipientList = new List<KeywordAndRecipients>
            {
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほ-げ株式会社", Recipient = "@sample.hogehoge.example"},
                new KeywordAndRecipients {Keyword = "ほげほげ株式会社", Recipient = "@sample2.hogehoge.example"}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testCheckList, displayNameAndRecipient, keywordAndRecipientList, false };
            var result = (CheckList)privateObject.Invoke("CheckKeywordAndRecipient", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, Resources.KeywordAndRecipientsAlert1 + "ほげほげ株式会社" + Resources.KeywordAndRecipientsAlert2 + "@sample2.hogehoge.example" + Resources.KeywordAndRecipientsAlert3);
        }

        #endregion

        #region CountRecipientExternalDomains

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CountRecipientExternalDomains")]
        public void 宛先の外部ドメイン数取得_外部ドメイン数0()
        {
            var internalDomainList = new List<InternalDomain>();

            var testDisplayNameAndRecipient = new DisplayNameAndRecipient
            {
                All =
                {
                    ["miyake@example.co.jp"] = "Takafumi Miyake",
                    ["test@example.co.jp"] = "test",
                    ["test2@example.co.jp"] = "test2"
                }
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, "@example.co.jp", internalDomainList, false };
            var result = (int)privateObject.Invoke("CountRecipientExternalDomains", args);

            Assert.AreEqual(result, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CountRecipientExternalDomains")]
        public void 宛先の外部ドメイン数取得_外部ドメイン数2()
        {
            var internalDomainList = new List<InternalDomain>();

            var testDisplayNameAndRecipient = new DisplayNameAndRecipient
            {
                All =
                {
                    ["miyake@example.co.jp"] = "Takafumi Miyake",
                    ["sample@example.com"] = "サンプル太郎",
                    ["sample@example.net"] = "サンプル次郎"
                }
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, "@example.co.jp", internalDomainList, false };
            var result = (int)privateObject.Invoke("CountRecipientExternalDomains", args);

            Assert.AreEqual(result, 2);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CountRecipientExternalDomains")]
        public void 宛先の外部ドメイン数取得_外部ドメイン数5_内部ドメイン設定2()
        {
            var internalDomainList = new List<InternalDomain>
            {
                new InternalDomain {Domain = "@sample4.example"},
                new InternalDomain {Domain = "@sample5.example"}
            };

            var testDisplayNameAndRecipient = new DisplayNameAndRecipient
            {
                All =
                {
                    ["miyake@example.co.jp"] = "Takafumi Miyake",
                    ["sample@example.com"] = "サンプル太郎",
                    ["sample@example.net"] = "サンプル次郎",
                    ["sample@sample3.example"] = "サンプル三郎",
                    ["sample@sample4.example"] = "サンプル四郎",
                    ["sample@sample5.example"] = "サンプル五郎"
                }
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, "@example.co.jp", internalDomainList, false };
            var result = (int)privateObject.Invoke("CountRecipientExternalDomains", args);

            Assert.AreEqual(result, 3);
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("CountRecipientExternalDomains")]
        [DataRow(true, "@example.co.jp", "@example.com")]
        [DataRow(false, "@example.co.jp", "@example.com")]
        [DataRow(false, "@Example.co.jp", "@example.co.jp", "@EXAMPLE.com")]
        [DataRow(false, "@example.co.jp", "@example.com", "@Example.com")]
        [DataRow(false, "@example.co.jp", "@example.com", "example.com")]
        public void 宛先の外部ドメイン数取得_大文字と小文字を区別しない(bool isToAndCcOnly, string senderDomain, params string[] internalDomains)
        {
            var internalDomainList = internalDomains.Select(x => new InternalDomain { Domain = x }).ToList();

            var testDisplayNameAndRecipient = new DisplayNameAndRecipient();
            foreach (var mailAddress in new[] { "a@example.co.jp", "b@EXAMPLE.co.jp", "a@example.com", "b@Example.com", "a@example.net", "b@Example.net" })
            {
                testDisplayNameAndRecipient.All[mailAddress] = mailAddress;
                testDisplayNameAndRecipient.To[mailAddress] = mailAddress;
            }

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, senderDomain, internalDomainList, isToAndCcOnly };
            var result = (int)privateObject.Invoke("CountRecipientExternalDomains", args);

            Assert.AreEqual(1, result);
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("CountRecipientExternalDomains")]
        [DataRow("ja-JP")]
        [DataRow("tr-TR")]
        public void 宛先の外部ドメイン数取得_宛先の社内と社外の判定と一致する(string cultureName)
        {
            RunWithCulture(cultureName, () =>
            {
                var internalDomainList = new List<InternalDomain> { new InternalDomain { Domain = "@mail.example" }, new InternalDomain { Domain = "@ae.example" } };
                var displayNameAndRecipient = new DisplayNameAndRecipient();
                foreach (var mailAddress in new[] { "a@mail.example", "b@MAIL.example", "c@æ.example" })
                {
                    displayNameAndRecipient.All[mailAddress] = mailAddress;
                    displayNameAndRecipient.To[mailAddress] = mailAddress;
                }

                var privateObject = new PrivateObject(new GenerateCheckList());
                var count = (int)privateObject.Invoke("CountRecipientExternalDomains", new object[] { displayNameAndRecipient, "@example.co.jp", internalDomainList, false });
                var checkList = (CheckList)privateObject.Invoke("GetRecipient", new object[] { new CheckList(), displayNameAndRecipient, new List<AlertAddress>(), internalDomainList });

                Assert.AreEqual(1, count);
                Assert.AreEqual(1, checkList.ToAddresses.Count(x => x.IsExternal));
            });
        }

        #endregion

        #region CalcDeferredMinutes

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CalcDeferredMinutes")]
        public void 送信保留する時間を算出_個別該当なし_全体設定あり()
        {
            var testDisplayNameAndRecipient = new DisplayNameAndRecipient
            {
                To =
                {
                    ["miyake@example.co.jp"] = "Takafumi Miyake",
                    ["sample@example.com"] = "サンプル太郎",
                    ["sample@example.net"] = "サンプル次郎"
                }
            };
            const int deferredMinutes = 5;
            var testDeferredDeliveryMinutes = new List<DeferredDeliveryMinutes>
            {
                new DeferredDeliveryMinutes {TargetAddress = "@", DeferredMinutes = deferredMinutes}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, testDeferredDeliveryMinutes, false, 2 };
            var result = (int)privateObject.Invoke("CalcDeferredMinutes", args);

            Assert.AreEqual(result, deferredMinutes);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CalcDeferredMinutes")]
        public void 送信保留する時間を算出_個別該当あり_全体設定あり()
        {
            var testDisplayNameAndRecipient = new DisplayNameAndRecipient
            {
                To =
                {
                    ["miyake@example.co.jp"] = "Takafumi Miyake",
                    ["sample@example.com"] = "サンプル太郎 (sample@example.com)",
                    ["sample@example.net"] = "サンプル次郎"
                }
            };
            const int targetDeferredMinutes = 10;
            var testDeferredDeliveryMinutes = new List<DeferredDeliveryMinutes>
            {
                new DeferredDeliveryMinutes {TargetAddress = "@", DeferredMinutes = 3},
                new DeferredDeliveryMinutes {TargetAddress = "@example.com", DeferredMinutes = 5},
                new DeferredDeliveryMinutes {TargetAddress = "sample@example.net", DeferredMinutes = targetDeferredMinutes}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, testDeferredDeliveryMinutes, false, 2 };
            var result = (int)privateObject.Invoke("CalcDeferredMinutes", args);

            Assert.AreEqual(result, targetDeferredMinutes);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CalcDeferredMinutes")]
        public void 送信保留する時間を算出_個別該当なし_全体設定あり_外部ドメイン0_外部ドメイン0の際の無効設定あり()
        {
            var testDisplayNameAndRecipient = new DisplayNameAndRecipient
            {
                To =
                {
                    ["miyake@example.co.jp"] = "Takafumi Miyake",
                    ["sample@example.co.jp"] = "サンプル太郎",
                    ["sample2@example.co.jp"] = "サンプル次郎"
                },
                Cc = { ["miyake@example.co.jp"] = "Takafumi Miyake" },
                Bcc = { ["info@example.co.jp"] = "Takafumi Miyake" },
            };

            var testDeferredDeliveryMinutes = new List<DeferredDeliveryMinutes>
            {
                new DeferredDeliveryMinutes {TargetAddress = "@", DeferredMinutes = 3}
            };

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { testDisplayNameAndRecipient, testDeferredDeliveryMinutes, true, 0 };
            var result = (int)privateObject.Invoke("CalcDeferredMinutes", args);

            Assert.AreEqual(result, 0);
        }

        #endregion

        #region GetExchangeDistributionListMembers

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetExchangeDistributionListMembers")]
        public void GetExchangeDistributionListMembers()
        {
            //TODO
        }

        #endregion

        #region GetContactGroupMembers

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("GetContactGroupMembers")]
        public void GetContactGroupMembers()
        {
            //TODO
        }

        #endregion

        #region ExternalDomainsWarningIfNeeded

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsWarningIfNeeded")]
        public void 外部ドメイン数の警告_警告設定が有効_外部ドメイン0()
        {
            var checkList = new CheckList();
            var externalDomainsWarningAndAutoChangeToBccSettings = new ExternalDomainsWarningAndAutoChangeToBcc
            {
                TargetToAndCcExternalDomainsNum = 10,
                IsWarningWhenLargeNumberOfExternalDomains = true,
                IsProhibitedWhenLargeNumberOfExternalDomains = false,
                IsAutoChangeToBccWhenLargeNumberOfExternalDomains = false
            };
            const int externalDomainNumToAndCc = 0;

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { checkList, externalDomainsWarningAndAutoChangeToBccSettings, externalDomainNumToAndCc, false };
            var result = (CheckList)privateObject.Invoke("ExternalDomainsWarningIfNeeded", args);

            Assert.AreEqual(result.Alerts.Count, 0);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsWarningIfNeeded")]
        public void 外部ドメイン数の警告_警告設定が有効_外部ドメインが基準値以上()
        {
            var checkList = new CheckList();
            var externalDomainsWarningAndAutoChangeToBccSettings = new ExternalDomainsWarningAndAutoChangeToBcc
            {
                TargetToAndCcExternalDomainsNum = 10,
                IsWarningWhenLargeNumberOfExternalDomains = true,
                IsProhibitedWhenLargeNumberOfExternalDomains = false,
                IsAutoChangeToBccWhenLargeNumberOfExternalDomains = false
            };
            const int externalDomainNumToAndCc = 11;

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { checkList, externalDomainsWarningAndAutoChangeToBccSettings, externalDomainNumToAndCc, false };
            var result = (CheckList)privateObject.Invoke("ExternalDomainsWarningIfNeeded", args);

            Assert.AreEqual(result.Alerts[0].AlertMessage, Resources.LargeNumberOfExternalDomainAlert + "[10]");
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsWarningIfNeeded")]
        public void 外部ドメイン数の警告_警告設定と送信禁止設定が有効_外部ドメインが基準値以上()
        {
            var checkList = new CheckList();
            var externalDomainsWarningAndAutoChangeToBccSettings = new ExternalDomainsWarningAndAutoChangeToBcc
            {
                TargetToAndCcExternalDomainsNum = 10,
                IsWarningWhenLargeNumberOfExternalDomains = true,
                IsProhibitedWhenLargeNumberOfExternalDomains = true,
                IsAutoChangeToBccWhenLargeNumberOfExternalDomains = false
            };
            const int externalDomainNumToAndCc = 11;

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { checkList, externalDomainsWarningAndAutoChangeToBccSettings, externalDomainNumToAndCc, false };
            var result = (CheckList)privateObject.Invoke("ExternalDomainsWarningIfNeeded", args);

            Assert.AreEqual(result.Alerts.Count, 0);
            Assert.AreEqual(result.CanNotSendMailMessage, Resources.ProhibitedWhenLargeNumberOfExternalDomainsAlert + "[10]");
            Assert.IsTrue(result.IsCanNotSendMail);
        }

        #endregion

        #region ExternalDomainsChangeToBccIfNeeded

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsChangeToBccIfNeeded")]
        public void 自動Bcc変換_内部ドメインの大文字と小文字を区別しない()
        {
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                To = { ["to@Example.com"] = "to@Example.com", ["to@example.org"] = "to@example.org" },
                Cc = { ["cc@EXAMPLE.com"] = "cc@EXAMPLE.com", ["cc@example.org"] = "cc@example.org" }
            };
            var internalDomains = new List<InternalDomain> { new InternalDomain { Domain = "@example.com" } };

            var privateObject = new PrivateObject(new GenerateCheckList());
            var args = new object[] { null, displayNameAndRecipient, new ExternalDomainsWarningAndAutoChangeToBcc(), internalDomains, 1, "@example.co.jp", "sender@example.co.jp", new ForceAutoChangeRecipientsToBcc { IsForceAutoChangeRecipientsToBcc = true } };
            var result = (DisplayNameAndRecipient)privateObject.Invoke("ExternalDomainsChangeToBccIfNeeded", new[] { typeof(Outlook.MailItem), typeof(DisplayNameAndRecipient), typeof(ExternalDomainsWarningAndAutoChangeToBcc), typeof(List<InternalDomain>), typeof(int), typeof(string), typeof(string), typeof(ForceAutoChangeRecipientsToBcc) }, args, new[] { typeof(Outlook.MailItem) });

            CollectionAssert.AreEqual(new[] { "to@Example.com" }, result.To.Keys);
            CollectionAssert.AreEqual(new[] { "cc@EXAMPLE.com" }, result.Cc.Keys);
            CollectionAssert.AreEquivalent(new[] { "to@example.org", "cc@example.org" }, result.Bcc.Keys);
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsChangeToBccIfNeeded")]
        [DataRow(true, 0, 3)]
        [DataRow(false, 1, 1)]
        public void 自動Bcc変換_変換した後も内部ドメインの宛先は内部と判定する(bool isIncludeInternalDomain, int expectedCcCount, int expectedBccCount)
        {
            const string senderDomain = "@example.co.jp";
            const string senderMailAddress = "sender@example.co.jp";
            var displayNameAndRecipient = new DisplayNameAndRecipient
            {
                To = { [senderMailAddress] = senderMailAddress },
                Cc = { ["cc@example.com"] = "cc@example.com" },
                Bcc = { ["bcc@example.org"] = "bcc@example.org" }
            };
            var internalDomains = new List<InternalDomain> { new InternalDomain { Domain = "@example.com" }, new InternalDomain { Domain = senderDomain } };
            var forceAutoChangeRecipientsToBccSetting = new ForceAutoChangeRecipientsToBcc { IsForceAutoChangeRecipientsToBcc = true, IsIncludeInternalDomain = isIncludeInternalDomain };

            var privateObject = new PrivateObject(new GenerateCheckList());
            var args = new object[] { null, displayNameAndRecipient, new ExternalDomainsWarningAndAutoChangeToBcc(), internalDomains, 0, senderDomain, senderMailAddress, forceAutoChangeRecipientsToBccSetting };
            var converted = (DisplayNameAndRecipient)privateObject.Invoke("ExternalDomainsChangeToBccIfNeeded", new[] { typeof(Outlook.MailItem), typeof(DisplayNameAndRecipient), typeof(ExternalDomainsWarningAndAutoChangeToBcc), typeof(List<InternalDomain>), typeof(int), typeof(string), typeof(string), typeof(ForceAutoChangeRecipientsToBcc) }, args, new[] { typeof(Outlook.MailItem) });
            var result = (CheckList)privateObject.Invoke("GetRecipient", new object[] { new CheckList(), converted, new List<AlertAddress>(), internalDomains });

            Assert.AreEqual(expectedCcCount, result.CcAddresses.Count);
            Assert.AreEqual(expectedBccCount, result.BccAddresses.Count);
            var external = result.ToAddresses.Concat(result.CcAddresses).Concat(result.BccAddresses).Where(x => x.IsExternal).Select(x => x.MailAddress).ToList();
            CollectionAssert.AreEqual(new List<string> { "bcc@example.org" }, external);
            Assert.AreEqual(2, internalDomains.Count);
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsChangeToBccIfNeeded")]
        [DataRow("社外のメンバーがいない配布リストは変換しない", false, "1:list=a@example.co.jp,b@example.co.jp;1:c@example.com", "list:1;c@example.com:3", "a@example.co.jp,b@example.co.jp", "", "c@example.com")]
        [DataRow("社外のメンバーが1人いれば配布リスト全体を変換する", false, "1:list=a@example.co.jp,b@example.co.jp,c@example.com;1:d@example.co.jp", "list:3;d@example.co.jp:1", "d@example.co.jp", "", "a@example.co.jp,b@example.co.jp,c@example.com")]
        [DataRow("社外のメンバーが2人以上でも終わる", false, "2:list=c@example.com,d@example.com,a@example.co.jp;1:b@example.co.jp", "list:3;b@example.co.jp:1", "b@example.co.jp", "", "a@example.co.jp,c@example.com,d@example.com")]
        [DataRow("アドレスを取得できないメンバーの文字列を宛先に追加しない", false, "1:list=社外アドレス_1,社外アドレス_2;1:a@example.co.jp", "list:3;a@example.co.jp:1", "a@example.co.jp", "", "社外アドレス_1,社外アドレス_2")]
        [DataRow("直接指定した社内の宛先は配布リストに含まれていても残す", false, "1:list=a@example.co.jp,c@example.com;1:a@example.co.jp", "list:3;a@example.co.jp:1", "a@example.co.jp", "", "c@example.com")]
        [DataRow("Toが無くなる場合は送信者をToに追加する", false, "1:list=a@example.co.jp,c@example.com", "list:3;sender@example.co.jp:1", "sender@example.co.jp", "", "a@example.co.jp,c@example.com")]
        [DataRow("内部ドメインも対象に含める場合は全て変換する", true, "1:list=a@example.co.jp,b@example.co.jp;2:d@example.co.jp", "list:3;d@example.co.jp:3;sender@example.co.jp:1", "sender@example.co.jp", "", "a@example.co.jp,b@example.co.jp,d@example.co.jp")]
        [DataRow("同じ宛先がToとCcの両方にある場合はどちらも変換する", false, "1:c@example.com;2:c@example.com;1:a@example.co.jp", "c@example.com:3;c@example.com:3;a@example.co.jp:1", "a@example.co.jp", "", "c@example.com")]
        [DataRow("元からBccの宛先は変換しない", false, "3:list=a@example.co.jp,c@example.com;2:b@example.co.jp;1:d@example.co.jp", "list:3;b@example.co.jp:2;d@example.co.jp:1", "d@example.co.jp", "b@example.co.jp", "a@example.co.jp,c@example.com")]
        [Timeout(10000)]
        public void 自動Bcc変換_確認画面の宛先と実際の宛先が一致する(string caseName, bool isIncludeInternalDomain, string recipients, string expectedRecipients, string expectedTo, string expectedCc, string expectedBcc)
        {
            const string senderDomain = "@example.co.jp";
            const string senderMailAddress = "sender@example.co.jp";
            var testMailItem = new TestMailItem { Recipients = new TestRecipients() };
            var displayNameAndRecipient = new DisplayNameAndRecipient();
            foreach (var recipient in recipients.Split(';'))
            {
                var type = int.Parse(recipient.Substring(0, 1));
                var addressAndMembers = recipient.Substring(2).Split('=');
                testMailItem.Recipients.Add(addressAndMembers[0]).Type = type;
                foreach (var mailAddress in addressAndMembers.Last().Split(','))
                {
                    displayNameAndRecipient.MailRecipientsIndex.Add(new MailItemsRecipientAndMailAddress { MailItemsRecipient = addressAndMembers[0], MailAddress = mailAddress, Type = type });
                    (type == 1 ? displayNameAndRecipient.To : type == 2 ? displayNameAndRecipient.Cc : displayNameAndRecipient.Bcc)[mailAddress] = mailAddress;
                }
            }

            var privateObject = new PrivateObject(new GenerateCheckList());
            var forceAutoChangeRecipientsToBccSetting = new ForceAutoChangeRecipientsToBcc { IsForceAutoChangeRecipientsToBcc = true, IsIncludeInternalDomain = isIncludeInternalDomain };
            var args = new object[] { testMailItem, displayNameAndRecipient, new ExternalDomainsWarningAndAutoChangeToBcc(), new List<InternalDomain> { new InternalDomain { Domain = senderDomain } }, 0, senderDomain, senderMailAddress, forceAutoChangeRecipientsToBccSetting };
            var result = (DisplayNameAndRecipient)privateObject.Invoke("ExternalDomainsChangeToBccIfNeeded", new[] { typeof(Outlook.MailItem), typeof(DisplayNameAndRecipient), typeof(ExternalDomainsWarningAndAutoChangeToBcc), typeof(List<InternalDomain>), typeof(int), typeof(string), typeof(string), typeof(ForceAutoChangeRecipientsToBcc) }, args, new[] { typeof(Outlook.MailItem) });

            Assert.AreEqual(expectedRecipients, string.Join(";", testMailItem.Recipients.Cast<Outlook.Recipient>().Select(x => x.Address + ":" + x.Type)), caseName);
            Assert.AreEqual(expectedTo, string.Join(",", result.To.Keys.OrderBy(x => x, StringComparer.Ordinal)), caseName);
            Assert.AreEqual(expectedCc, string.Join(",", result.Cc.Keys.OrderBy(x => x, StringComparer.Ordinal)), caseName);
            Assert.AreEqual(expectedBcc, string.Join(",", result.Bcc.Keys.OrderBy(x => x, StringComparer.Ordinal)), caseName);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsChangeToBccIfNeeded")]
        public void 自動Bcc変換_設定有効_対象あり()
        {
            var displayNameAndRecipient = new DisplayNameAndRecipient();
            displayNameAndRecipient.To.Add("sample1@example.com", "サンプル太郎");
            displayNameAndRecipient.To.Add("sample1@example.org", "サンプルサンプル太郎");
            displayNameAndRecipient.To.Add("sample2@example.org", "サンプルサンプル次郎");
            displayNameAndRecipient.To.Add("sample3@example.org", "サンプルサンプル三郎");
            displayNameAndRecipient.Cc.Add("sample1@example.net", "サンプル2太郎");
            displayNameAndRecipient.Cc.Add("sample1@sample3.example", "サンプル3太郎");
            displayNameAndRecipient.Cc.Add("miyake@example.co.jp", "みやけ");
            displayNameAndRecipient.Bcc.Add("sample1@samplesamplesample.example", "BccSample太郎");

            var externalDomainsWarningAndAutoChangeToBccSettings = new ExternalDomainsWarningAndAutoChangeToBcc
            {
                TargetToAndCcExternalDomainsNum = 2,
                IsWarningWhenLargeNumberOfExternalDomains = false,
                IsProhibitedWhenLargeNumberOfExternalDomains = false,
                IsAutoChangeToBccWhenLargeNumberOfExternalDomains = true
            };
            var internalDomains = new List<InternalDomain>
            {
                new InternalDomain {Domain = "@example.com"}, new InternalDomain {Domain = "@example.net"}
            };
            const int externalDomainNumToAndCc = 4;
            const string senderDomain = "@example.co.jp";
            const string senderMailAddress = "miyake@example.co.jp";
            var forceAutoChangeRecipientsToBccSetting = new ForceAutoChangeRecipientsToBcc();

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { null, displayNameAndRecipient, externalDomainsWarningAndAutoChangeToBccSettings, internalDomains, externalDomainNumToAndCc, senderDomain, senderMailAddress, forceAutoChangeRecipientsToBccSetting };
            var result = (DisplayNameAndRecipient)privateObject.Invoke("ExternalDomainsChangeToBccIfNeeded", new[] { typeof(Outlook.MailItem), typeof(DisplayNameAndRecipient), typeof(ExternalDomainsWarningAndAutoChangeToBcc), typeof(List<InternalDomain>), typeof(int), typeof(string), typeof(string), typeof(ForceAutoChangeRecipientsToBcc) }, args, new[] { typeof(Outlook.MailItem) });

            Assert.AreEqual(result.To.Count, 1);
            Assert.AreEqual(result.Cc.Count, 2);
            Assert.AreEqual(result.Bcc.Count, 5);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("ExternalDomainsChangeToBccIfNeeded")]
        public void 自動Bcc変換_設定有効_対象あり_Toが0になる場合()
        {
            var displayNameAndRecipient = new DisplayNameAndRecipient();
            displayNameAndRecipient.To.Add("sample1@example.org", "サンプルサンプル太郎");
            displayNameAndRecipient.To.Add("sample2@example.org", "サンプルサンプル次郎");
            displayNameAndRecipient.To.Add("sample3@example.org", "サンプルサンプル三郎");
            displayNameAndRecipient.Cc.Add("sample1@example.net", "サンプル2太郎");
            displayNameAndRecipient.Cc.Add("sample1@sample3.example", "サンプル3太郎");
            displayNameAndRecipient.Cc.Add("miyake@example.co.jp", "みやけ");
            displayNameAndRecipient.Bcc.Add("sample1@samplesamplesample.example", "BccSample太郎");

            var externalDomainsWarningAndAutoChangeToBccSettings = new ExternalDomainsWarningAndAutoChangeToBcc
            {
                TargetToAndCcExternalDomainsNum = 2,
                IsWarningWhenLargeNumberOfExternalDomains = false,
                IsProhibitedWhenLargeNumberOfExternalDomains = false,
                IsAutoChangeToBccWhenLargeNumberOfExternalDomains = true
            };
            var internalDomains = new List<InternalDomain>
            {
                new InternalDomain {Domain = "@example.com"}, new InternalDomain {Domain = "@example.net"}
            };
            const int externalDomainNumToAndCc = 4;
            const string senderDomain = "@example.co.jp";
            const string senderMailAddress = "miyake@example.co.jp";
            var forceAutoChangeRecipientsToBccSetting = new ForceAutoChangeRecipientsToBcc();

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var args = new object[] { null, displayNameAndRecipient, externalDomainsWarningAndAutoChangeToBccSettings, internalDomains, externalDomainNumToAndCc, senderDomain, senderMailAddress, forceAutoChangeRecipientsToBccSetting };
            var result = (DisplayNameAndRecipient)privateObject.Invoke("ExternalDomainsChangeToBccIfNeeded", new[] { typeof(Outlook.MailItem), typeof(DisplayNameAndRecipient), typeof(ExternalDomainsWarningAndAutoChangeToBcc), typeof(List<InternalDomain>), typeof(int), typeof(string), typeof(string), typeof(ForceAutoChangeRecipientsToBcc) }, args, new[] { typeof(Outlook.MailItem) });

            Assert.AreEqual(result.To.Count, 1);
            Assert.AreEqual(result.To[senderMailAddress], senderMailAddress);
            Assert.AreEqual(result.Cc.Count, 2);
            Assert.AreEqual(result.Bcc.Count, 5);
        }

        #endregion

        #region IsValidEmailAddress

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("IsValidEmailAddress")]
        public void メールアドレス判定_普通のメールアドレス()
        {
            const string mailAddress = "mike@neko.example";

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var result = (bool)privateObject.Invoke("IsValidEmailAddress", mailAddress);

            Assert.IsTrue(result);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("IsValidEmailAddress")]
        public void メールアドレス判定_メールアドレスでないもの()
        {
            const string mailAddress = "mike@neko.example.";

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var result = (bool)privateObject.Invoke("IsValidEmailAddress", mailAddress);

            Assert.IsFalse(result);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("IsValidEmailAddress")]
        public void メールアドレス判定_RFC違反のキャリアアドレス()
        {
            const string mailAddress = "mike..@neko.example.";

            var generateCheckList = new GenerateCheckList();
            var privateObject = new PrivateObject(generateCheckList);
            var result = (bool)privateObject.Invoke("IsValidEmailAddress", mailAddress);

            Assert.IsFalse(result);
        }

        #endregion

        #region CheckRecipientsAndAttachments

        private static CheckList InvokeCheckRecipientsAndAttachments(CheckList checkList, bool isAttachmentsProhibited, bool isAttachmentsProhibitedToExternalRecipients, params string[] attachmentProhibitedRecipients)
        {
            var privateObject = new PrivateObject(new GenerateCheckList());
            var args = new object[]
            {
                checkList, isAttachmentsProhibited, isAttachmentsProhibitedToExternalRecipients, false,
                attachmentProhibitedRecipients.Select(x => new AttachmentProhibitedRecipients { Recipient = x }).ToList(),
                new List<RecipientsAndAttachmentsName>(),
                new List<AttachmentAlertRecipients>()
            };
            return (CheckList)privateObject.Invoke("CheckRecipientsAndAttachments", args);
        }

        private static CheckList CreateCheckListWithAttachment(bool isToExternal, bool isCcExternal, bool isBccExternal)
        {
            return new CheckList
            {
                Attachments = { new Attachment { FileName = "見積書.xlsx" } },
                ToAddresses = { new Address { MailAddress = "to@example.com", IsExternal = isToExternal } },
                CcAddresses = { new Address { MailAddress = "cc@example.com", IsExternal = isCcExternal } },
                BccAddresses = { new Address { MailAddress = "bcc@example.com", IsExternal = isBccExternal } }
            };
        }

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        [DataRow(true, false, false, "to@example.com")]
        [DataRow(false, true, false, "cc@example.com")]
        [DataRow(false, false, true, "bcc@example.com")]
        [DataRow(true, true, true, "to@example.com cc@example.com bcc@example.com")]
        public void 外部の宛先への添付ファイル禁止_外部の宛先あり(bool isToExternal, bool isCcExternal, bool isBccExternal, string expectedRecipients)
        {
            var result = InvokeCheckRecipientsAndAttachments(CreateCheckListWithAttachment(isToExternal, isCcExternal, isBccExternal), false, true);

            Assert.IsTrue(result.IsCanNotSendMail);
            Assert.AreEqual(Resources.AttachmentsProhibitedToExternalRecipientsMessage + "： " + expectedRecipients, result.CanNotSendMailMessage);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        public void 外部の宛先への添付ファイル禁止_許可リストに登録した外部の宛先も対象()
        {
            var checkList = CreateCheckListWithAttachment(true, false, false);
            checkList.ToAddresses[0].IsWhite = true;
            checkList.ToAddresses[0].IsSkip = true;

            Assert.IsTrue(InvokeCheckRecipientsAndAttachments(checkList, false, true).IsCanNotSendMail);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        public void 外部の宛先への添付ファイル禁止_内部の宛先のみ()
        {
            Assert.IsFalse(InvokeCheckRecipientsAndAttachments(CreateCheckListWithAttachment(false, false, false), false, true).IsCanNotSendMail);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        public void 外部の宛先への添付ファイル禁止_添付ファイルなし()
        {
            var checkList = CreateCheckListWithAttachment(true, true, true);
            checkList.Attachments.Clear();

            Assert.IsFalse(InvokeCheckRecipientsAndAttachments(checkList, false, true).IsCanNotSendMail);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        public void 外部の宛先への添付ファイル禁止_設定オフ()
        {
            Assert.IsFalse(InvokeCheckRecipientsAndAttachments(CreateCheckListWithAttachment(true, true, true), false, false).IsCanNotSendMail);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        public void 外部の宛先への添付ファイル禁止_添付ファイルの全面禁止を優先()
        {
            var result = InvokeCheckRecipientsAndAttachments(CreateCheckListWithAttachment(true, false, false), true, true);

            Assert.IsTrue(result.IsCanNotSendMail);
            Assert.AreEqual(Resources.AttachmentsProhibitedMessage, result.CanNotSendMailMessage);
        }

        [TestMethod, TestCategory("_GenerateCheckList"), TestCategory("CheckRecipientsAndAttachments")]
        public void 外部の宛先への添付ファイル禁止_内部の宛先のみでも添付ファイル禁止宛先は禁止()
        {
            var result = InvokeCheckRecipientsAndAttachments(CreateCheckListWithAttachment(false, false, false), false, true, "to@example.com");

            Assert.IsTrue(result.IsCanNotSendMail);
            Assert.AreEqual(Resources.AttachmentProhibitedRecipientsMessage + "： to@example.com", result.CanNotSendMailMessage);
        }

        #endregion

        #region AddAlertOrProhibitsSendingMailIfIfRecipientsIsNotRegistered

        [DataTestMethod, TestCategory("_GenerateCheckList"), TestCategory("AddAlertOrProhibitsSendingMailIfIfRecipientsIsNotRegistered")]
        [DataRow("@Example.com", false)]
        [DataRow("@example.net", true)]
        public void 連絡先未登録の宛先の送信禁止_内部ドメインの大文字と小文字を区別しない(string domain, bool isCanNotSendMail)
        {
            var internalDomainList = new List<InternalDomain> { new InternalDomain { Domain = "@example.com" } };

            foreach (var displayNameAndRecipient in new[]
            {
                new DisplayNameAndRecipient { To = { ["a" + domain] = "a" + domain } },
                new DisplayNameAndRecipient { Cc = { ["a" + domain] = "a" + domain } },
                new DisplayNameAndRecipient { Bcc = { ["a" + domain] = "a" + domain } }
            })
            {
                var privateObject = new PrivateObject(new GenerateCheckList());
                var args = new object[] { new CheckList(), displayNameAndRecipient, new List<string>(), internalDomainList, false, true };
                var result = (CheckList)privateObject.Invoke("AddAlertOrProhibitsSendingMailIfIfRecipientsIsNotRegistered", args);

                Assert.AreEqual(isCanNotSendMail, result.IsCanNotSendMail);
            }
        }

        #endregion

        #endregion

        #region ThisAddIn

        //TODO

        #endregion

        #region ZipTools

        [TestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        public void 暗号化ZIP判定_暗号化なし_Zipファイル()
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/暗号化なし.zip");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            var result = (bool)privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile);

            Assert.IsFalse(result);
        }

        [TestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        public void 暗号化ZIP判定_暗号化あり_Zipファイル()
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/暗号化あり_12345_Test.zip");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            var result = (bool)privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile);

            Assert.IsTrue(result);
        }

        [TestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        public void 暗号化ZIP判定_暗号化あり_AES_Zipファイル()
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/暗号化あり_AES_12345_Test.zip");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            var result = (bool)privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile);

            Assert.IsTrue(result);
        }

        [TestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        public void 暗号化ZIP判定_ZIP以外_パスワード付きExcelファイル()
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/Excel_Password.xlsx");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            var result = (bool)privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile);

            Assert.IsFalse(result);
        }

        [TestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        public void 暗号化ZIP判定_ZIP以外_Excelファイル()
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/Excel_Password.xlsx");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            var result = (bool)privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile);

            Assert.IsFalse(result);
        }

        [TestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        public void 暗号化ZIP判定_ZIP以外_プレーンテキスト()
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/PlainText.txt");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            var result = (bool)privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile);

            Assert.IsFalse(result);
        }

        [DataTestMethod, TestCategory("_ZipTools"), TestCategory("CheckZipIsEncryptedAndGetIncludeExtensions")]
        [DataRow("ja-JP")]
        [DataRow("tr-TR")]
        public void 暗号化ZIP判定_地域の設定が違っても拡張子を同じ小文字にする(string cultureName)
        {
            var zipFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, @"../../../OutlookOkanTest/TestFiles/大文字の拡張子.zip");
            var zipTools = new ZipFileHandler();
            var privateObject = new PrivateObject(zipTools);
            RunWithCulture(cultureName, () => privateObject.Invoke("CheckZipIsEncryptedAndGetIncludeExtensions", zipFile));

            CollectionAssert.AreEqual(new List<string> { ".ini", ".txt" }, (List<string>)privateObject.GetField("IncludeExtensions"));
        }

        #endregion

        #region CheckNewVersion

        [DataTestMethod, TestCategory("CheckNewVersion")]
        [DataRow("2.8.4.00", "2.8.4.0", false)]
        [DataRow("2.8.4.00\n", "2.8.4.0", false)]
        [DataRow("2.8.3.2", "2.8.4.0", false)]
        [DataRow("2.8.3.11", "2.8.4.0", false)]
        [DataRow("2.8.4.10", "2.8.4.0", true)]
        [DataRow("2.8.5.00\n", "2.8.4.0", true)]
        [DataRow("2.10.0.00", "2.9.0.0", true)]
        [DataRow("3.0.0.00", "2.10.0.0", true)]
        [DataRow("2.8.5.00", "92.8.4.0", false)]
        public void 新しいバージョンの確認_番号の区切りごとに比べる(string versionFile, string currentVersion, bool expected)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Models.CheckNewVersion");
            var result = (bool)privateType.InvokeStatic("IsNewVersion", versionFile, new Version(currentVersion));

            Assert.AreEqual(expected, result);
        }

        #endregion

        #region CsvFileHandler

        private static void RunWithCulture(string cultureName, Action action)
        {
            var currentCulture = Thread.CurrentThread.CurrentCulture;
            Thread.CurrentThread.CurrentCulture = new CultureInfo(cultureName, false);
            try
            {
                action();
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = currentCulture;
            }
        }

        private static void RunWithTempDirectory(Action<string> action)
        {
            var directoryPath = Path.Combine(Path.GetTempPath(), Path.GetRandomFileName());
            _ = Directory.CreateDirectory(directoryPath);
            try
            {
                action(directoryPath);
            }
            finally
            {
                Directory.Delete(directoryPath, true);
            }
        }

        private static List<string> InvokeReadCsv(Type recordType, string filePath)
        {
            var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.CsvFileHandler");
            var classMapType = recordType.Assembly.GetType(recordType.FullName + "Map");
            var records = (IEnumerable)privateType.InvokeStatic("ReadCsv", new[] { typeof(Type), typeof(string) }, new object[] { classMapType, filePath }, new[] { recordType });
            return records.Cast<object>().Select(ToText).ToList();
        }

        private static string ToText(object record)
        {
            return string.Join("|", record.GetType().GetProperties().Select(x => x.GetValue(record)));
        }

        [DataTestMethod, TestCategory("CsvFileHandler")]
        [DataRow("ja-JP", "ja-JP")]
        [DataRow("ja-JP", "de-DE")]
        [DataRow("de-DE", "ja-JP")]
        [DataRow("de-DE", "de-DE")]
        public void CSVの読み書き_保存した時と地域の設定が違っても全ての設定を読み込む(string cultureOnSave, string cultureOnLoad)
        {
            var recordTypes = typeof(GeneralSetting).Assembly.GetTypes().Where(x => x.Namespace == "OutlookOkan.Types" && x.Assembly.GetType(x.FullName + "Map") != null).ToList();
            Assert.IsTrue(recordTypes.Contains(typeof(GeneralSetting)));

            var texts = new[] { "a;b;c;d", "a,b,c,d", "1行目\r\n\"2行目\"; a, b", "example.com" };

            RunWithTempDirectory(directoryPath =>
            {
                foreach (var recordType in recordTypes)
                {
                    foreach (var text in texts)
                    {
                        var records = new List<object> { Activator.CreateInstance(recordType), Activator.CreateInstance(recordType) };
                        var number = 0;
                        foreach (var record in records)
                        {
                            foreach (var property in recordType.GetProperties())
                            {
                                number++;
                                if (property.PropertyType == typeof(string)) property.SetValue(record, text + number);
                                if (property.PropertyType == typeof(bool)) property.SetValue(record, number % 3 == 0);
                                if (property.PropertyType == typeof(int)) property.SetValue(record, number);
                            }
                        }

                        var fileName = recordType.Name + ".csv";
                        var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.CsvFileHandler");
                        var classMapType = recordType.Assembly.GetType(recordType.FullName + "Map");
                        RunWithCulture(cultureOnSave, () => privateType.InvokeStatic("CreateOrReplaceCsv", classMapType, fileName, records, directoryPath));

                        List<string> result = null;
                        RunWithCulture(cultureOnLoad, () => result = InvokeReadCsv(recordType, Path.Combine(directoryPath, fileName)));

                        CollectionAssert.AreEqual(records.Select(ToText).ToList(), result, recordType.Name + ": " + text);
                    }
                }
            });
        }

        [DataTestMethod, TestCategory("CsvFileHandler")]
        [DataRow("ja-JP", typeof(AlertAddress), "@example.com,Yes,a; b; c; d\r\n@example.net,No,\r\n", "@example.com|True|a; b; c; d", "@example.net|False|")]
        [DataRow("de-DE", typeof(AlertAddress), "@example.com,Yes,\"a, b\"\r\n@example.net,No,\r\n", "@example.com|True|a, b", "@example.net|False|")]
        [DataRow("ja-JP", typeof(AlertAddress), "@example.com;Yes;\"a; b\"\r\n@example.net;No;\r\n", "@example.com|True|a; b", "@example.net|False|")]
        [DataRow("de-DE", typeof(AlertAddress), "@example.com;Yes;a, b, c, d\r\n@example.net;No;\r\n", "@example.com|True|a, b, c, d", "@example.net|False|")]
        [DataRow("ja-JP", typeof(AlertAddress), "@example.com;Yes;a, b\r\n@example.net;No;\r\n", "@example.com|True|a, b", "@example.net|False|")]
        [DataRow("de-DE", typeof(AlertAddress), "@example.com,Yes,a; b\r\n@example.net,No,\r\n", "@example.com|True|a; b", "@example.net|False|")]
        [DataRow("ja-JP", typeof(AlertAddress), "\n@example.com;Yes;a\n@example.net;No;b", "@example.com|True|a", "@example.net|False|b")]
        [DataRow("ja-JP", typeof(AlertAddress), "a;b\r\n@example.net,Yes,c;d\r\n", "a;b|False|", "@example.net|True|c;d")]
        [DataRow("de-DE", typeof(AlertAddress), "a,b\r\n@example.net;Yes;c,d\r\n", "a,b|False|", "@example.net|True|c,d")]
        [DataRow("ja-JP", typeof(Whitelist), "@example.com\r\n@example.net\r\n", "@example.com|False", "@example.net|False")]
        [DataRow("ja-JP", typeof(AutoDeleteRecipient), "Yamada; Taro\r\n@example.net\r\n", "Yamada; Taro", "@example.net")]
        [DataRow("de-DE", typeof(AutoDeleteRecipient), "Yamada, Taro\r\n@example.net\r\n", "Yamada, Taro", "@example.net")]
        public void CSVの読み込み_以前のバージョンで保存した設定を読み込む(string cultureName, Type recordType, string csv, string expected1, string expected2)
        {
            RunWithTempDirectory(directoryPath =>
            {
                var filePath = Path.Combine(directoryPath, "test.csv");
                File.WriteAllText(filePath, csv, Encoding.UTF8);

                List<string> result = null;
                RunWithCulture(cultureName, () => result = InvokeReadCsv(recordType, filePath));

                CollectionAssert.AreEqual(new List<string> { expected1, expected2 }, result);
            });
        }

        [TestMethod, TestCategory("CsvFileHandler")]
        public void CSVの読み込み_以前のバージョンで保存した拡張子の一覧を読み込む()
        {
            var record = new AttachmentsSetting { IsProhibitedWhenEncryptedZipIsAttached = true };
            var extensions = record.TargetAttachmentFileExtensionOfOpen;

            RunWithTempDirectory(directoryPath =>
            {
                var filePath = Path.Combine(directoryPath, "test.csv");
                var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.CsvFileHandler");
                var classMapType = typeof(AttachmentsSetting).Assembly.GetType(typeof(AttachmentsSetting).FullName + "Map");
                RunWithCulture("de-DE", () => privateType.InvokeStatic("CreateOrReplaceCsv", classMapType, "test.csv", new List<object> { record }, directoryPath));

                //以前のバージョンでは、区切り文字が「;」の場合に「,」を含む値が引用符で囲まれない。
                var csv = File.ReadAllText(filePath).Replace("\"" + extensions + "\"", extensions);
                StringAssert.Contains(csv, ";" + extensions + ";");
                File.WriteAllText(filePath, csv, Encoding.UTF8);

                List<string> result = null;
                RunWithCulture("ja-JP", () => result = InvokeReadCsv(typeof(AttachmentsSetting), filePath));

                CollectionAssert.AreEqual(new List<string> { ToText(record) }, result);
            });
        }

        [DataTestMethod, TestCategory("CsvFileHandler")]
        [DataRow("ja-JP", "ja-JP")]
        [DataRow("de-DE", "de-DE")]
        [DataRow("de-DE", "ja-JP")]
        public void CSVの読み書き_外部の宛先への添付ファイル禁止の設定を読み込む(string cultureOnSave, string cultureOnLoad)
        {
            var record = new GeneralSetting { IsAttachmentsProhibitedToExternalRecipients = true };

            RunWithTempDirectory(directoryPath =>
            {
                var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.CsvFileHandler");
                var classMapType = typeof(GeneralSetting).Assembly.GetType(typeof(GeneralSetting).FullName + "Map");
                RunWithCulture(cultureOnSave, () => privateType.InvokeStatic("CreateOrReplaceCsv", classMapType, "test.csv", new List<object> { record }, directoryPath));

                List<string> result = null;
                RunWithCulture(cultureOnLoad, () => result = InvokeReadCsv(typeof(GeneralSetting), Path.Combine(directoryPath, "test.csv")));

                CollectionAssert.AreEqual(new List<string> { ToText(record) }, result);
            });
        }

        [DataTestMethod, TestCategory("CsvFileHandler")]
        [DataRow("ja-JP", "ja-JP")]
        [DataRow("de-DE", "de-DE")]
        [DataRow("de-DE", "ja-JP")]
        public void CSVの読み込み_外部の宛先への添付ファイル禁止の設定が無い一般設定を読み込む(string cultureOnSave, string cultureOnLoad)
        {
            var record = new GeneralSetting { LanguageCode = "ja-JP", IsAutoCheckAttachments = true, IsCheckKeywordAndRecipientsIncludeSubject = true };

            RunWithTempDirectory(directoryPath =>
            {
                var filePath = Path.Combine(directoryPath, "test.csv");
                var privateType = new PrivateType("OutlookOkan", "OutlookOkan.Handlers.CsvFileHandler");
                var classMapType = typeof(GeneralSetting).Assembly.GetType(typeof(GeneralSetting).FullName + "Map");
                RunWithCulture(cultureOnSave, () => privateType.InvokeStatic("CreateOrReplaceCsv", classMapType, "test.csv", new List<object> { record }, directoryPath));

                //以前のバージョンで保存した設定には、最後の列が無い。
                var csv = File.ReadAllText(filePath).TrimEnd();
                File.WriteAllText(filePath, csv.Substring(0, csv.LastIndexOfAny(new[] { ',', ';' })) + "\r\n", Encoding.UTF8);

                List<string> result = null;
                RunWithCulture(cultureOnLoad, () => result = InvokeReadCsv(typeof(GeneralSetting), filePath));

                CollectionAssert.AreEqual(new List<string> { ToText(record) }, result);
            });
        }

        [DataTestMethod, TestCategory("CsvFileHandler")]
        [DataRow("ja-JP", "@example.com,不正な値,a;b\r\n")]
        [DataRow("ja-JP", "@example.com;不正な値;a, b\r\n")]
        [DataRow("de-DE", "@example.com;不正な値;a,b\r\n")]
        public void CSVの読み込み_不正な値がある場合は例外になる(string cultureName, string csv)
        {
            RunWithTempDirectory(directoryPath =>
            {
                var filePath = Path.Combine(directoryPath, "test.csv");
                File.WriteAllText(filePath, csv, Encoding.UTF8);

                var exceptionName = "";
                try
                {
                    RunWithCulture(cultureName, () => _ = InvokeReadCsv(typeof(AlertAddress), filePath));
                }
                catch (Exception exception)
                {
                    exceptionName = exception.GetType().Name;
                }

                Assert.AreEqual("TypeConverterException", exceptionName);
            });
        }

        [DataTestMethod, TestCategory("CsvFileHandler")]
        [DataRow("ja-JP", "a;{0},Yes,b\r\n", "a;{0}|True|b")]
        [DataRow("de-DE", "a,{0};Yes;b\r\n", "a,{0}|True|b")]
        [DataRow("ja-JP", "@example.com;Yes;\"a,\r\n;{0}\"\r\n", "@example.com|True|a,\r\n;{0}")]
        [DataRow("de-DE", "@example.com,Yes,\"a,\r\n;{0}\"\r\n", "@example.com|True|a,\r\n;{0}")]
        public void CSVの読み込み_1行目の値が長くても区切り文字を間違えない(string cultureName, string csv, string expected)
        {
            var longText = new string('あ', 10000);

            RunWithTempDirectory(directoryPath =>
            {
                var filePath = Path.Combine(directoryPath, "test.csv");
                File.WriteAllText(filePath, string.Format(csv, longText), Encoding.UTF8);

                List<string> result = null;
                RunWithCulture(cultureName, () => result = InvokeReadCsv(typeof(AlertAddress), filePath));

                CollectionAssert.AreEqual(new List<string> { string.Format(expected, longText) }, result);
            });
        }

        #endregion

    }
}