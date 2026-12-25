using System;
using System.Collections;
using System.Collections.Generic;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookOkanTest.Types
{
    public class TestRecipients : Outlook.Recipients
    {
        private readonly List<Outlook.Recipient> _recipients = new List<Outlook.Recipient>();

        public Outlook.Recipient Add(string Name)
        {
            var recipient = new TestRecipient { Name = Name, Address = Name, Type = (int)Outlook.OlMailRecipientType.olTo };
            _recipients.Add(recipient);
            return recipient;
        }

        public void Remove(int Index)
        {
            _recipients.RemoveAt(Index - 1);
        }

        public bool ResolveAll()
        {
            return true;
        }

        public IEnumerator GetEnumerator()
        {
            return _recipients.GetEnumerator();
        }

        public Outlook.Application Application { get; }
        public Outlook.OlObjectClass Class { get; }
        public Outlook.NameSpace Session { get; }
        public object Parent { get; }
        public int Count => _recipients.Count;
        public Outlook.Recipient this[object Index] => _recipients[(int)Index - 1];
    }
}
