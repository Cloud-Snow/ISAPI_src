using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using System.Text;
using Microsoft.Exchange.Data.Mime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents the collection of message headers for an e-mail message. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPEmailHeaderCollection : IEnumerable<SPEmailHeader>, IEnumerable
{
	private MimePart m_MimeMessage;

	/// <summary>Gets the e-mail message header that has the specified name.</summary>
	/// <returns>A string that contains the message header.</returns>
	/// <param name="name">A string that contains the name of the message header.</param>
	public string this[string name] => FormatHeader(m_MimeMessage.Headers.FindFirst(name));

	internal SPEmailHeaderCollection(MimePart mimeMessage)
	{
		m_MimeMessage = mimeMessage;
	}

	/// <summary>Returns an enumerator that can be used to iterate through the collection. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPEmailHeader> GetEnumerator()
	{
		foreach (Header h in m_MimeMessage.Headers)
		{
			yield return new SPEmailHeader(h.Name, FormatHeader(h));
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		foreach (Header h in m_MimeMessage.Headers)
		{
			yield return new SPEmailHeader(h.Name, h.Value);
		}
	}

	private static string FormatHeader(Header header)
	{
		if (header == null)
		{
			return null;
		}
		if (header is TextHeader)
		{
			return header.Value;
		}
		if (header is AddressHeader)
		{
			StringBuilder stringBuilder = new StringBuilder();
			bool flag = true;
			foreach (AddressItem item in header as AddressHeader)
			{
				if (!flag)
				{
					stringBuilder.Append("; ");
				}
				string text = item.DisplayName;
				if (text != null && text.Length == 0)
				{
					text = null;
				}
				string text2 = null;
				if (item is MimeRecipient mimeRecipient)
				{
					text2 = mimeRecipient.Email;
					if (text2 != null && text2.Length == 0)
					{
						text2 = null;
					}
				}
				if (text == null)
				{
					stringBuilder.Append("<" + text2 + ">");
				}
				else
				{
					stringBuilder.Append(text);
					if (text2 != null)
					{
						stringBuilder.Append(" <" + text2 + ">");
					}
				}
				flag = false;
			}
			return stringBuilder.ToString().Trim();
		}
		MemoryStream memoryStream = new MemoryStream();
		header.WriteTo(memoryStream);
		memoryStream.Seek(0L, SeekOrigin.Begin);
		StreamReader streamReader = new StreamReader(memoryStream);
		StringBuilder stringBuilder2 = new StringBuilder();
		string value;
		while ((value = streamReader.ReadLine()) != null)
		{
			stringBuilder2.Append(value);
		}
		string text3 = stringBuilder2.ToString();
		int num = text3.IndexOf(':') + 2;
		if (num > text3.Length)
		{
			return string.Empty;
		}
		return text3.Substring(num);
	}
}
