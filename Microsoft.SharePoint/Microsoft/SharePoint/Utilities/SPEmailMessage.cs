using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.Exchange.Data.Mime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents a MIME-formatted e-mail message.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPEmailMessage
{
	private enum BodyStringFormat
	{
		PlainText,
		Html
	}

	private static readonly Regex CidRegex = new Regex("(?<=\")cid:[^\"]*(?=\")");

	private MimePart m_MimeMessage;

	private MimePart m_MimeBodyEntity;

	private MimePart m_PlainTextBodyEntity;

	private bool m_BodyFound;

	private string m_EnvelopeSender;

	private Stream m_RawStream;

	internal Stream MessageStream => m_RawStream;

	/// <summary>Gets the body of the e-mail message in HTML format.</summary>
	/// <returns>A string that contains the HTML-formatted body of the message.</returns>
	public string HtmlBody => GetHtmlBodyAndInlineImageCids(null);

	/// <summary>Gets the body of the e-mail message in plain-text format.</summary>
	/// <returns>A string that contains the body of the message in plain-text format.</returns>
	public string PlainTextBody
	{
		get
		{
			if (m_PlainTextBodyEntity != null)
			{
				return GetBodyString(m_PlainTextBodyEntity, BodyStringFormat.PlainText, null);
			}
			return null;
		}
	}

	/// <summary>Gets the collection of attachments in the e-mail message</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPEmailAttachmentCollection" /> object that represents the collection of attachments.</returns>
	public SPEmailAttachmentCollection Attachments => new SPEmailAttachmentCollection(m_MimeMessage, null, m_BodyFound);

	/// <summary>Gets the collection of message headers for the e-mail message.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPEmailHeaderCollection" /> object that represents the collection of message headers.</returns>
	public SPEmailHeaderCollection Headers => new SPEmailHeaderCollection(m_MimeMessage);

	/// <summary>Gets the RFC 821 MAIL FROM sender of the e-mail message. </summary>
	/// <returns>A string that contains the name of the RFC 821 MAIL FROM sender.</returns>
	public string EnvelopeSender => m_EnvelopeSender;

	/// <summary>Gets the sender of the e-mail message. </summary>
	/// <returns>A string that contains the name of the sender.</returns>
	public string Sender
	{
		get
		{
			if (m_EnvelopeSender != null)
			{
				return m_EnvelopeSender;
			}
			Header header = m_MimeMessage.Headers.FindFirst("From");
			if (header == null || !(header is AddressHeader))
			{
				return null;
			}
			MimeNode firstChild = (header as AddressHeader).FirstChild;
			if (!(firstChild is MimeRecipient mimeRecipient))
			{
				return null;
			}
			return mimeRecipient.Email;
		}
	}

	internal DateTime? Date
	{
		get
		{
			if (!(m_MimeMessage.Headers.FindFirst("Date") is DateHeader dateHeader))
			{
				return null;
			}
			return dateHeader.DateTime;
		}
	}

	internal string GetHtmlBodyAndInlineImageCids(Dictionary<string, string> cidMap)
	{
		if (m_MimeBodyEntity != null)
		{
			return GetBodyString(m_MimeBodyEntity, BodyStringFormat.Html, cidMap);
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendLine("<div>");
		stringBuilder.AppendLine(SPEncode.HtmlEncodePreserveSpaces(PlainTextBody));
		stringBuilder.AppendLine("</div>");
		return stringBuilder.ToString();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Utilities.SPEmailMessage" /> class.</summary>
	/// <param name="stream">A Stream object that represents the e-mail message, including headers.</param>
	/// <param name="envelopeSender">A string that contains the RFC 821 MAIL FROM sender of the message. </param>
	public SPEmailMessage(Stream stream, string envelopeSender)
	{
		m_MimeMessage = new MimeDocument().Load(stream, CachingMode.Source);
		stream.Seek(0L, SeekOrigin.Begin);
		m_RawStream = stream;
		m_MimeBodyEntity = FindBody(m_MimeMessage, "text/html", canRecurse: true);
		m_PlainTextBodyEntity = FindBody(m_MimeMessage, "text/plain", canRecurse: true);
		m_BodyFound = m_MimeBodyEntity != null || m_PlainTextBodyEntity != null;
		if (string.IsNullOrEmpty(envelopeSender) || envelopeSender == "<>")
		{
			m_EnvelopeSender = null;
		}
		else
		{
			m_EnvelopeSender = envelopeSender;
		}
	}

	internal Stream GetBodyWithContentType(string mimeType)
	{
		MimePart mimePart = FindBody(m_MimeMessage, mimeType, canRecurse: true);
		if (mimePart == null)
		{
			return null;
		}
		m_BodyFound = true;
		return mimePart.GetContentReadStream();
	}

	private MimePart FindBody(MimePart e, string targetContentType, bool canRecurse)
	{
		Header header = e.Headers.FindFirst(HeaderId.ContentType);
		if (header != null)
		{
			string text = header.Value.ToLowerInvariant();
			if (text == targetContentType && string.IsNullOrEmpty(new SPEmailAttachment(e).FileNameNotDescription))
			{
				return e;
			}
			if (canRecurse && text.StartsWith("multipart/"))
			{
				bool canRecurse2 = true;
				for (MimeNode mimeNode = e.FirstChild; mimeNode != null; mimeNode = mimeNode.NextSibling)
				{
					if (mimeNode is MimePart)
					{
						MimePart mimePart = FindBody((MimePart)mimeNode, targetContentType, canRecurse2);
						if (mimePart != null)
						{
							return mimePart;
						}
					}
					canRecurse2 = false;
				}
				return null;
			}
			return null;
		}
		return null;
	}

	private string GetBodyString(MimePart bodyEntity, BodyStringFormat format, Dictionary<string, string> cidMap)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (format == BodyStringFormat.Html)
		{
			stringBuilder.AppendLine("<div>");
		}
		Stream contentReadStream = bodyEntity.GetContentReadStream();
		Encoding encoding = null;
		Header header = bodyEntity.Headers.FindFirst(HeaderId.ContentType);
		if (header != null)
		{
			string text = null;
			for (MimeNode mimeNode = header.FirstChild; mimeNode != null; mimeNode = mimeNode.NextSibling)
			{
				if (mimeNode is MimeParameter { Name: "charset" } mimeParameter)
				{
					text = mimeParameter.Value;
					break;
				}
			}
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					encoding = Encoding.GetEncoding(text);
				}
				catch (ArgumentException)
				{
				}
			}
		}
		if (encoding == null)
		{
			encoding = Encoding.UTF8;
		}
		using (StreamReader streamReader = new StreamReader(contentReadStream, encoding))
		{
			for (string text2 = streamReader.ReadLine(); text2 != null; text2 = streamReader.ReadLine())
			{
				if (format == BodyStringFormat.Html && cidMap != null)
				{
					FindCids(text2, cidMap);
				}
				stringBuilder.AppendLine(text2);
			}
		}
		if (format == BodyStringFormat.Html)
		{
			stringBuilder.AppendLine("</div>");
		}
		return stringBuilder.ToString();
	}

	private static void FindCids(string line, Dictionary<string, string> cidMap)
	{
		foreach (Match item in CidRegex.Matches(line))
		{
			string key = "<" + item.Value.Substring("cid".Length + 1).ToLower(CultureInfo.InvariantCulture) + ">";
			cidMap[key] = null;
		}
	}

	/// <summary>Returns a stream that represents the entire e-mail message, including both the message body and headers.</summary>
	/// <returns>A System.IO.Stream object that represents the message stream.</returns>
	public Stream GetMessageStream()
	{
		MemoryStream memoryStream = new MemoryStream();
		m_RawStream.Seek(0L, SeekOrigin.Begin);
		byte[] buffer = new byte[1024];
		int count;
		while ((count = m_RawStream.Read(buffer, 0, 1024)) > 0)
		{
			memoryStream.Write(buffer, 0, count);
		}
		memoryStream.Seek(0L, SeekOrigin.Begin);
		return memoryStream;
	}

	internal SPEmailAttachmentCollection GetComponentsByCid(Dictionary<string, string> cidMap)
	{
		return new SPEmailAttachmentCollection(m_MimeMessage, cidMap, m_BodyFound);
	}

	internal string GetHeaderBlock()
	{
		string text = null;
		using MemoryStream memoryStream = new MemoryStream(4096);
		m_MimeMessage.Headers.WriteTo(memoryStream);
		byte[] buffer = memoryStream.GetBuffer();
		StringBuilder stringBuilder = new StringBuilder(buffer.Length);
		for (int i = 0; i < buffer.Length && buffer[i] != 0; i++)
		{
			stringBuilder.Append((char)buffer[i]);
		}
		return stringBuilder.ToString();
	}

	internal static string FormatMailToLink(string address)
	{
		StringBuilder stringBuilder = new StringBuilder("<a href=\"mailto:");
		stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(address));
		stringBuilder.Append("\">");
		stringBuilder.Append(SPHttpUtility.HtmlEncode(address));
		stringBuilder.Append("</a>");
		return stringBuilder.ToString();
	}
}
