using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Exchange.Data.Mime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents an attachment in an e-mail message.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPEmailAttachment
{
	private MimePart m_MimePart;

	/// <summary>Gets the MIME content ID for the attachment.</summary>
	/// <returns>A string that contains the content ID.</returns>
	public string ContentId => GetHeader(HeaderId.ContentId);

	/// <summary>Gets the name of the attached file.</summary>
	/// <returns>A string that contains the file name. </returns>
	public string FileName => GetFileName(useContentDescription: true);

	internal string FileNameNotDescription => GetFileName(useContentDescription: false);

	/// <summary>Gets the content stream of the attachment.</summary>
	/// <returns>A read-only <see cref="T:System.IO.Stream" /> object that represents the content stream. </returns>
	public Stream ContentStream => m_MimePart.GetContentReadStream();

	/// <summary>Gets the Multipurpose Internet Mail Extensions (MIME) content type of the attachment.</summary>
	/// <returns>A string that contains the content type. </returns>
	public string ContentType => GetHeader(HeaderId.ContentType);

	private string GetFileName(bool useContentDescription)
	{
		string text = GetHeaderParameter(HeaderId.ContentDisposition, "filename");
		if (string.IsNullOrEmpty(text))
		{
			text = GetHeaderParameter(HeaderId.ContentType, "filename");
		}
		if (string.IsNullOrEmpty(text))
		{
			text = GetHeaderParameter(HeaderId.ContentType, "name");
		}
		if (useContentDescription && string.IsNullOrEmpty(text))
		{
			text = GetHeader(HeaderId.ContentDescription);
		}
		return text;
	}

	private string GetHeader(HeaderId headerType)
	{
		return m_MimePart.Headers.FindFirst(headerType)?.Value.ToLower(CultureInfo.InvariantCulture);
	}

	private string GetHeaderParameter(HeaderId headerType, string parameterName)
	{
		Header header = m_MimePart.Headers.FindFirst(headerType);
		if (header == null)
		{
			return null;
		}
		for (MimeNode mimeNode = header.FirstChild; mimeNode != null; mimeNode = mimeNode.NextSibling)
		{
			if (mimeNode is MimeParameter mimeParameter && mimeParameter.Name == parameterName)
			{
				return mimeParameter.Value;
			}
		}
		return null;
	}

	internal SPEmailAttachment(MimePart mimeEntity)
	{
		m_MimePart = mimeEntity;
	}
}
