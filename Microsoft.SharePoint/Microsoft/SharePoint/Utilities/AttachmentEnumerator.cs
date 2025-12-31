using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Exchange.Data.Mime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents an enumerator for <see cref="T:Microsoft.SharePoint.Utilities.SPEmailMessage" /> attachments.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AttachmentEnumerator : IEnumerator
{
	private MimePart m_MimePart;

	private Dictionary<string, string> m_ContentIds;

	private MimeNode m_Node;

	private bool m_AtStart = true;

	private AttachmentEnumerator m_InnerEnumerator;

	private bool m_BodyFound;

	/// <summary>Gets the current e-mail attachment in the enumeration.</summary>
	/// <returns>A System.Object that represents the e-mail attachment.</returns>
	object IEnumerator.Current
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return GetCurrent();
		}
	}

	/// <summary>Gets the current e-mail attachment in the enumeration.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPEmailAttachment" /> object that represents the e-mail attachment.</returns>
	public SPEmailAttachment Current
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return GetCurrent();
		}
	}

	internal AttachmentEnumerator(MimePart mimeEntity, Dictionary<string, string> contentIds, bool bodyFound)
	{
		m_MimePart = mimeEntity;
		m_ContentIds = contentIds;
		m_BodyFound = bodyFound;
	}

	private SPEmailAttachment GetCurrent()
	{
		if (m_InnerEnumerator != null)
		{
			return m_InnerEnumerator.Current;
		}
		return new SPEmailAttachment(m_Node as MimePart);
	}

	/// <summary>Advances the enumerator to the next e-mail attachment, if one exists.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public bool MoveNext()
	{
		Header header = m_MimePart.Headers.FindFirst(HeaderId.ContentType);
		string text = ((header == null) ? string.Empty : header.Value);
		bool flag = m_MimePart.HasChildren && text == "multipart/alternative";
		if (m_ContentIds == null && header != null && !flag && text != "multipart/mixed" && text != "multipart/appledouble")
		{
			if (m_AtStart && !text.StartsWith("multipart/", StringComparison.OrdinalIgnoreCase))
			{
				SPEmailAttachment sPEmailAttachment = new SPEmailAttachment(m_MimePart);
				if (!string.IsNullOrEmpty(sPEmailAttachment.FileName))
				{
					m_Node = m_MimePart;
					m_AtStart = false;
					return true;
				}
			}
			return false;
		}
		if (m_InnerEnumerator != null)
		{
			if (m_InnerEnumerator.MoveNext())
			{
				return true;
			}
			m_InnerEnumerator = null;
		}
		bool atStart = m_AtStart;
		if (m_AtStart)
		{
			m_Node = (flag ? m_MimePart.LastChild : m_MimePart.FirstChild);
			m_AtStart = false;
			if (m_Node == null)
			{
				return false;
			}
		}
		if (!atStart || (m_ContentIds == null && m_BodyFound && !flag))
		{
			m_Node = m_Node.NextSibling;
		}
		if (m_Node == null)
		{
			return false;
		}
		if (m_ContentIds != null)
		{
			Header header2 = (m_Node as MimePart).Headers.FindFirst(HeaderId.ContentType);
			if (header2 != null && header2.Value.StartsWith("multipart/") && header2.Value != "multipart/digest")
			{
				m_InnerEnumerator = new AttachmentEnumerator(m_Node as MimePart, m_ContentIds, m_BodyFound);
				return MoveNext();
			}
			Header header3 = (m_Node as MimePart).Headers.FindFirst(HeaderId.ContentId);
			if (header3 == null || !m_ContentIds.ContainsKey(header3.Value.ToLower(CultureInfo.InvariantCulture)))
			{
				return MoveNext();
			}
		}
		else
		{
			Header header4 = (m_Node as MimePart).Headers.FindFirst(HeaderId.ContentType);
			Header header5 = (m_Node as MimePart).Headers.FindFirst(HeaderId.ContentDisposition);
			if (header5 == null && (header4 == null || header4.Value == "text/html"))
			{
				return MoveNext();
			}
			if (header4 != null)
			{
				if (header4.Value == "multipart/appledouble" || ((flag || text == "multipart/mixed") && header4.Value == "multipart/mixed"))
				{
					m_InnerEnumerator = new AttachmentEnumerator(m_Node as MimePart, m_ContentIds, bodyFound: false);
					return MoveNext();
				}
				if (text == "multipart/appledouble" && header4.Value == "application/applefile")
				{
					return MoveNext();
				}
			}
		}
		return true;
	}

	/// <summary>Resets the enumerator to its initial state.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Reset()
	{
		m_Node = null;
		m_AtStart = true;
		m_InnerEnumerator = null;
	}
}
