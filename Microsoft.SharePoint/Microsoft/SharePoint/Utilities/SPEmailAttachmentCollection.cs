using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Exchange.Data.Mime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Utilities;

/// <summary>Represents the attachments in an e-mail message. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPEmailAttachmentCollection : IEnumerable
{
	private MimePart m_MimePart;

	private Dictionary<string, string> m_ContentIds;

	private bool m_BodyFound;

	internal SPEmailAttachmentCollection(MimePart mimeEntity, Dictionary<string, string> contentIds, bool bodyFound)
	{
		m_MimePart = mimeEntity;
		m_ContentIds = contentIds;
		m_BodyFound = bodyFound;
	}

	/// <summary>Returns an enumerator to iterate through the attachments in an e-mail message. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator GetEnumerator()
	{
		return new AttachmentEnumerator(m_MimePart, m_ContentIds, m_BodyFound);
	}
}
