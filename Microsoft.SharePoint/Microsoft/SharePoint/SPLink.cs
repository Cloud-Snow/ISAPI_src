using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Describes a link to or from a document or regular list item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPLink
{
	private char m_cStatus;

	private string m_sAbsoluteUrl;

	private string m_sServerRelativeUrl;

	private string m_sUrlParameter;

	private Guid m_gWebId;

	private Guid m_gFieldId;

	/// <summary>Gets the server-relative URL of the link.</summary>
	/// <returns>A string that contains the server-relative URL or the link. Returns null if the link goes to an external server.</returns>
	public string ServerRelativeUrl => m_sServerRelativeUrl;

	/// <summary>Gets the absolute URL of the link.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string Url => m_sAbsoluteUrl;

	/// <summary>Gets a Boolean value that indicates whether the link goes to or from a page within the current Web site.</summary>
	/// <returns>true if the link is internal to the Web site; otherwise, false.</returns>
	public bool IsInternal => m_cStatus != 'U';

	/// <summary>Gets a Boolean value that indicates whether the link is broken.</summary>
	/// <returns>true if the link is broken; otherwise, false.</returns>
	public bool IsBroken => m_cStatus == 'N';

	/// <summary>Gets a Boolean value that indicates whether the link goes to a folder within the current Web site.</summary>
	/// <returns>true if the link goes to a folder within the current Web site; otherwise, false.</returns>
	public bool IsToFolder
	{
		get
		{
			if (m_cStatus != 'W')
			{
				return m_cStatus == 'D';
			}
			return true;
		}
	}

	/// <summary>Gets a parameter that is passed as part of a URL in a link.</summary>
	/// <returns>A string that contains the parameter.</returns>
	public string UrlParameter => m_sUrlParameter;

	/// <summary>Gets the ID of the site containing the link.</summary>
	/// <returns>A GUID that identifies the Web site.</returns>
	public Guid WebId => m_gWebId;

	internal Guid FieldId => m_gFieldId;

	internal SPLink(SPWeb web, char cStatus, string sUrl, string sUrlParameter, Guid gWebId, Guid gFieldId)
	{
		m_cStatus = cStatus;
		if (sUrl.Length > 0 && sUrl[0] == '/')
		{
			m_sServerRelativeUrl = sUrl;
		}
		else if (SPUtility.IsAbsoluteUrl(sUrl))
		{
			m_sServerRelativeUrl = null;
			m_sAbsoluteUrl = sUrl;
		}
		else
		{
			m_sServerRelativeUrl = web.GetServerRelativeUrlFromUrl(sUrl, includeQueryString: true, canonicalizeUrl: false);
		}
		if (m_sAbsoluteUrl == null)
		{
			m_sAbsoluteUrl = web.Site.MakeFullUrl(m_sServerRelativeUrl);
		}
		m_sUrlParameter = sUrlParameter;
		m_gWebId = gWebId;
		m_gFieldId = gFieldId;
	}
}
