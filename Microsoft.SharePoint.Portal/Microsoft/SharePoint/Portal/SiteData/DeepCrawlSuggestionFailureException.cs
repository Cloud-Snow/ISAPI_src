using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DeepCrawlSuggestionFailureException : Exception
{
	private string m_Title;

	private string m_Url;

	/// <summary>Obsolete.</summary>
	public string Title => m_Title;

	/// <summary>Obsolete.</summary>
	public string Url => m_Url;

	/// <summary>Obsolete.</summary>
	/// <param name="message"></param>
	/// <param name="Title"></param>
	/// <param name="Url"></param>
	/// <param name="inner"></param>
	public DeepCrawlSuggestionFailureException(string message, string Title, string Url, Exception inner)
		: base(message, inner)
	{
		m_Title = Title;
		m_Url = Url;
	}
}
