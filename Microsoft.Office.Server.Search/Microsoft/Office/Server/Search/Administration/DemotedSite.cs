using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents a demoted site for Enterprise Search.</summary>
[DataContract]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DemotedSite
{
	private Uri url;

	internal DemotedSiteCollection parent;

	/// <summary>Gets the URL for a demoted site.</summary>
	/// <returns>A System.Uri object representing the URL for the demoted site.</returns>
	[DataMember]
	public Uri Url
	{
		get
		{
			return url;
		}
		private set
		{
			url = value;
		}
	}

	/// <summary>Gets the number of crawled documents for a demoted site.</summary>
	/// <returns>A 32-bit integer containing the number of crawled documents.</returns>
	[Obsolete]
	public int CrawledDocumentCount => 0;

	internal DemotedSite(string url, DemotedSiteCollection parent)
	{
		this.url = new Uri(url);
		this.parent = parent;
	}

	/// <summary>Deletes the demoted site.</summary>
	public void Delete()
	{
		parent.Remove(this);
	}
}
