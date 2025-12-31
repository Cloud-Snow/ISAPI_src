using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when an attempt is made to use a crawl folder that is not supported.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CrawlFolderNotSupportedException : Exception
{
	private string m_folder;

	/// <summary>Gets the name of the folder that is not supported.</summary>
	/// <returns>String that represents the name of the folder that is not supported.</returns>
	public string folder => m_folder;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.CrawlFolderNotSupportedException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="folder">The crawl folder.</param>
	/// <param name="inner">The inner exception that is the cause of this exception.</param>
	public CrawlFolderNotSupportedException(string message, string folder, Exception inner)
		: base(message, inner)
	{
		m_folder = folder;
	}
}
