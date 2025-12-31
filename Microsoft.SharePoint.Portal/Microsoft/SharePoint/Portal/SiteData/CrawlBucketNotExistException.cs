using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class CrawlBucketNotExistException : Exception
{
	private long m_bucketid;

	/// <summary>The bucketid property of the CrawlBucketNotExistException gets the identifier of the content source to crawl.</summary>
	/// <returns>Int64. The identifier of the content source.</returns>
	public long bucketid => m_bucketid;

	/// <summary>Initializes a new instance of the CrawlBucketNotExistException class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="bucketid">The bucket identifier.</param>
	/// <param name="inner">Not used.</param>
	public CrawlBucketNotExistException(string message, long bucketid, Exception inner)
		: base(message, inner)
	{
		m_bucketid = bucketid;
	}
}
