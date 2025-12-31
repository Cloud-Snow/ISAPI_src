using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AreaDuplicateException : Exception
{
	private string m_AreaName;

	/// <summary>Gets or sets the name of the area.</summary>
	/// <returns>String that represents the name of the area.</returns>
	public string AreaName => m_AreaName;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.AreaDuplicateException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="AreaName">The name of the area.</param>
	/// <param name="inner">Not used.</param>
	public AreaDuplicateException(string message, string AreaName, Exception inner)
		: base(message, inner)
	{
		m_AreaName = AreaName;
	}
}
