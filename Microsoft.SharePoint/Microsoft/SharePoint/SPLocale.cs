using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents the information for a locale that can be set in a SharePoint site, including the display name and locale identifier (LCID). </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPLocale
{
	private int m_lcid;

	private string m_strName;

	/// <summary>Gets the locale identifier (LCID) for the locale. </summary>
	/// <returns>A 32-bit integer that specifies the LCID.</returns>
	public int LCID => m_lcid;

	/// <summary>Gets the name of the locale as it is displayed in the user interface. </summary>
	/// <returns>A string that contains the name of the locale.</returns>
	public string DisplayName => m_strName;

	internal SPLocale(int lcid, string name)
	{
		m_lcid = lcid;
		m_strName = name;
	}
}
