using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Stores information from Microsoft Active Directory directory service about a user or group. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class MembershipInfo
{
	private string m_cn;

	private byte[] m_SID;

	/// <summary>Gets the Microsoft Windows account name that identifies this user or a group of users.</summary>
	/// <returns>String that gets the Windows NT account name for a user or group.</returns>
	public string cn => m_cn;

	/// <summary>Gets the security identifier (SID) for this user or group.</summary>
	/// <returns>Int8 that gets the SID that uniquely identifies this user or group.</returns>
	public byte[] SID => m_SID;

	public MembershipInfo()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.MembershipInfo" /> class with the specified user or group name and security identifier (SID).</summary>
	/// <param name="cn">Name that identifies this user or group.</param>
	/// <param name="SID">Security identifier (SID) that uniquely identifies this user or group name.</param>
	public MembershipInfo(string cn, byte[] SID)
	{
		m_cn = cn;
		m_SID = SID;
	}
}
