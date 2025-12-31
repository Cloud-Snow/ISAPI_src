using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents the properties of a Web site creation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebProvisioningProperties
{
	private SPWeb m_web;

	private string m_sData;

	/// <summary>Gets the root Web site that is affected by the creation of the Web site.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the root Web site.</returns>
	public SPWeb Web
	{
		get
		{
			return m_web;
		}
		internal set
		{
			m_web = value;
		}
	}

	/// <summary>Gets custom data that is used in creating the Web site.</summary>
	/// <returns>A string that contains the custom data.</returns>
	public string Data
	{
		get
		{
			return m_sData;
		}
		internal set
		{
			m_sData = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPWebProvisioningProperties" /> class.</summary>
	public SPWebProvisioningProperties()
	{
	}
}
