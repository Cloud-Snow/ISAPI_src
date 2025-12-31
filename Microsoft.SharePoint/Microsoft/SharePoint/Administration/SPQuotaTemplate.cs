using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a reusable definition of a quota that is applied to SharePoint sites in the deployment. </summary>
[Guid("4F0D8E06-2C46-49f6-83E2-94B9925ACBDA")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPQuotaTemplate : SPQuota
{
	[Persisted]
	private string m_NameQuota;

	/// <summary>Gets or sets the name of the quote template. </summary>
	/// <returns>A string that contains the name. The default value is an empty string.</returns>
	public string Name
	{
		get
		{
			return m_NameQuota;
		}
		set
		{
			m_NameQuota = value;
		}
	}

	/// <summary>Gets the ID of the quota template. </summary>
	/// <returns>A string that specifies the ID.</returns>
	public string Value => base.QuotaID.ToString();

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPQuotaTemplate" /> class.</summary>
	public SPQuotaTemplate()
	{
		m_NameQuota = string.Empty;
	}
}
