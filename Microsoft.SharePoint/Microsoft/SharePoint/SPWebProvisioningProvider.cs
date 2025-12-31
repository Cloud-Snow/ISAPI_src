using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides a handler for responding to Web site creation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPWebProvisioningProvider
{
	/// <summary>Occurs after a Web site is created.</summary>
	/// <param name="props">An <see cref="T:Microsoft.SharePoint.SPWebProvisioningProperties" /> object that represents properties of the site creation event.</param>
	public abstract void Provision(SPWebProvisioningProperties props);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPWebProvisioningProvider" /> class.</summary>
	protected SPWebProvisioningProvider()
	{
	}
}
