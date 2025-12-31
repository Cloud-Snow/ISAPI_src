using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Base class that is used for load balancers in document conversions.</summary>
[Guid("B320EF2E-B1B7-4AA2-9564-33FB587987DC")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPLoadBalancerServiceInstance : SPWindowsServiceInstance
{
	/// <summary>Gets the URL of the load-balancer service instance.</summary>
	/// <returns>A string that contains the URL of the service instance.</returns>
	public virtual string Url => string.Empty;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPLoadBalancerServiceInstance" /> class.</summary>
	public SPLoadBalancerServiceInstance()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPLoadBalancerServiceInstance" /> class based on the specified service instance name, server, and Windows service.</summary>
	/// <param name="name">A string that specifies a name for the service instance.</param>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server on which to create the service instance.</param>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPWindowsService" /> object that represents a Windows service.</param>
	public SPLoadBalancerServiceInstance(string name, SPServer server, SPWindowsService service)
		: base(name, server, service)
	{
	}
}
