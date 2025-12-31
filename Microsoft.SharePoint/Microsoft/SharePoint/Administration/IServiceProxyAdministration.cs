using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IServiceProxyAdministration
{
	/// <returns>Returns <see cref="T:System.Type" />.</returns>
	Type[] GetProxyTypes();

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPPersistedTypeDescription" />.</returns>
	/// <param name="serviceApplicationProxyType"></param>
	SPPersistedTypeDescription GetProxyTypeDescription(Type serviceApplicationProxyType);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPServiceApplicationProxy" />.</returns>
	/// <param name="serviceApplicationProxyType"></param>
	/// <param name="name"></param>
	/// <param name="serviceApplicationUri"></param>
	/// <param name="provisioningContext"></param>
	SPServiceApplicationProxy CreateProxy(Type serviceApplicationProxyType, string name, Uri serviceApplicationUri, SPServiceProvisioningContext provisioningContext);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationLink" />.</returns>
	/// <param name="serviceApplicationProxyType"></param>
	SPAdministrationLink GetCreateProxyLink(Type serviceApplicationProxyType);
}
