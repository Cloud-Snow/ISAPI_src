using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface IServiceAdministration
{
	/// <returns>Returns <see cref="T:System.Type" />.</returns>
	Type[] GetApplicationTypes();

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPPersistedTypeDescription" />.</returns>
	/// <param name="serviceApplicationType"></param>
	SPPersistedTypeDescription GetApplicationTypeDescription(Type serviceApplicationType);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPServiceApplication" />.</returns>
	/// <param name="name"></param>
	/// <param name="serviceApplicationType"></param>
	/// <param name="provisioningContext"></param>
	SPServiceApplication CreateApplication(string name, Type serviceApplicationType, SPServiceProvisioningContext provisioningContext);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPServiceApplicationProxy" />.</returns>
	/// <param name="name"></param>
	/// <param name="serviceApplication"></param>
	/// <param name="provisioningContext"></param>
	SPServiceApplicationProxy CreateProxy(string name, SPServiceApplication serviceApplication, SPServiceProvisioningContext provisioningContext);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPAdministrationLink" />.</returns>
	/// <param name="serviceApplicationType"></param>
	SPAdministrationLink GetCreateApplicationLink(Type serviceApplicationType);

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPCreateApplicationOptions" />.</returns>
	/// <param name="serviceApplicationType"></param>
	SPCreateApplicationOptions GetCreateApplicationOptions(Type serviceApplicationType);
}
