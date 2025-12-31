using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SPSiteProvisioningProvider : IDisposable
{
	public abstract void InitialGMSiteCollectionUpdate(string tenantUrn, SPSiteCollectionDTOInfo siteInfo);

	public abstract void GMSiteCollectionUpdateForRemove(string tenantCompanyId, RemoveSiteWorkflowData removeSiteInfo);

	public abstract bool MarkSiteUpdateFailed(string siteUrl);

	public abstract void GMSiteCollectionUpdateForUpdateProjectInstance(Uri uri, bool addProject);

	public abstract void Dispose();
}
