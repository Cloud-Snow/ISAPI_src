using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

internal interface ITenantLifeCycleWorkItem
{
	Guid AddProvisionOrRestampTenantWorkItem(SPTenantInfo tenantInfo);

	Guid AddDeleteTenantWorkItem(SPTenantInfo tenantInfo);
}
