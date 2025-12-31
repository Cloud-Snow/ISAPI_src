using System;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

internal interface ISiteCollectionLifeCycleWorkItem
{
	void DeploySiteVerification(SPSiteCollectionDTOInfo siteInfo);

	Guid AddDeploySiteWorkItem(SPSiteCollectionDTOInfo siteInfo);

	void RemoveSiteVerification(RemoveSiteWorkflowData removeSiteInfo);

	Guid AddRemoveSiteWorkItem(RemoveSiteWorkflowData removeSiteInfo);
}
