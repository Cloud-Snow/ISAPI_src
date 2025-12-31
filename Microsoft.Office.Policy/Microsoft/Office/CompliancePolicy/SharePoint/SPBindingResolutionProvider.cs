using System;
using Microsoft.Office.CompliancePolicy.PolicyConfiguration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.CompliancePolicy.SharePoint;

internal sealed class SPBindingResolutionProvider : BindingResolutionProvider
{
	public override BindingMetadata TryResolve(BindingMetadata bindingMetadata)
	{
		if (string.Equals(bindingMetadata.ImmutableIdentity, "All", StringComparison.OrdinalIgnoreCase))
		{
			return bindingMetadata;
		}
		SPWebApplication sPWebApplication = null;
		SPJobDefinition sPJobDefinition = base.SyncAgentContext.SyncAgentHost as SPJobDefinition;
		if (sPJobDefinition != null)
		{
			sPWebApplication = sPJobDefinition.Parent as SPWebApplication;
		}
		if (sPWebApplication == null)
		{
			return null;
		}
		BindingMetadata bindingMetadata2 = null;
		try
		{
			SPContainerId sPContainerId = null;
			SPContainerId sPContainerId2 = SPContainerId.Create(bindingMetadata.ImmutableIdentity);
			switch (sPContainerId2.ContainerType)
			{
			case SPContainerType.Site:
			{
				using (SPSite sPSite2 = new SPSite(sPContainerId2.SiteUrl.ToString()))
				{
					if (sPSite2.WebApplication.Id == sPWebApplication.Id)
					{
						sPContainerId = SPContainerId.CreateFromSite(sPSite2);
					}
				}
				break;
			}
			case SPContainerType.Web:
			{
				using (SPSite sPSite = new SPSite(sPContainerId2.SiteUrl.ToString()))
				{
					if (sPSite.WebApplication.Id == sPWebApplication.Id)
					{
						using SPWeb web = new SPWeb(sPSite, sPContainerId2.SiteUrl.ToString());
						sPContainerId = SPContainerId.CreateFromWeb(web);
					}
				}
				break;
			}
			}
			if (sPContainerId != null)
			{
				bindingMetadata2 = new BindingMetadata(sPContainerId.Title, sPContainerId.SiteUrl.ToString(), sPContainerId.Serialize());
				bindingMetadata2.Workload = bindingMetadata.Workload;
			}
		}
		catch (Exception exception)
		{
			base.SyncAgentContext.LogProvider.LogOneEntry("BindingResolutionProvider", string.Empty, string.Empty, ExecutionLog.EventType.Error, "BindingResolutionProvider error", "BindingResolutionProvider error", exception);
		}
		return bindingMetadata2;
	}
}
