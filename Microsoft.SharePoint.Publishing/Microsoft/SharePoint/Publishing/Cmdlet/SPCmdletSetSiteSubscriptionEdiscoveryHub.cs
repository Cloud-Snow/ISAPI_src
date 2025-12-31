using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Set", "SPSiteSubscriptionEdiscoveryHub", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletSetSiteSubscriptionEdiscoveryHub : SPCmdlet
{
	private SPSitePipeBind hubSiteCollectionPipeBind;

	private string clawSearchScope;

	private SPSite hubSiteCollection;

	private SPSiteSubscription claw;

	private SPSiteSubscriptionSettingsManager settingsManager;

	[Parameter(Mandatory = true, ValueFromPipeline = true)]
	public SPSitePipeBind Site
	{
		get
		{
			return hubSiteCollectionPipeBind;
		}
		set
		{
			hubSiteCollectionPipeBind = value;
		}
	}

	[Parameter(Mandatory = false, ValueFromPipelineByPropertyName = true)]
	public string SearchScope
	{
		get
		{
			return clawSearchScope;
		}
		set
		{
			clawSearchScope = value;
		}
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override void InternalValidate()
	{
		hubSiteCollection = hubSiteCollectionPipeBind.Read();
		if (hubSiteCollection == null)
		{
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterInvalidSiteObject")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (hubSiteCollection.RootWeb.Features[FeatureIds.Holds] == null)
		{
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterHubSiteHoldsNotEnabled")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		claw = hubSiteCollection.SiteSubscription;
		if (claw == null)
		{
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterHubSiteNoSubscription")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		settingsManager = SPSiteSubscriptionSettingsManager.Local;
		if (settingsManager == null)
		{
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterNoSubscriptionSettingsManager")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (string.IsNullOrEmpty(clawSearchScope))
		{
			clawSearchScope = string.Empty;
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterEdiscoveryNoSearchScopes")), ErrorCategory.InvalidArgument, this);
		}
	}

	protected override void InternalProcessRecord()
	{
		SPServiceContext serviceContext = SPServiceContext.GetContext(hubSiteCollection);
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(serviceContext);
		if (settings.TryGetProperty("eDiscovery_SiteSubscription_Hub", out Guid value) && value != hubSiteCollection.ID)
		{
			using SPSite sPSite = new SPSite(value);
			sPSite.RootWeb.AllowUnsafeUpdates = true;
			sPSite.RootWeb.Properties["Is_eDiscovery_SiteSubscription_Hub"] = bool.FalseString;
			sPSite.RootWeb.Properties.Update();
		}
		SPSiteSubscriptionPropertyCollection properties = settingsManager.GetProperties(claw);
		properties.SetValue("eDiscovery_SiteSubscription_Hub", hubSiteCollection.ID);
		properties.Update();
		hubSiteCollection.RootWeb.AllowUnsafeUpdates = true;
		hubSiteCollection.RootWeb.Properties["Is_eDiscovery_SiteSubscription_Hub"] = bool.TrueString;
		hubSiteCollection.RootWeb.Properties["eDiscovery_SiteSubscription_SearchScope"] = clawSearchScope;
		hubSiteCollection.RootWeb.Properties.Update();
	}
}
