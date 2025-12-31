using System;
using System.Management.Automation;
using System.Security.Permissions;
using Microsoft.SharePoint.PowerShell;
using Microsoft.SharePoint.Publishing.Internal;

namespace Microsoft.SharePoint.Publishing.Cmdlet;

[Cmdlet("Get", "SPSiteSubscriptionEdiscoverySearchScope", SupportsShouldProcess = true)]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SPCmdletGetSiteSubscriptionEdiscoverySearchScope : SPCmdlet
{
	private SPSiteSubscriptionPipeBind identityPipeBind;

	private SPSiteSubscription claw;

	[Parameter(Mandatory = true, ValueFromPipeline = true, Position = 0)]
	public SPSiteSubscriptionPipeBind Identity
	{
		get
		{
			return identityPipeBind;
		}
		set
		{
			identityPipeBind = value;
		}
	}

	protected override bool RequireUserFarmAdmin()
	{
		return true;
	}

	protected override void InternalValidate()
	{
		claw = Identity.Read();
		if (claw == null)
		{
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterInvalidSiteSubscriptionObject")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
		if (claw.Sites.Count <= 0)
		{
			WriteError(new ArgumentException(Resources.GetString("CmdletParameterNoSitesInSiteSubscription")), ErrorCategory.InvalidArgument, this);
			SkipProcessCurrentRecord();
		}
	}

	protected override void InternalProcessRecord()
	{
		Guid value = Guid.Empty;
		SPSite sPSite = null;
		string outputInstance = string.Empty;
		SPSiteSubscriptionSettings settings = SPSiteSubscriptionSettings.GetSettings(claw);
		if (settings != null)
		{
			settings.TryGetProperty("eDiscovery_SiteSubscription_Hub", out value);
			if (value != Guid.Empty)
			{
				using (sPSite = new SPSite(value))
				{
					outputInstance = sPSite.RootWeb.Properties["eDiscovery_SiteSubscription_SearchScope"];
				}
			}
		}
		WriteResult(outputInstance);
	}
}
