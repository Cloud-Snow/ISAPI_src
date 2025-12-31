using System;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.EvaluatorModeProvisioning;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("106B20CB-C44D-4464-AB02-ADFA3A0E3F72")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SearchServerWizardProvisioner : SharedEvaluatorModeProvisioner
{
	internal static string DefaultSiteTemplate
	{
		get
		{
			if (SearchHelper.IsSearchSKU)
			{
				return "SRCHCENTERLITE";
			}
			return "SRCHCEN";
		}
	}

	public SearchServerWizardProvisioner(string provisionerName, SharedEvaluatorModeProvisioning parent, TraceListener listener)
		: base(provisionerName, parent, listener)
	{
		base.SiteTemplate = DefaultSiteTemplate;
		base.ProvisioningAssemblyTemplate = null;
	}

	public override void Provision()
	{
		Tracer.Enter("SearchServerWizardProvisioner.Provision");
		SetSiteOwnerAccount();
		base.Provision();
		provisionedUri = new Uri(Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCentralAdministrationUrl() + "_admin/search/msswelcome.aspx");
		Tracer.Leave("SearchServerWizardProvisioner.Provision/Finished");
	}

	private void SetSiteOwnerAccount()
	{
		Tracer.Enter("SearchServerWizardProvisioner.SetSiteOwnerAccount.");
		if (!string.IsNullOrEmpty(base.ApplicationPoolUser) && base.ApplicationPoolUser.Contains("\\"))
		{
			base.SiteOwnerAccount = base.ApplicationPoolUser;
		}
		Tracer.Leave("SearchServerWizardProvisioner.SetSiteOwnerAccount.");
	}
}
