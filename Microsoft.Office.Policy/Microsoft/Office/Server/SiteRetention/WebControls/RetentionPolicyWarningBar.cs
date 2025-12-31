using System;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.CompliancePolicy.SharePoint;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.SiteRetention.WebControls;

[ToolboxData("<{0}:RetentionPolicyWarningBar runat=server></{0}:RetentionPolicyWarningBar>")]
public class RetentionPolicyWarningBar : WebControl, INamingContainer
{
	protected override void OnLoad(EventArgs e)
	{
		using SPPolicyStoreProxy sPPolicyStoreProxy = SPComplianceUtility.GetContextPolicyProxy();
		if (sPPolicyStoreProxy == null)
		{
			SetText(SPUtility.GetLocalizedString("$Resources:dlccore,RetentionPolicyWarningBarCannotCheck;", null, (uint)CultureInfo.CurrentUICulture.LCID));
		}
		else if (RetentionPolicyApplied(sPPolicyStoreProxy))
		{
			SetText(SPUtility.GetLocalizedString("$Resources:dlccore,RetentionPolicyWarningBar;", null, (uint)CultureInfo.CurrentUICulture.LCID));
		}
	}

	private static bool RetentionPolicyApplied(SPPolicyStoreProxy policyStore)
	{
		using SPSite sPSite = new SPSite(SPContext.Current.Site.ID);
		using SPSiteComplianceItemContainer sPSiteComplianceItemContainer = new SPSiteComplianceItemContainer(sPSite);
		if (policyStore.GetAssociationForContainerOrTemplate(sPSiteComplianceItemContainer) == null)
		{
			return false;
		}
		using SPWeb spWeb = sPSite.OpenWeb(SPContext.Current.Web.ID);
		using SPWebComplianceItemContainer webContainer = new SPWebComplianceItemContainer(sPSiteComplianceItemContainer, spWeb);
		return !HasExemptBinding(policyStore, webContainer);
	}

	private static bool HasExemptBinding(SPPolicyStoreProxy policyStore, SPWebComplianceItemContainer webContainer)
	{
		return policyStore.GetEffectiveRetentionBinding(webContainer)?.IsExempt ?? false;
	}

	private void SetText(string text)
	{
		if (!string.IsNullOrEmpty(text))
		{
			SPPageStatusSetter sPPageStatusSetter = new SPPageStatusSetter();
			sPPageStatusSetter.AddStatus("", text, SPPageStatusColor.Yellow);
			Controls.Add(sPPageStatusSetter);
		}
	}
}
