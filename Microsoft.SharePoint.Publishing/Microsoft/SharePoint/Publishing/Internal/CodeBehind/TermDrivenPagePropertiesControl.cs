using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class TermDrivenPagePropertiesControl : UserControl, IPostBackEventHandler
{
	private const string OnloadJavascript = "\r\nSP.SOD.executeFunc('TaxonomyNavProperties.js', 'Pub.Navigation.TermDrivenPagePropertiesTab', function() {\r\n    Microsoft.SharePoint.Taxonomy.TermStoreManager.addCustomPropertyTab(new Pub.Navigation.TermDrivenPagePropertiesTab('TermDrivenPagePropertiesTab'));\r\n});\r\n";

	private const string GetAspNetPrefixJavascript = "\r\nfunction TermDrivenPagePropertiesTab_getAspNetPrefix() {{ return '{0}'; }}\r\n";

	protected HiddenField targetUrlForChildTerms;

	protected Literal friendlyUrlPrefix;

	public void RaisePostBackEvent(string eventArgument)
	{
		throw new NotImplementedException();
	}

	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (!CommonUtilities.CurrentUri.ToString().Contains("Postback.FormServer.aspx"))
		{
			ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "SP.Taxonomy.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "SP.Publishing.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "TermStoreManager.js", localizable: false);
			ScriptLink.RegisterOnDemand(Page, "TaxonomyNavProperties.js", localizable: false);
			string key = "TermDrivenPagePropertiesTab_getAspNetPrefix";
			if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, GetType(), key))
			{
				string script = string.Format(CultureInfo.InvariantCulture, "\r\nfunction TermDrivenPagePropertiesTab_getAspNetPrefix() {{ return '{0}'; }}\r\n", new object[1] { ClientID + "_" });
				SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), key, script);
			}
			key = "loadTermDrivenPagePropertiesScript";
			if (!SPPageContentManager.IsStartupScriptRegistered(Page, GetType(), key))
			{
				SPPageContentManager.RegisterStartupScript(Page, GetType(), key, "\r\nSP.SOD.executeFunc('TaxonomyNavProperties.js', 'Pub.Navigation.TermDrivenPagePropertiesTab', function() {\r\n    Microsoft.SharePoint.Taxonomy.TermStoreManager.addCustomPropertyTab(new Pub.Navigation.TermDrivenPagePropertiesTab('TermDrivenPagePropertiesTab'));\r\n});\r\n");
			}
		}
	}
}
