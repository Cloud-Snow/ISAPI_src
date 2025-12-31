using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchCenterSettings : SearchAdminPageBase
{
	protected InputFormTextBox TextBoxUrl;

	protected Button ButtonCancel;

	protected Button ButtonSave;

	private SPSiteSubscriptionPropertyCollection subscriptionProperties;

	private SPSiteSubscriptionPropertyCollection SubscriptionProperties
	{
		get
		{
			if (subscriptionProperties == null)
			{
				try
				{
					SPSiteSubscriptionSettingsManager localOrThrow = SPSiteSubscriptionSettingsManager.LocalOrThrow;
					if (localOrThrow != null)
					{
						SPSiteSubscription siteSubscription = SPContext.Current.SiteSubscription;
						if (siteSubscription != null)
						{
							subscriptionProperties = localOrThrow.GetProperties(siteSubscription);
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1922386u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Getting SPSiteSubscriptionPropertyCollection failed: {0}", ex);
					throw;
				}
			}
			return subscriptionProperties;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		if (!SearchAdminPageBase.IsTenantAdminSite())
		{
			ULS.SendTraceTag(1922387u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Site is not tenant admin.");
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(TextBoxUrl, "TextBoxUrl");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ButtonCancel, "ButtonCancel");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(ButtonSave, "ButtonSave");
		if (base.IsPostBack)
		{
			SPUtility.ValidateFormDigest();
		}
		else if (SubscriptionProperties != null)
		{
			foreach (KeyValuePair<string, object> item in (IEnumerable<KeyValuePair<string, object>>)SubscriptionProperties)
			{
				if (string.Compare(item.Key, "SRCH_ENH_FTR_URL", StringComparison.OrdinalIgnoreCase) == 0)
				{
					TextBoxUrl.Text = item.Value as string;
				}
			}
		}
		base.OnLoad(e);
	}

	protected void ButtonSave_Click(object sender, EventArgs e)
	{
		string text = TextBoxUrl.Text;
		if (SubscriptionProperties != null && text != null)
		{
			text = text.Trim().TrimEnd('/');
			if (SubscriptionProperties.ContainsKey("SRCH_ENH_FTR_URL"))
			{
				SubscriptionProperties.SetValue("SRCH_ENH_FTR_URL", text);
			}
			else
			{
				SubscriptionProperties.Add("SRCH_ENH_FTR_URL", text);
			}
			SubscriptionProperties.Update();
		}
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__OKBUTTON__", "<script type=\"text/javascript\">\r\n                     var ret ='refreshpanel()';\r\n                     window.frameElement.commonModalDialogClose(1, ret);\r\n                     </script>", addScriptTags: false);
		}
		else
		{
			Redirect();
		}
	}

	protected void ButtonCancel_Click(object sender, EventArgs e)
	{
		if (SPContext.Current.IsPopUI)
		{
			ScriptManager.RegisterStartupScript(this, GetType(), "__CANCELBUTTON__", "<script type=\"text/javascript\">\r\n                     if(null!=window.frameElement) window.frameElement.cancelPopUp();\r\n                     </script>", addScriptTags: false);
		}
		else
		{
			Redirect();
		}
	}

	private static void Redirect()
	{
		SPUtility.Redirect("searchadmin/TA_searchadministration.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}
}
