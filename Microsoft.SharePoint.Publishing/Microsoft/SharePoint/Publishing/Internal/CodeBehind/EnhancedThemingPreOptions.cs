using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class EnhancedThemingPreOptions : UserControl, IFormDelegateControlSource
{
	protected InputFormSection inheritThemeSection;

	protected internal HtmlInputRadioButton inheritTheme;

	protected internal HtmlInputRadioButton selectTheme;

	protected EnhancedThemingPostOptions postOptions;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		foreach (Control control in Parent.Parent.Controls)
		{
			if (control.Controls.Count > 0 && control.Controls[0] is EnhancedThemingPostOptions enhancedThemingPostOptions)
			{
				postOptions = enhancedThemingPostOptions;
				break;
			}
		}
		if (base.IsPostBack)
		{
			return;
		}
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(SPContext.Current.Web);
		if (publishingWeb.Web.Site.Features[FeatureIds.PublishingResources] != null)
		{
			inheritTheme.Checked = publishingWeb.ThemedCssFolderUrl.IsInheriting;
			selectTheme.Checked = !inheritTheme.Checked;
			if (publishingWeb.Web.IsRootWeb)
			{
				inheritTheme.Disabled = true;
				selectTheme.Disabled = true;
			}
		}
		else
		{
			inheritThemeSection.Visible = false;
		}
	}

	public void OnFormInit(object objOfInterest)
	{
		HttpContext.Current.Items["ShareThemedCss"] = true;
	}

	public void OnFormSave(object objOfInterest)
	{
		if (string.Compare(postOptions.customThemeDirty.Value, bool.TrueString, StringComparison.OrdinalIgnoreCase) == 0)
		{
			SPWeb web = objOfInterest as SPWeb;
			using ThmxTheme thmxTheme = EnhancedThemingPostOptions.GetCustomThemeForWrite(web, "Custom.thmx");
			thmxTheme.Name = "Custom";
			postOptions.UpdateThemeFromForm(thmxTheme);
		}
	}
}
