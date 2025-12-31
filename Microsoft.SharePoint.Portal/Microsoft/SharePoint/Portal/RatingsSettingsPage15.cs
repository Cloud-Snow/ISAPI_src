using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RatingsSettingsPage15 : LayoutsPageBase
{
	private const string referrerViewstateKey = "__REFERER__";

	private const string folderContentTypeId = "0x0120";

	private const string documentSetContentTypeId = "0x0120D520";

	private RadioButton radBtnYes;

	private RadioButton radBtnNo;

	private RadioButton radBtnLikesExp;

	private RadioButton radBtnRatingsExp;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManageLists;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		radBtnYes = (RadioButton)ReputationHelper.FindNestedControl("RadEnableRatingsYes", Page);
		radBtnNo = (RadioButton)ReputationHelper.FindNestedControl("RadEnableRatingsNo", Page);
		radBtnLikesExp = (RadioButton)ReputationHelper.FindNestedControl("RadVotingExpLikes", Page);
		radBtnRatingsExp = (RadioButton)ReputationHelper.FindNestedControl("RadVotingExpRatings", Page);
		radBtnYes.AutoPostBack = true;
		if (Page.IsPostBack)
		{
			return;
		}
		SPList list = SPContext.Current.List;
		string experience = ReputationHelper.GetExperience(list, addProperty: false);
		if (ReputationHelper.ContainsFields(list, RatingsFeatureConstants.reputationAllFields) && !string.IsNullOrEmpty(experience))
		{
			radBtnYes.Checked = true;
			radBtnLikesExp.Enabled = true;
			radBtnRatingsExp.Enabled = true;
			switch (experience)
			{
			case "Likes":
				radBtnLikesExp.Checked = true;
				break;
			case "Ratings":
				radBtnRatingsExp.Checked = true;
				break;
			}
		}
		else
		{
			radBtnNo.Checked = true;
		}
		if (list.DataSource != null)
		{
			radBtnYes.Enabled = false;
			radBtnNo.Enabled = false;
			Button button = (Button)ReputationHelper.FindNestedControl("BtnSave", Page);
			if (button != null)
			{
				button.Visible = false;
			}
			EncodedLiteral encodedLiteral = (EncodedLiteral)ReputationHelper.FindNestedControl("EnableRatingsMessage", Page);
			encodedLiteral.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting((string)HttpContext.GetGlobalResourceObject("sps", "Ratings_DisabledForVirtualListsMessage", CultureInfo.CurrentUICulture));
		}
		ViewState["__REFERER__"] = ResourceFilePath.LayoutsPageUrlWithSubWeb("listedit.aspx") + "?List=" + SPContext.Current.List.ID.ToString("B");
	}

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		SPList list = SPContext.Current.List;
		if (radBtnYes.Checked)
		{
			string experience = ReputationHelper.GetExperience(list, addProperty: false);
			string text = (radBtnLikesExp.Checked ? "Likes" : "Ratings");
			if (text != experience)
			{
				if (!string.IsNullOrEmpty(experience))
				{
					ReputationHelper.SwitchReputation(list, text, experience);
				}
				else
				{
					ReputationHelper.EnableReputation(list, text);
				}
				list.Update();
			}
		}
		else
		{
			ReputationHelper.DisableReputation(list);
			list.Update();
		}
		Redirect();
	}

	protected void RadBtnYes_CheckedChanged(object sender, EventArgs e)
	{
		radBtnLikesExp.Enabled = radBtnYes.Checked;
		radBtnRatingsExp.Enabled = radBtnYes.Checked;
		radBtnRatingsExp.Checked = radBtnYes.Checked;
	}

	protected void RadBtnNo_CheckedChanged(object sender, EventArgs e)
	{
		radBtnLikesExp.Enabled = !radBtnNo.Checked;
		radBtnRatingsExp.Enabled = !radBtnNo.Checked;
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	private void Redirect()
	{
		string text = (string)ViewState["__REFERER__"];
		if (string.IsNullOrEmpty(text))
		{
			text = SPContext.Current.List.DefaultViewUrl;
		}
		SPUtility.Redirect(text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}
}
