using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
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
public class CommunitySettingsPage : LayoutsPageBase
{
	protected Microsoft.SharePoint.WebControls.InputFormSection AutoApprovalSection;

	protected Microsoft.SharePoint.WebControls.InputFormSection ReportAbuseSection;

	protected CheckBox CheckEnableAutoApproval;

	protected CheckBox CheckEnableReportAbuse;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManageWeb;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Page.ViewStateUserKey = null;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPWeb web = SPContext.Current.Web;
		DateTimeControl dateTimeControl = (DateTimeControl)FindNestedControl("establishedDate", Page);
		CommunityUtils.SetDateTimeControlSettings(SPContext.Current, dateTimeControl);
		if (Page.IsPostBack)
		{
			return;
		}
		DateTime selectedDate = web.Created;
		if (web.AllProperties[CommunitiesConstants.CommunityEstablishedDateKey] != null)
		{
			selectedDate = (DateTime)web.AllProperties[CommunitiesConstants.CommunityEstablishedDateKey];
			selectedDate = web.RegionalSettings.TimeZone.UTCToLocalTime(selectedDate);
		}
		dateTimeControl.SelectedDate = selectedDate;
		if (web.IsRootWeb)
		{
			AutoApprovalSection.Visible = true;
			CheckEnableAutoApproval.Checked = CommunityUtils.IsAutoApprovalEnabled(web);
			if (web.AssociatedVisitorGroup != null)
			{
				FormattedString formattedString = (FormattedString)FindNestedControl("AutoApprovalDesc", Page);
				formattedString.EncodeMethod = SPEncodeMethod.NoEncode;
				formattedString.FormatText = SPEncode.NoEncode(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Community_AutoApprovalDesc), new object[2]
				{
					"<a href=\"" + SPUtility.GetWebLayoutsFolder(base.Web) + "people.aspx?MembershipGroupId=" + web.AssociatedVisitorGroup.ID + "\">",
					"</a>"
				}));
			}
		}
		if (web.Features[CommunitiesConstants.AbuseReportsList_FeatureId] != null)
		{
			ReportAbuseSection.Visible = true;
			CheckEnableReportAbuse.Checked = CommunityUtils.IsReportAbuseEnabled(web);
		}
	}

	private Control FindNestedControl(string id, Control parentControl)
	{
		if (parentControl.ID == id)
		{
			return parentControl;
		}
		foreach (Control control2 in parentControl.Controls)
		{
			Control control = FindNestedControl(id, control2);
			if (control != null)
			{
				return control;
			}
		}
		return null;
	}

	protected void BtnSave_Click(object sender, EventArgs e)
	{
		DateTimeControl ctrl = (DateTimeControl)FindNestedControl("establishedDate", Page);
		SPWeb web = SPContext.Current.Web;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			sPWeb.AllowUnsafeUpdates = true;
			sPWeb.AllProperties[CommunitiesConstants.CommunityEstablishedDateKey] = sPWeb.RegionalSettings.TimeZone.LocalTimeToUTC(ctrl.SelectedDate);
			if (sPWeb.IsRootWeb && CheckEnableAutoApproval.Enabled)
			{
				sPWeb.AllProperties[CommunitiesConstants.CommunityEnableAutoApprovalKey] = CheckEnableAutoApproval.Checked.ToString();
			}
			if (sPWeb.Features[CommunitiesConstants.AbuseReportsList_FeatureId] != null && CheckEnableReportAbuse.Checked != CommunityUtils.IsReportAbuseEnabled(sPWeb))
			{
				sPWeb.AllProperties[CommunitiesConstants.CommunityEnableReportAbuseKey] = CheckEnableReportAbuse.Checked.ToString();
				FunctionalityEnablers.EnableDisableAbuseReports(sPWeb, CheckEnableReportAbuse.Checked);
			}
			sPWeb.Update();
		});
		Redirect();
	}

	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	private static void Redirect()
	{
		SPUtility.Redirect("settings.aspx", SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource, HttpContext.Current);
	}
}
