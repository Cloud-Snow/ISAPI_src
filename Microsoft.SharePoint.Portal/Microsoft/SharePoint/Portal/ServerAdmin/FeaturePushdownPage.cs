using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.ServerAdmin;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class FeaturePushdownPage : GlobalAdminPageBase
{
	private const string ProgressRedirectPage = "/_admin/enablingfeatures.aspx";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected CheckBox EnableFeaturesCheckBox;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Literal EncodedLiteral3;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Label EnableFeaturesList;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnOkBottom;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Label LastSuccessfulRunLabel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageHeadTags PageHeader;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected static FeaturePushdownJob TimerJob
	{
		get
		{
			SPService value = SPFarm.Local.Services.GetValue<PortalService>(string.Empty);
			return value.JobDefinitions.GetValue<FeaturePushdownJob>("FeaturePushdownJob");
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public FeaturePushdownPage()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		if (!Page.IsPostBack)
		{
			if (null != TimerJob)
			{
				SPUtility.Redirect("/_admin/enablingfeatures.aspx", SPRedirectFlags.Static, HttpContext.Current);
			}
			DateTime lastSuccessfulRun = FeaturePushdownJob.LastSuccessfulRun;
			if (!lastSuccessfulRun.Equals(DateTime.MinValue))
			{
				LastSuccessfulRunLabel.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.FeaturePushdownJob_LastSuccessStatus), new object[1] { lastSuccessfulRun.ToLocalTime() }));
			}
			EnableFeaturesCheckBox.Checked = false;
			BtnOkBottom.Enabled = false;
			string format = "<a href=javascript:HelpWindowKey(\"PushdownFeatures\")>{0}</a>";
			if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerPremiumTrial, SetupLicensingConstants.Acid.OfficeServerPremium))
			{
				EnableFeaturesList.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.CurrentCulture, format, new object[1] { StringResourceManager.GetString(LocStringId.FeaturePushdown_EnableFeaturesList_Premium) }));
			}
			else
			{
				EnableFeaturesList.Text = SPHttpUtility.NoEncode(string.Format(CultureInfo.CurrentCulture, format, new object[1] { StringResourceManager.GetString(LocStringId.FeaturePushdown_EnableFeaturesList_Standard) }));
			}
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="args"></param>
	protected void BtnOk_Click(object sender, EventArgs args)
	{
		Validate();
		if (base.IsValid)
		{
			if (null == TimerJob)
			{
				SPService value = SPFarm.Local.Services.GetValue<PortalService>(string.Empty);
				FeaturePushdownJob featurePushdownJob = new FeaturePushdownJob(value);
				featurePushdownJob.Schedule = new SPOneTimeSchedule(DateTime.Now);
				featurePushdownJob.Update();
			}
			SPUtility.Redirect("/_admin/enablingfeatures.aspx", SPRedirectFlags.Static, HttpContext.Current);
		}
	}
}
