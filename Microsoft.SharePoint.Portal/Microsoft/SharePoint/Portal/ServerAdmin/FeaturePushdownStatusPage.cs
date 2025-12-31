using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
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
public class FeaturePushdownStatusPage : GlobalAdminPageBase
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected const string WebApplicationColumnName = "WebApplicationStatus";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected const string SiteColumnName = "SiteStatus";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected const string WebColumnName = "WebStatus";

	private const string ResumeRedirectPage = "/_admin/enablingfeatures.aspx";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Panel PnlJobInProgress;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected DetailsView DvPushdownStatus;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Literal JobStatusLiteral;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnResumePushdown;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnCloseBottom;

	private static readonly string[] ColumnNames = new string[3] { "WebApplicationStatus", "SiteStatus", "WebStatus" };

	private static Guid FeaturePushdownJobId = Guid.Empty;

	private static FeaturePushdownJob PushdownFeaturesJob;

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
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		if (!base.IsPostBack)
		{
			RefreshPageView();
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void BtnResumePushdownJob_Click(object sender, EventArgs e)
	{
		SPService value = SPFarm.Local.Services.GetValue<PortalService>(string.Empty);
		FeaturePushdownJob featurePushdownJob = new FeaturePushdownJob(value);
		featurePushdownJob.Schedule = new SPOneTimeSchedule(DateTime.Now);
		featurePushdownJob.Update();
		SPUtility.Redirect("/_admin/enablingfeatures.aspx", SPRedirectFlags.Static, Context);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void BtnClose_Click(object sender, EventArgs e)
	{
		SPUtility.Redirect(PageToRedirectOnCancel, SPRedirectFlags.Static, Context);
	}

	private void RefreshPageView()
	{
		if (null == PushdownFeaturesJob)
		{
			PushdownFeaturesJob = TimerJob;
			if (null != PushdownFeaturesJob)
			{
				FeaturePushdownJobId = PushdownFeaturesJob.Id;
			}
		}
		if (null == PushdownFeaturesJob)
		{
			BtnResumePushdown.Visible = false;
			PnlJobInProgress.Visible = false;
			DateTime lastSuccessfulRun = FeaturePushdownJob.LastSuccessfulRun;
			if (lastSuccessfulRun.Equals(DateTime.MinValue))
			{
				JobStatusLiteral.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.FeaturePushdownJob_NoStatus));
				return;
			}
			JobStatusLiteral.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.FeaturePushdownJob_SuccessStatusColumn), new object[1] { lastSuccessfulRun.ToLocalTime() }));
			return;
		}
		base.Response.AppendHeader("Refresh", "30");
		BtnResumePushdown.Visible = false;
		PnlJobInProgress.Visible = true;
		FeaturePushdownJob featurePushdownJob = SPFarm.Local.GetObject(FeaturePushdownJobId) as FeaturePushdownJob;
		bool flag = false;
		if (null == featurePushdownJob)
		{
			foreach (SPJobHistory historyEntry in PushdownFeaturesJob.HistoryEntries)
			{
				if (historyEntry.Status == SPRunningJobStatus.Failed)
				{
					flag = true;
					break;
				}
			}
			PushdownFeaturesJob = null;
		}
		else
		{
			DataTable dataTable = CreateAndFillDataTable(featurePushdownJob);
			DataView defaultView = dataTable.DefaultView;
			DvPushdownStatus.DataSource = defaultView;
			DvPushdownStatus.DataBind();
			JobStatusLiteral.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.FeaturePushdownJob_InProgressStatusColumn), new object[1] { GetOfficeServerFeaturesBeingInstalledString() }));
		}
		if (flag)
		{
			PnlJobInProgress.Visible = false;
			BtnResumePushdown.Visible = true;
			JobStatusLiteral.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.FeaturePushdownJob_FailedStatusColumn));
		}
		else if (null == PushdownFeaturesJob)
		{
			BtnResumePushdown.Visible = false;
			PnlJobInProgress.Visible = false;
			JobStatusLiteral.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.FeaturePushdownJob_SucceededStatusColumn), new object[1] { GetOfficeServerFeaturesBeingInstalledString() }));
		}
	}

	private static DataTable CreateAndFillDataTable(FeaturePushdownJob job)
	{
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.CurrentCulture;
		string[] columnNames = ColumnNames;
		foreach (string columnName in columnNames)
		{
			DataColumn dataColumn = new DataColumn();
			dataColumn.DataType = typeof(string);
			dataColumn.ColumnName = columnName;
			dataTable.Columns.Add(dataColumn);
		}
		DataRow dataRow = dataTable.NewRow();
		dataTable.Rows.Add(dataRow);
		dataRow["WebApplicationStatus"] = job.WebApplicationStatus;
		dataRow["SiteStatus"] = job.SiteStatus;
		dataRow["WebStatus"] = job.WebStatus;
		return dataTable;
	}

	private static string GetOfficeServerFeaturesBeingInstalledString()
	{
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerPremiumTrial, SetupLicensingConstants.Acid.OfficeServerPremium))
		{
			return StringResourceManager.GetString(LocStringId.FeaturePushdown_EnableFeaturesList_Premium);
		}
		return StringResourceManager.GetString(LocStringId.FeaturePushdown_EnableFeaturesList_Standard);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public FeaturePushdownStatusPage()
	{
	}
}
