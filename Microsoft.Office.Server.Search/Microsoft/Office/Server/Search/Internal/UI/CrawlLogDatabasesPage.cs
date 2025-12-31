using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class CrawlLogDatabasesPage : CrawlLogPageBase
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected Literal StatusMessageLiteral;

	protected Literal ErrorsLiteral;

	protected Literal EstimateLiteral;

	protected Literal ActionLiteral;

	protected InputFormButtonSection ControlsSection;

	protected InputFormButtonAtBottom OKButton;

	protected InputFormButtonAtBottom CancelButton;

	internal Dictionary<Guid, CrawlDatabaseInfo> currentCrawlDatabases;

	internal Dictionary<Guid, CrawlDatabaseInfo> proposedCrawlDatabases;

	public static string PageUrl => "CrawlLogDatabases.aspx";

	protected override void OnLoad(EventArgs e)
	{
		SetActiveToolbar(CrawlLogPageType.DatabasesPage);
		pageTitle.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_Title), new object[1] { base.CurrentSearchApplication.Name }));
		pageHeader.Text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_Title), new object[1] { base.CurrentSearchApplication.Name }));
		defaultSortExpression = $"{CrawlLog.Strings.CrawlDBName} {CrawlLog.Strings.SortOrder_Ascending}";
		emptyDataText = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesGridview_EmptyDataText));
		crawlLogGridView.Visible = true;
		base.OnLoad(e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (base.IsPostBack)
		{
			return;
		}
		StatusMessageLiteral.Text = string.Empty;
		ErrorsLiteral.Text = string.Empty;
		EstimateLiteral.Text = string.Empty;
		ActionLiteral.Text = string.Empty;
		ControlsSection.Visible = false;
		if (Microsoft.Office.Server.Search.Query.UserVerification.IsAdminWithReadOnlyAccess(base.CurrentSearchApplication))
		{
			return;
		}
		proposedCrawlDatabases = new Dictionary<Guid, CrawlDatabaseInfo>();
		IDictionary<int, CrawlDatabasePartitionInfo> dictionary = new Dictionary<int, CrawlDatabasePartitionInfo>();
		foreach (CrawlDatabaseInfo value in currentCrawlDatabases.Values)
		{
			CrawlDatabaseInfo crawlDatabaseInfo = value.Clone();
			proposedCrawlDatabases.Add(crawlDatabaseInfo.ID, crawlDatabaseInfo);
			foreach (CrawlDatabasePartitionInfo partition in crawlDatabaseInfo.Partitions)
			{
				if (!dictionary.ContainsKey(partition.ID))
				{
					dictionary.Add(partition.ID, partition);
				}
			}
		}
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(base.CurrentSearchApplication);
		PartitionChangeType changeType = partitionChangeController.GetChangeType();
		if (changeType != PartitionChangeType.None && changeType != PartitionChangeType.Move)
		{
			return;
		}
		if (changeType == PartitionChangeType.Move)
		{
			Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor partitionMoveStateAccessor = new Microsoft.Office.Server.Search.Administration.PartitionMoveStateAccessor(base.CurrentSearchApplication);
			List<Microsoft.Office.Server.Search.Administration.PartitionMove> partitionMoveStates = partitionMoveStateAccessor.GetPartitionMoveStates();
			switch ((Microsoft.Office.Server.Search.Administration.PartitionMoveJobState)partitionChangeController.GetChangeState(PartitionChangeType.Move))
			{
			case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForJob:
				StatusMessageLiteral.Visible = true;
				StatusMessageLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_StatusMessage_Waiting);
				break;
			case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Executing:
			{
				int num3 = 0;
				int num4 = 0;
				TimeSpan timeSpan2 = new TimeSpan(0L);
				StringBuilder stringBuilder2 = new StringBuilder();
				foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item in partitionMoveStates)
				{
					num4 += item.DocumentCount;
					num3 += item.CurrentWorkItemStatus.PercentProgress * item.DocumentCount / 100;
					timeSpan2 = timeSpan2.Add(item.CurrentWorkItemStatus.TimeToCompletion);
					if (item.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Failed)
					{
						stringBuilder2.AppendLine(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_RetryErrorMessage), item.DocumentCount, item.CurrentWorkItemStatus.Message));
					}
				}
				StatusMessageLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_StatusMessage_Executing);
				ErrorsLiteral.Text = string.Empty;
				if (stringBuilder2.Length > 0)
				{
					ErrorsLiteral.Text = stringBuilder2.ToString();
				}
				string arg3 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_CurrentRebalanceStatus), (int)((double)num3 / (double)num4 * 100.0), num3, num4);
				string arg4 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_CurrentExecutionEstimate), timeSpan2.ToString("g", CultureInfo.CurrentUICulture));
				EstimateLiteral.Text = $"{arg3} {arg4}";
				ActionLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_ActionMessage_ClickCancelToStop);
				ControlsSection.Visible = true;
				OKButton.Visible = false;
				CancelButton.Visible = true;
				CancelButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_ButtonText_Stop);
				break;
			}
			case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.Stopping:
			{
				int num = 0;
				int num2 = 0;
				TimeSpan timeSpan = new TimeSpan(0L);
				StringBuilder stringBuilder = new StringBuilder();
				foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item2 in partitionMoveStates)
				{
					if (item2.Location != Microsoft.Office.Server.Search.Administration.PartitionLocation.Source || item2.CurrentWorkItemStatus.State != Microsoft.Office.Server.Search.Administration.WorkItemState.Complete || item2.CurrentWorkItemType != Microsoft.Office.Server.Search.Administration.WorkItemType.None)
					{
						num2 += item2.DocumentCount;
						num += item2.CurrentWorkItemStatus.PercentProgress * item2.DocumentCount / 100;
						timeSpan.Add(item2.CurrentWorkItemStatus.TimeToCompletion);
						if (item2.CurrentWorkItemStatus.State == Microsoft.Office.Server.Search.Administration.WorkItemState.Failed)
						{
							stringBuilder.AppendLine(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_RetryErrorMessage), item2.DocumentCount, item2.CurrentWorkItemStatus.Message));
						}
					}
				}
				StatusMessageLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_StatusMessage_Cancelling);
				ErrorsLiteral.Text = string.Empty;
				if (stringBuilder.Length > 0)
				{
					ErrorsLiteral.Text = stringBuilder.ToString();
				}
				string arg = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_CurrentRebalanceStatus), num / num2 * 100, num, num2);
				string arg2 = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_CurrentStoppingEstimate), timeSpan.ToString("g", CultureInfo.CurrentUICulture));
				EstimateLiteral.Text = $"{arg} {arg2}";
				ActionLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_ActionMessage_CurrentlyCancelling);
				break;
			}
			case Microsoft.Office.Server.Search.Administration.PartitionMoveJobState.WaitingForDeleteJob:
				break;
			}
			return;
		}
		Microsoft.Office.Server.Search.Administration.RebalancerConfiguration config = Microsoft.Office.Server.Search.Administration.RebalancerConfiguration.ReadFromRegistry(base.CurrentSearchApplication);
		Microsoft.Office.Server.Search.Administration.Rebalancer rebalancer = new Microsoft.Office.Server.Search.Administration.Rebalancer(base.CurrentSearchApplication, config);
		List<CrawlDatabaseInfo> crawlDatabases = new List<CrawlDatabaseInfo>(currentCrawlDatabases.Values);
		if (!rebalancer.CrawlStoresAreUnbalanced(crawlDatabases))
		{
			return;
		}
		List<CrawlDatabaseInfo> crawlDatabases2 = new List<CrawlDatabaseInfo>(proposedCrawlDatabases.Values);
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = rebalancer.Rebalance(crawlDatabases2);
		if (list.Count == 0)
		{
			return;
		}
		StatusMessageLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_StatusMessage_CrawlStoresUnbalanced);
		TimeSpan timeSpan3 = new TimeSpan(0L);
		int num5 = 0;
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove item3 in list)
		{
			timeSpan3 += item3.CurrentWorkItemStatus.TimeToCompletion;
			num5 += item3.DocumentCount;
		}
		EstimateLiteral.Text = string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_FormatString_ProposedEstimate), num5, timeSpan3.ToString("g"));
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsTopologyChangeInProgress(base.CurrentSearchApplication))
		{
			ActionLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_ActionMessage_TopologyChangeInProgress);
			return;
		}
		ActionLiteral.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_ActionMessage_ClickRebalanceToStart);
		ControlsSection.Visible = true;
		OKButton.Visible = true;
		OKButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.CrawlLog_DatabasesPage_ButtonText_Rebalance);
		CancelButton.Visible = false;
	}

	protected override void InitializeGridView(bool isPostBack)
	{
		SetSPGridViewProperties();
		if (!isPostBack)
		{
			DataTable dataTable = GetDataTable();
			DataView defaultView = dataTable.DefaultView;
			if (defaultView.Count > 0)
			{
				defaultView.Sort = GetSortExpression();
			}
			if (defaultView.Count > 0)
			{
				defaultView.Sort = GetSortExpression();
			}
			crawlLogGridView.DataSource = defaultView;
			crawlLogGridView.DataBind();
			crawlLogGridView.DataBoundHasBeenRaised = true;
			if (PagingToolBar != null && Pager != null)
			{
				Pager.Visible = crawlLogGridView != null && (crawlLogGridView.PageIndex > 0 || crawlLogGridView.PageIndex < crawlLogGridView.PageCount - 1);
			}
			if (PagingToolBar1 != null && Pager1 != null)
			{
				Pager1.Visible = crawlLogGridView != null && (crawlLogGridView.PageIndex > 0 || crawlLogGridView.PageIndex < crawlLogGridView.PageCount - 1);
			}
		}
	}

	protected override DataTable GetDataTable()
	{
		Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor crawlDatabaseInfoAccessor = new Microsoft.Office.Server.Search.Administration.CrawlDatabaseInfoAccessor(base.CurrentSearchApplication);
		currentCrawlDatabases = crawlDatabaseInfoAccessor.GetCrawlDatabaseInfo();
		DataTable dataTable = new DataTable();
		dataTable.Locale = CultureInfo.InvariantCulture;
		dataTable.Columns.Add(new DataColumn("CrawlDBName", typeof(string)));
		dataTable.Columns.Add(new DataColumn("DocumentCount", typeof(int)));
		foreach (CrawlDatabaseInfo value in currentCrawlDatabases.Values)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["CrawlDBName"] = value.Name;
			dataRow["DocumentCount"] = value.DocumentCount;
			dataTable.Rows.Add(dataRow);
		}
		return dataTable;
	}

	protected override void SetSPGridViewProperties()
	{
		crawlLogGridView.AllowGrouping = false;
		crawlLogGridView.AllowSorting = true;
		crawlLogGridView.AutoGenerateColumns = false;
		crawlLogGridView.EnableViewState = false;
		crawlLogGridView.PageIndexChanging += base.PageIndexChanging;
		crawlLogGridView.PagerSettings.Mode = PagerButtons.Numeric;
		crawlLogGridView.PagerSettings.PageButtonCount = 10;
		crawlLogGridView.Sorting += base.SortGridView;
	}

	protected void OnClickRedistribute(object sender, EventArgs e)
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(base.CurrentSearchApplication);
		if (!partitionChangeController.RegisterPartitionChange(PartitionChangeType.Move, 0, out var failureMessage).HasValue)
		{
			ActionLiteral.Text = SPHttpUtility.HtmlEncode(failureMessage);
		}
		else
		{
			SPUtility.Redirect(FormatPageUrlWithSSAId("CrawlLogDatabases.aspx"), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		Microsoft.Office.Server.Search.Administration.PartitionChangeController partitionChangeController = new Microsoft.Office.Server.Search.Administration.PartitionChangeController(base.CurrentSearchApplication);
		partitionChangeController.SetChangeState(PartitionChangeType.Move, 3);
		SPUtility.Redirect(FormatPageUrlWithSSAId("CrawlLogDatabases.aspx"), SPRedirectFlags.Static | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}
}
