using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class ProjectSummaryInfo
{
	internal const string OVERRIDE_EDITLINK = "OVERRIDE_EDITLINK";

	internal const string BreaklineToken = "<br/>";

	private const string DueDate = "DueDate";

	private const int PagingLimit = 4;

	private bool _isTimelineVisible = true;

	private SPList _primaryTaskList;

	private string _primaryTaskListUrl;

	private SPWeb _targetWeb;

	private bool _isCountDownCalculated;

	private string _countDownPanelTitleHtml;

	private string _countDownPanelDueInfoText;

	private string _countDownPanelMainDueDateText;

	private string _countDownPanelSecondaryDueDateText;

	private static int RECURRENCE_QUERY_THRESHOLD = 7;

	private static readonly string[] EventFieldsToQuery = new string[7] { "RecurrenceID", "EndDate", "EventType", "RecurrenceData", "TimeZone", "UID", "Duration" };

	private static readonly string[] FieldsToQuery = new string[4] { "Title", "AssignedTo", "ContentTypeId", "PercentComplete" };

	internal IList<ProjectSummaryPanelConfig> Panels { get; set; }

	public bool IsTimelineVisible
	{
		get
		{
			if (ShowTimeline)
			{
				return _isTimelineVisible;
			}
			return false;
		}
		private set
		{
			_isTimelineVisible = value;
		}
	}

	public bool ShowTimeline { get; set; }

	internal bool QueryTooBig { get; private set; }

	internal Guid PrimaryTaskListId { get; set; }

	internal string PrimaryTaskListUrl
	{
		get
		{
			return _primaryTaskListUrl;
		}
		set
		{
			if (!string.Equals(_primaryTaskListUrl, value, StringComparison.OrdinalIgnoreCase))
			{
				if (!string.IsNullOrEmpty(_primaryTaskListUrl))
				{
					PrimaryTaskListId = Guid.Empty;
					_primaryTaskList = null;
				}
				_primaryTaskListUrl = value;
			}
		}
	}

	public string AddOrEditTasksLink
	{
		get
		{
			string text = null;
			if (PrimaryTaskList != null && PrimaryTaskList.RootFolder != null && PrimaryTaskList.RootFolder.Exists)
			{
				text = PrimaryTaskList.RootFolder.Properties["OVERRIDE_EDITLINK"] as string;
			}
			if (string.IsNullOrEmpty(text))
			{
				return string.Format(CultureInfo.InvariantCulture, "{0}?{1}=True", new object[2]
				{
					PrimaryTaskList.RootFolder.ServerRelativeUrl,
					"ShowInGrid"
				});
			}
			return text;
		}
	}

	public string CountDownPanelTitleHtml => _countDownPanelTitleHtml;

	public string CountDownPanelDueInfoText => _countDownPanelDueInfoText;

	public string CountDownPanelMainDueDateText => _countDownPanelMainDueDateText;

	public string CountDownPanelSecondaryDueDateText => _countDownPanelSecondaryDueDateText;

	public bool IsCountDownWithMessage { get; private set; }

	public bool HideAddAndEditLinks { get; private set; }

	private string NewTaskListLink => SPUtility.ConcatUrls(SPUtility.GetWebLayoutsFolder(TargetWeb), string.Format(CultureInfo.InvariantCulture, "new.aspx?FeatureId={0}&ListTemplate={1}", new object[2]
	{
		ProjectSite.TaskListFeatureUid,
		171
	}));

	internal SPList PrimaryTaskList
	{
		get
		{
			RetrievePrimaryTaskList();
			return _primaryTaskList;
		}
	}

	internal SPWeb TargetWeb
	{
		get
		{
			if (_targetWeb == null && SPContext.Current != null && SPContext.Current.Web != null)
			{
				_targetWeb = SPContext.Current.Web;
			}
			return _targetWeb;
		}
		set
		{
			_targetWeb = value;
		}
	}

	internal string TimelineScript { get; private set; }

	public ProjectSummaryInfo()
	{
		IsTimelineVisible = (ShowTimeline = true);
	}

	private void RetrievePrimaryTaskList()
	{
		if (_primaryTaskList != null || TargetWeb == null)
		{
			return;
		}
		if (PrimaryTaskListId != Guid.Empty)
		{
			try
			{
				_primaryTaskList = TargetWeb.Lists[PrimaryTaskListId];
			}
			catch (ArgumentException)
			{
			}
			catch (SPException)
			{
			}
			if (_primaryTaskList != null)
			{
				_primaryTaskListUrl = _primaryTaskList.DefaultViewUrl;
			}
		}
		if (_primaryTaskList != null)
		{
			return;
		}
		if (!string.IsNullOrEmpty(PrimaryTaskListUrl))
		{
			try
			{
				_primaryTaskList = TargetWeb.GetList(SPUtility.ConcatUrls(TargetWeb.ServerRelativeUrl, PrimaryTaskListUrl));
				return;
			}
			catch (FileNotFoundException)
			{
				SearchNewPrimaryList();
				return;
			}
		}
		SearchNewPrimaryList();
	}

	private void SearchNewPrimaryList()
	{
		_primaryTaskList = ProjectSite.FindDefaultTaskList(TargetWeb);
		if (_primaryTaskList != null)
		{
			_primaryTaskListUrl = _primaryTaskList.DefaultViewUrl;
			PrimaryTaskListId = _primaryTaskList.ID;
		}
		else
		{
			_primaryTaskListUrl = null;
			PrimaryTaskListId = Guid.Empty;
		}
	}

	private void CalculateCountDown(IEnumerable<SPListItem> timelineItems, IEnumerable<SPListItem> primaryTaskListItems)
	{
		if (_isCountDownCalculated)
		{
			return;
		}
		ULS.SendTraceTag(2380118u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Calculating Project Summary Count Down");
		if (_primaryTaskList == null && PrimaryTaskList == null)
		{
			ULS.SendTraceTag(2380119u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "No primary task list found");
			_countDownPanelTitleHtml = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_NoTaskList), new object[2]
			{
				"<a href=\"" + NewTaskListLink + "\">",
				"</a>"
			});
			IsCountDownWithMessage = true;
			HideAddAndEditLinks = true;
		}
		else if (PrimaryTaskList.ItemCount == 0)
		{
			ULS.SendTraceTag(2405642u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The primary task list has no items");
			CountDownForNoTask();
		}
		else
		{
			ULS.SendTraceTag(2380121u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The primary task list has items");
			if (primaryTaskListItems.FirstOrDefault((SPListItem item) => ProjectSummaryPanelInfo.IsItemIncompleted(item)) == null)
			{
				ULS.SendTraceTag(2380122u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "All tasks on the primary task list are completed");
				_countDownPanelTitleHtml = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_AllTasksCompleted), new object[1] { "<br/>" });
				IsCountDownWithMessage = true;
			}
			else
			{
				ULS.SendTraceTag(2380123u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Some tasks on the primary task list are not completed");
				if (!TryCalculateCountDownWithList(timelineItems))
				{
					ULS.SendTraceTag(2405643u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Couldn't use timeline to find count down task. Using the whole primary list now");
					if (!TryCalculateCountDownWithList(primaryTaskListItems))
					{
						ULS.SendTraceTag(2405644u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Primary task list has no item with due date");
						CountDownForNoTask();
					}
				}
			}
		}
		_isCountDownCalculated = true;
	}

	private void CountDownForNoTask()
	{
		if (PrimaryTaskList.ReadOnlyUI || PrimaryTaskList.DoesUserHavePermissionsForUI(SPBasePermissions.AddListItems))
		{
			_countDownPanelTitleHtml = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_NoTasks), new object[3]
			{
				"<br/>",
				"<a href=\"" + AddOrEditTasksLink + "\">",
				"</a>"
			});
		}
		else
		{
			_countDownPanelTitleHtml = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_NoTasksNoPerms), new object[1] { "<br/>" });
		}
		IsCountDownWithMessage = true;
		HideAddAndEditLinks = true;
	}

	private bool TryCalculateCountDownWithList(IEnumerable<SPListItem> items)
	{
		bool flag = items == null || items.Count() == 0;
		SPListItem sPListItem = null;
		if (!flag)
		{
			sPListItem = GetCountDownTask(items);
			if (sPListItem == null)
			{
				ULS.SendTraceTag(2405646u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Could not find a task with due date");
				return false;
			}
			ULS.SendTraceTag(2380126u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The task {0} - '{1}' has been selected from the timeline to be on the countdown", sPListItem.ID, sPListItem.Title);
			_countDownPanelTitleHtml = string.Format(CultureInfo.InvariantCulture, "<a class='ms-listlink' href=\"{0}?ID={1}\" title=\"{2}\">{2}</a>", new object[3]
			{
				sPListItem.ParentList.DefaultDisplayFormUrl,
				sPListItem.ID,
				SPHttpUtility.HtmlEncode(sPListItem.Title)
			});
			TimeSpan timeSpan = ((DateTime?)sPListItem["DueDate"]).Value.Date.Subtract(ProjectSite.SharePointToday);
			int num = 0;
			num = checked((!(timeSpan.TotalDays > 0.0)) ? ((int)Math.Ceiling(timeSpan.TotalDays)) : ((int)Math.Floor(timeSpan.TotalDays)));
			ULS.SendTraceTag(2380127u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "The task {0} - '{1}' is {2} days from now", sPListItem.ID, sPListItem.Title, num);
			if (num == 0)
			{
				_countDownPanelDueInfoText = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_ProjectDue);
				_countDownPanelMainDueDateText = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_DueNow);
			}
			else
			{
				if (num < 0)
				{
					_countDownPanelDueInfoText = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_ProjectDue);
					_countDownPanelSecondaryDueDateText = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_DueXDaysAgo);
				}
				else
				{
					_countDownPanelDueInfoText = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_ProjectDueIn);
					_countDownPanelSecondaryDueDateText = StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_DueXDays);
				}
				_countDownPanelMainDueDateText = ((Math.Abs(num) >= 1000) ? StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_999Plus) : Math.Abs(num).ToString(CultureInfo.CurrentCulture));
			}
			return true;
		}
		ULS.SendTraceTag(2405645u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "List has no items");
		return false;
	}

	private static SPListItem GetCountDownTask(IEnumerable<SPListItem> timelineItems)
	{
		DateTime now = ProjectSite.SharePointToday;
		SPListItem lastTaskWithDueDate = null;
		SPListItem sPListItem = null;
		IEnumerable<SPListItem> source = timelineItems.Where((SPListItem item) => item.Fields.ContainsField("DueDate") && ((DateTime?)item["DueDate"]).HasValue);
		IOrderedEnumerable<SPListItem> source2 = source.OrderBy((SPListItem item) => (DateTime?)item["DueDate"]);
		source2.FirstOrDefault(delegate(SPListItem item)
		{
			lastTaskWithDueDate = item;
			return ((DateTime?)item["DueDate"]).Value > now;
		});
		return sPListItem ?? lastTaskWithDueDate;
	}

	internal IEnumerable<ProjectSummaryPanelInfo> GetAllActivePanelsInfo(TimelineControl timeline, string baseId = null)
	{
		ProjectSummaryPanelInfo[] array = (from panel in Panels
			where panel.Enabled
			select ProjectSummaryPanelInfo.Create(this, panel, baseId)).ToArray();
		RetrievePrimaryTaskList();
		HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		if (!string.IsNullOrEmpty(PrimaryTaskListUrl))
		{
			hashSet.Add(PrimaryTaskListUrl);
		}
		ProjectSummaryPanelInfo[] array2 = array;
		foreach (ProjectSummaryPanelInfo projectSummaryPanelInfo in array2)
		{
			if (projectSummaryPanelInfo.ListUrls == null)
			{
				continue;
			}
			string[] listUrls = projectSummaryPanelInfo.ListUrls;
			foreach (string item in listUrls)
			{
				if (!hashSet.Contains(item))
				{
					hashSet.Add(item);
				}
			}
		}
		QueryTooBig = false;
		Dictionary<string, IEnumerable<SPListItem>> dictionary = new Dictionary<string, IEnumerable<SPListItem>>();
		checked
		{
			foreach (string item2 in hashSet)
			{
				SPList sPList;
				if (item2 == PrimaryTaskListUrl)
				{
					sPList = _primaryTaskList;
				}
				else
				{
					try
					{
						sPList = TargetWeb.GetList(SPUtility.ConcatUrls(TargetWeb.ServerRelativeUrl, item2));
					}
					catch (FileNotFoundException)
					{
						sPList = null;
					}
				}
				if (sPList == null)
				{
					continue;
				}
				SPQuery sPQuery = new SPQuery();
				int num3 = 1;
				do
				{
					if (sPList.BaseTemplate != SPListTemplateType.Events)
					{
						sPQuery.ViewFields = GetQueryFieldsXmlForList(sPList, (item2 == PrimaryTaskListUrl) ? timeline.QueryFields : new string[0]);
					}
					else
					{
						sPQuery.ViewFields = GetQueryFieldsXmlForList(sPList, EventFieldsToQuery);
						DateTime utcNow = DateTime.UtcNow;
						if (utcNow.AddDays(RECURRENCE_QUERY_THRESHOLD).Month > utcNow.Month)
						{
							sPQuery.CalendarDate = new DateTime(utcNow.Year, utcNow.Month + 1, 1);
						}
						else
						{
							sPQuery.CalendarDate = utcNow;
						}
						sPQuery.ExpandRecurrence = true;
						sPQuery.Query = "\r\n                        <Where>\r\n                            <DateRangesOverlap>\r\n                                <FieldRef Name=\"EventDate\" />\r\n                                <FieldRef Name=\"EndDate\" />\r\n                                <FieldRef Name=\"RecurrenceID\" />\r\n                                <Value Type=\"DateTime\">\r\n                                    <Month/>\r\n                                </Value>\r\n                            </DateRangesOverlap>\r\n                         </Where>";
					}
					sPQuery.RowLimit = SPWebApplication.Context.MaxItemsPerThrottledOperation;
					sPQuery.ExpandUserField = true;
					SPListItemCollection items = sPList.GetItems(sPQuery);
					IEnumerable<SPListItem> value = (dictionary[item2] = ((!dictionary.TryGetValue(item2, out value)) ? items.OfType<SPListItem>().ToArray() : value.Concat(items.OfType<SPListItem>()).ToArray()));
					sPQuery.ListItemCollectionPosition = items.ListItemCollectionPosition;
					num3++;
				}
				while (sPQuery.ListItemCollectionPosition != null && num3 <= 4);
			}
			IEnumerable<SPListItem> enumerable2 = null;
			if (_primaryTaskList != null)
			{
				enumerable2 = dictionary[PrimaryTaskListUrl];
			}
			IEnumerable<SPListItem> timelineItems = null;
			if (timeline != null && IsTimelineVisible && _primaryTaskList != null)
			{
				string text = null;
				text = GetTimelineSelectedView(out var _);
				timeline.SetExternalListItems(enumerable2, PrimaryTaskList.RootFolder);
				int timelineRenderHeight = 0;
				GenerateTimelineScript(timeline, text, ref timelineRenderHeight);
				timelineItems = timeline.TimelineItems;
				SetTimelineVisibility(timelineItems, enumerable2);
			}
			else if (_primaryTaskList == null)
			{
				IsTimelineVisible = false;
				TimelineScript = null;
			}
			LoadPanelsItems(array, dictionary, timelineItems);
			CalculateCountDown(timelineItems, enumerable2);
			return array;
		}
	}

	private void SetTimelineVisibility(IEnumerable<SPListItem> timelineItems, IEnumerable<SPListItem> taskListItems)
	{
		if ((timelineItems == null || !timelineItems.Any()) && taskListItems.Any((SPListItem item) => item.Fields.ContainsField("DueDate") && item["DueDate"] != null))
		{
			IsTimelineVisible = false;
			TimelineScript = null;
		}
	}

	private void LoadPanelsItems(ProjectSummaryPanelInfo[] result, Dictionary<string, IEnumerable<SPListItem>> returnedItems, IEnumerable<SPListItem> timelineItems)
	{
		foreach (ProjectSummaryPanelInfo projectSummaryPanelInfo in result)
		{
			if (projectSummaryPanelInfo.ListUrls != null)
			{
				string[] listUrls = projectSummaryPanelInfo.ListUrls;
				foreach (string key in listUrls)
				{
					if (returnedItems.TryGetValue(key, out var value))
					{
						projectSummaryPanelInfo.LoadItems(value);
					}
				}
			}
			if (_primaryTaskList != null)
			{
				if (timelineItems == null)
				{
					projectSummaryPanelInfo.LoadItems(returnedItems[PrimaryTaskListUrl]);
				}
				else
				{
					projectSummaryPanelInfo.LoadItems(returnedItems[PrimaryTaskListUrl].Where((SPListItem item) => !timelineItems.Contains(item)));
				}
			}
			projectSummaryPanelInfo.ProcessItems();
		}
	}

	private void GenerateTimelineScript(TimelineControl timeline, string selectedView, ref int timelineRenderHeight)
	{
		TimelineScript = timeline.GenerateStandardListDatasource(PrimaryTaskList.ID.ToString(null, CultureInfo.InvariantCulture), selectedView, ref timelineRenderHeight);
	}

	private string GetTimelineSelectedView(out SPFolder rootFolder)
	{
		string text = null;
		rootFolder = PrimaryTaskList.RootFolder;
		if (rootFolder != null && rootFolder.Exists)
		{
			text = rootFolder.GetProperty(SPTimelineWebPart.PropertyNameForSelectedView) as string;
		}
		if (string.IsNullOrEmpty(text))
		{
			text = "null";
		}
		return text;
	}

	private static string GetQueryFieldsXmlForList(SPList list, IEnumerable<string> extraFields)
	{
		IEnumerable<string> source = FieldsToQuery.Concat(ProjectSummaryPanelInfo.SupportedDateFields).Concat(extraFields);
		IEnumerable<string> source2 = source.Where((string field) => list.Fields.ContainsField(field));
		return string.Concat(source2.Select((string field) => string.Format(CultureInfo.InvariantCulture, "<FieldRef Name=\"{0}\"/>", new object[1] { field })));
	}
}
