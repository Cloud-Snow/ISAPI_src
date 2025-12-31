using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents the status of the job that is currently running. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LongRunningOperationStatus
{
	internal const string JobIdParameterName = "JobId";

	private const int MinElapsedForTimeOut = 30;

	private const int ElapsedForPurging = 2;

	internal const string MaxHistoryAgeName = "MaxLROAge";

	internal const int GetAllJobsLimit = 500;

	private const string CreatedName = "Created";

	private const string ModifiedName = "Modified";

	private string title;

	private int internalId;

	private Guid previousJobId;

	private Guid originalJobId;

	private string retryInformation;

	private bool userCanCancel;

	private bool requestCancel;

	private Guid jobId = Guid.Empty;

	private string userId;

	private LongRunningOperationJob.OperationStatus status = LongRunningOperationJob.OperationStatus.NotStarted;

	private string waitMessage;

	private string errorsEncountered;

	private string successesEncountered;

	private string statusDescription;

	private string navigateWhenDoneUrl;

	private string retryNavigateUrl;

	private int totalOperationsToBePerformed;

	private int operationsPerformed;

	private LongRunningOperationJob.OperationType typeOfOperation = LongRunningOperationJob.OperationType.Generic;

	private bool redirectWhenFinished;

	private string gearsImageUrl;

	private DateTime timeStarted = DateTime.MinValue;

	private DateTime timeLastUpdated = DateTime.MinValue;

	/// <summary>Returns the name of the long-running operation that was initiated.</summary>
	public string Title
	{
		get
		{
			return title;
		}
		internal set
		{
			title = value;
		}
	}

	internal int InternalId => internalId;

	/// <summary>Gets the ID of the job that ran previously and failed.</summary>
	public Guid PreviousJobId
	{
		get
		{
			return previousJobId;
		}
		internal set
		{
			previousJobId = value;
		}
	}

	/// <summary>Gets the original identifier (ID) of the job that was retried. </summary>
	public Guid OriginalJobId
	{
		get
		{
			return originalJobId;
		}
		internal set
		{
			originalJobId = value;
		}
	}

	/// <summary>Gets information about the failure of a job to be used in a retry operation.</summary>
	/// <returns>A string that contains the retry information.</returns>
	public string RetryInformation
	{
		get
		{
			return retryInformation;
		}
		internal set
		{
			retryInformation = value;
		}
	}

	/// <summary>Gets a value that indicates if the user can cancel the job that is currently running.</summary>
	public bool UserCanCancel
	{
		get
		{
			return userCanCancel;
		}
		internal set
		{
			userCanCancel = value;
		}
	}

	/// <summary>Gets whether the user requested that the job be canceled.</summary>
	public bool UserRequestedCancel => requestCancel;

	/// <summary>Gets whether the job currently running is active.</summary>
	public bool IsActive
	{
		get
		{
			if (JobId != Guid.Empty && Status == LongRunningOperationJob.OperationStatus.Running)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the ID of the job that is currently running.</summary>
	public Guid JobId => jobId;

	/// <summary>Gets the name of the user who initiated this job.</summary>
	public string UserId
	{
		get
		{
			return userId;
		}
		internal set
		{
			userId = value;
		}
	}

	/// <summary>Gets the job status.</summary>
	public LongRunningOperationJob.OperationStatus Status
	{
		get
		{
			return status;
		}
		internal set
		{
			status = value;
		}
	}

	/// <summary>Gets the job status as a string.</summary>
	public string StatusAsString
	{
		get
		{
			switch (status)
			{
			case LongRunningOperationJob.OperationStatus.Failed:
				return Resources.GetString("LongRunningOperStatusFailedText");
			case LongRunningOperationJob.OperationStatus.NotStarted:
				return Resources.GetString("LongRunningOperStatusNotStartedText");
			case LongRunningOperationJob.OperationStatus.Running:
				if (HasTimedOut)
				{
					return Resources.GetString("LongRunningOperStatusTimedOutText");
				}
				return Resources.GetString("LongRunningOperStatusRunningText");
			case LongRunningOperationJob.OperationStatus.Successful:
				return Resources.GetString("LongRunningOperStatusSuccessfulText");
			default:
				return null;
			}
		}
	}

	/// <summary>Gets the wait message displayed to the user.</summary>
	public string WaitMessage
	{
		get
		{
			return waitMessage;
		}
		internal set
		{
			waitMessage = value;
		}
	}

	/// <summary>Gets an XML string that contains a list of all errors encountered. </summary>
	public string ErrorsEncountered
	{
		get
		{
			return "<errors>" + errorsEncountered + "</errors>";
		}
		internal set
		{
			errorsEncountered = value;
		}
	}

	/// <summary>Gets the list of success events that were encountered during this operation.</summary>
	public string SuccessesEncountered
	{
		get
		{
			return "<successes>" + successesEncountered + "</successes>";
		}
		internal set
		{
			successesEncountered = value;
		}
	}

	/// <summary>Gets the description of job status. </summary>
	/// <returns>A string that contains the description of job status.</returns>
	public string StatusDescription
	{
		get
		{
			return statusDescription;
		}
		internal set
		{
			statusDescription = value;
		}
	}

	/// <summary>Gets the URL to navigate to after the job completes successfully.</summary>
	public string NavigateWhenDoneUrl
	{
		get
		{
			return navigateWhenDoneUrl;
		}
		internal set
		{
			navigateWhenDoneUrl = value;
		}
	}

	/// <summary>Gets the URL to navigate to if a failure occurs.</summary>
	public string RetryNavigateUrl
	{
		get
		{
			return retryNavigateUrl;
		}
		internal set
		{
			retryNavigateUrl = value;
		}
	}

	/// <summary>Gets a value that represents the total number of operations that can be performed. </summary>
	/// <returns>An int that specifies the number of operations to be attempted. For example, if x of y operations can be performed, this value is y, or the total number of operations.</returns>
	public int TotalOperationsToBePerformed
	{
		get
		{
			return totalOperationsToBePerformed;
		}
		internal set
		{
			totalOperationsToBePerformed = value;
		}
	}

	/// <summary>Gets a value that represents the total number of operations that can be performed. </summary>
	/// <returns>An int that represents the total number of operations that can be performed. For example, if x of y operations can be performed, this value is y, or the total number of operations. </returns>
	public int OperationsPerformed
	{
		get
		{
			return operationsPerformed;
		}
		internal set
		{
			operationsPerformed = value;
		}
	}

	/// <summary>Gets or sets the type of operation (move, copy, delete, spawn, or generic), for easy retrieval.</summary>
	public LongRunningOperationJob.OperationType TypeOfOperation
	{
		get
		{
			return typeOfOperation;
		}
		set
		{
			typeOfOperation = value;
		}
	}

	/// <summary>Gets a value that indicates whether to redirect to a different page when the job is finished.</summary>
	/// <returns>true to redirect to the specified URL when the task is finished; otherwise, false.</returns>
	public bool RedirectWhenFinished
	{
		get
		{
			return redirectWhenFinished;
		}
		internal set
		{
			redirectWhenFinished = value;
		}
	}

	/// <summary>Gets the image to use on the progress page.</summary>
	public string GearsImageUrl
	{
		get
		{
			return gearsImageUrl;
		}
		internal set
		{
			gearsImageUrl = value;
		}
	}

	/// <summary>Gets the time, in Coordinated Universal Time (UTC) format, when this long-running operation started.</summary>
	public DateTime Started => timeStarted;

	/// <summary>Gets the time, in Coordinated Universal Time (UTC) format, when the status of this long-running operation was last updated.</summary>
	public DateTime LastUpdated => timeLastUpdated;

	/// <summary>Gets  whether this job has timed out.</summary>
	public bool HasTimedOut
	{
		get
		{
			TimeSpan timeSpan = DateTime.UtcNow.Subtract(LastUpdated);
			if (timeSpan.TotalMinutes > 30.0)
			{
				ULS.SendTraceTag(830039920u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "longrunningoperation: item {0} timed out with {1} minutes (full timespan {2}) since last update, started {3}, last updated {4}", jobId.ToString(), timeSpan.TotalMinutes, timeSpan.ToString(), timeStarted.ToString(), timeLastUpdated.ToString());
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets a value that indicates whether or not a job should be purged.</summary>
	/// <returns>true if the job should be purged; otherwise, false.</returns>
	public bool ShouldBePurged
	{
		get
		{
			if (DateTime.UtcNow.Subtract(LastUpdated).Days >= 2)
			{
				return true;
			}
			return false;
		}
	}

	private LongRunningOperationStatus()
	{
	}

	private static int TryGetInt(object o, int defaultVal)
	{
		if (o == null)
		{
			return defaultVal;
		}
		return (int)o;
	}

	private static string GetTrimmedUrl(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return url;
		}
		string text = url;
		if ((long)url.Length > 2047L)
		{
			int length = text.Length;
			while ((long)length > 2047L)
			{
				int num = ((text.LastIndexOf("&", StringComparison.OrdinalIgnoreCase) < 0) ? text.IndexOf("?", StringComparison.OrdinalIgnoreCase) : text.LastIndexOf("&", StringComparison.OrdinalIgnoreCase));
				if (num < 0)
				{
					ULS.SendTraceTag(913799538u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "Url Too Long {0}", url);
					throw new UriFormatException();
				}
				text = text.Remove(num, checked(length - num));
				length = text.Length;
			}
		}
		return text;
	}

	private static bool TryGetBool(object o, bool defaultVal)
	{
		if (o == null)
		{
			return defaultVal;
		}
		return (bool)o;
	}

	private static Guid TryGetGuid(object o)
	{
		if (o == null)
		{
			return Guid.Empty;
		}
		return new Guid(o.ToString());
	}

	private void InitializeFromListItem(SPListItem item)
	{
		jobId = item.UniqueId;
		userId = item["User Name"] as string;
		status = (LongRunningOperationJob.OperationStatus)Enum.Parse(typeof(LongRunningOperationJob.OperationStatus), item["Status"] as string, ignoreCase: true);
		if (!string.IsNullOrEmpty(item["Type Of Job"] as string))
		{
			typeOfOperation = (LongRunningOperationJob.OperationType)Enum.Parse(typeof(LongRunningOperationJob.OperationType), item["Type Of Job"] as string, ignoreCase: true);
		}
		waitMessage = item["Wait Message"] as string;
		statusDescription = item["Status Description"] as string;
		navigateWhenDoneUrl = item["Url to Navigate To"] as string;
		retryNavigateUrl = item["Url to Retry"] as string;
		totalOperationsToBePerformed = TryGetInt(item["Total number of Operations"], 0);
		operationsPerformed = TryGetInt(item["Operations Performed"], 0);
		timeStarted = (DateTime)item["Created"];
		timeLastUpdated = item.Web.RegionalSettings.TimeZone.LocalTimeToUTC((DateTime)item["Modified"]);
		errorsEncountered = item["Errors Encountered"] as string;
		successesEncountered = item["Sucesses Encountered"] as string;
		userCanCancel = TryGetBool(item["User Can Cancel"], defaultVal: false);
		redirectWhenFinished = TryGetBool(item["Redirect When Finished"], defaultVal: false);
		gearsImageUrl = item["Gears Image"] as string;
		previousJobId = TryGetGuid(item["Previous JobId"]);
		originalJobId = TryGetGuid(item["Original JobId"]);
		retryInformation = item["Retry Information"] as string;
		internalId = item.ID;
		title = item.Title;
	}

	private LongRunningOperationStatus(SPListItem item)
	{
		InitializeFromListItem(item);
	}

	private LongRunningOperationStatus(Guid jobId, SPSite site)
	{
		LongRunningOperationStatus longRunningOperationStatus = this;
		bool currentUserHasRights = false;
		string siteUrl = site.Url;
		string currentUserID = site.RootWeb.CurrentUser.ID.ToString(CultureInfo.InvariantCulture);
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteUrl);
			using SPWeb web = sPSite.RootWeb;
			SPList listByUrl2 = Store.GetListByUrl(web, "Long Running Operation Status");
			SPListItem itemByUniqueId2 = listByUrl2.GetItemByUniqueId(jobId);
			if (itemByUniqueId2 == null)
			{
				throw new ArgumentException(Resources.GetString("LongRunningOperInvalidId"));
			}
			longRunningOperationStatus.InitializeFromListItem(itemByUniqueId2);
			if (longRunningOperationStatus.userId.Equals(currentUserID, StringComparison.OrdinalIgnoreCase))
			{
				currentUserHasRights = true;
			}
		});
		if (currentUserHasRights)
		{
			return;
		}
		SPList listByUrl = Store.GetListByUrl(site.RootWeb, "Long Running Operation Status");
		if (listByUrl != null)
		{
			SPListItem itemByUniqueId = listByUrl.GetItemByUniqueId(jobId);
			if (itemByUniqueId == null)
			{
				throw new ArgumentException(Resources.GetString("LongRunningOperInvalidId"));
			}
			InitializeFromListItem(itemByUniqueId);
		}
	}

	/// <summary>Requests cancellation of the job that is currently running. </summary>
	public void RequestCancel()
	{
		if (userCanCancel)
		{
			requestCancel = true;
		}
	}

	internal void Update(SPSite site)
	{
		CommonUtilities.RunWithElevatedSiteAndWebEx(site, site.RootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite editSite, SPWeb editWeb, bool newSite)
		{
			try
			{
				timeLastUpdated = DateTime.UtcNow;
				SPList listByUrl = Store.GetListByUrl(editWeb, "Long Running Operation Status");
				SPListItem itemByUniqueId = listByUrl.GetItemByUniqueId(jobId);
				itemByUniqueId["User Name"] = userId;
				itemByUniqueId["Status"] = Enum.GetName(typeof(LongRunningOperationJob.OperationStatus), status);
				itemByUniqueId["Wait Message"] = waitMessage;
				itemByUniqueId["Status Description"] = statusDescription;
				itemByUniqueId["Url to Navigate To"] = GetTrimmedUrl(navigateWhenDoneUrl);
				itemByUniqueId["Url to Retry"] = retryNavigateUrl;
				itemByUniqueId["Total number of Operations"] = totalOperationsToBePerformed;
				itemByUniqueId["Operations Performed"] = operationsPerformed;
				itemByUniqueId["Errors Encountered"] = errorsEncountered;
				itemByUniqueId["User Can Cancel"] = userCanCancel;
				itemByUniqueId["Redirect When Finished"] = redirectWhenFinished;
				itemByUniqueId["Gears Image"] = gearsImageUrl;
				itemByUniqueId["Sucesses Encountered"] = successesEncountered;
				itemByUniqueId["Retry Information"] = retryInformation;
				itemByUniqueId["Type Of Job"] = Enum.GetName(typeof(LongRunningOperationJob.OperationType), typeOfOperation);
				itemByUniqueId["Title"] = title;
				if (previousJobId != Guid.Empty)
				{
					itemByUniqueId["Previous JobId"] = previousJobId;
					itemByUniqueId["Original JobId"] = originalJobId;
				}
				if (requestCancel)
				{
					itemByUniqueId["User Requested Cancel"] = true;
				}
				itemByUniqueId.Update();
				SPList sPList = editWeb.Lists[listByUrl.ID];
				requestCancel = TryGetBool(sPList.GetItemByUniqueId(jobId)["User Requested Cancel"], defaultVal: false);
			}
			catch (Exception ex)
			{
				throw ex;
			}
		});
	}

	/// <summary>Removes status information about this job from the database.</summary>
	/// <param name="site">SPSite object of the current site.</param>
	public void Remove(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		SPWeb sPWeb = null;
		sPWeb = site.RootWeb;
		SPList listByUrl = Store.GetListByUrl(sPWeb, "Long Running Operation Status");
		if (listByUrl != null)
		{
			SPListItem itemByUniqueId = listByUrl.GetItemByUniqueId(jobId);
			if (itemByUniqueId != null)
			{
				itemByUniqueId.Delete();
				itemByUniqueId.Update();
			}
		}
	}

	/// <summary>Instantiates a new LongRunningOperationStatus list and populates it with the most current status information.</summary>
	/// <returns>A reference to a LongRunningOperationStatus with the most current status.</returns>
	/// <param name="site">
	///   <see cref="T:Microsoft.SharePoint.SPSite" /> object of the current site.</param>
	/// <param name="jobId">Specifies the identifier (ID) of the job to retrieve status information about.</param>
	public static LongRunningOperationStatus GetJob(SPSite site, Guid jobId)
	{
		return new LongRunningOperationStatus(jobId, site);
	}

	/// <summary>Gets a LongRunningOperationStatus for each of the entries in the top-level Web site's long-running operation status list.</summary>
	/// <returns>A reference to an array of LongRunningOperationStatus objects.</returns>
	/// <param name="site">Site that the job is running on.</param>
	public static LongRunningOperationStatus[] GetAllJobs(SPSite site)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(site.RootWeb, "site.RootWeb");
		CommonUtilities.ConfirmNotNull(site.RootWeb.Lists, "site.RootWeb.Lists");
		ArrayList arrayList = new ArrayList();
		SPList listByUrl = Store.GetListByUrl(site.RootWeb, "Long Running Operation Status");
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 500u;
		sPQuery.Query = ContentIterator.ItemEnumerationOrderByIDDesc;
		if (listByUrl != null)
		{
			foreach (SPListItem item in listByUrl.GetItems(sPQuery))
			{
				arrayList.Add(new LongRunningOperationStatus(item));
			}
			return (LongRunningOperationStatus[])arrayList.ToArray(typeof(LongRunningOperationStatus));
		}
		throw new InvalidPublishingWebException();
	}

	/// <summary>Determines whether there are jobs initiated by a user that were terminated due to failures.</summary>
	/// <param name="site">The site on which to gather the user jobs.</param>
	/// <param name="jobType">Can be null or empty.-All running jobs for the current user are returned.</param>
	/// <param name="jobStatus">A string that contains a job status.</param>
	/// <param name="userId">A string that contains the user identifier (ID) for the jobs to gather.</param>
	public static LongRunningOperationStatus[] GetAllJobsForCurrentUser(SPSite site, string jobType, string jobStatus, string userId)
	{
		CommonUtilities.ConfirmNotNull(site, "site");
		SPList list = null;
		if (!CommonUtilities.TryGetListByUrl(site.RootWeb, "Long Running Operation Status", out list))
		{
			return null;
		}
		ArrayList arrayList = new ArrayList();
		if (list != null)
		{
			SPQuery sPQuery = new SPQuery();
			SPField sPField = list.Fields["User Name"];
			SPField sPField2 = list.Fields["Type Of Job"];
			sPQuery.RowLimit = 500u;
			if (!string.IsNullOrEmpty(jobStatus) && !string.IsNullOrEmpty(jobType))
			{
				sPQuery.Query = "<Where><And><And><Eq><FieldRef Name=\"" + sPField.InternalName + "\"></FieldRef><Value Type=\"" + sPField.TypeAsString + "\">" + userId + "</Value></Eq><Eq><FieldRef Name=\"Status\" /><Value Type=\"Text\">" + jobStatus + "</Value></Eq></And><Eq><FieldRef Name=\"" + sPField2.InternalName + "\" /><Value Type=\"" + sPField2.TypeAsString + "\">" + jobType + "</Value></Eq></And></Where>";
			}
			else
			{
				sPQuery.Query = "<Where><Eq><FieldRef Name=\"" + sPField.InternalName + "\"></FieldRef><Value Type=\"" + sPField.TypeAsString + "\">" + userId + "</Value></Eq></Where>";
			}
			sPQuery.Query += ContentIterator.ItemEnumerationOrderByIDDesc;
			SPListItemCollection items = list.GetItems(sPQuery);
			foreach (SPListItem item in items)
			{
				arrayList.Add(new LongRunningOperationStatus(item));
			}
		}
		return (LongRunningOperationStatus[])arrayList.ToArray(typeof(LongRunningOperationStatus));
	}

	/// <summary>Removes status bucket entries from the LongRunningOperationStatus list at the top-level Web site.</summary>
	/// <param name="site">SPSite object to purge.</param>
	public static void PurgeOldEntries(SPSite site)
	{
		if (site != null)
		{
			PurgeOldEntries(site.Url, "Long Running Operation Status");
		}
	}

	internal static void PurgeOldEntries(string siteUrl, string listUrlName)
	{
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("LongRunningOperationStatus.PurgeOldEntries");
		using (monitoredScopeWrapper.CreateScope())
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				ULS.SendWatsonOnExceptionTag(926509625u, ULSCat.msoulscat_CMS_Publishing, "LongRunningOperationJob - Problems deleting old entries", fRethrowException: false, checked(delegate
				{
					using SPSite sPSite = new SPSite(siteUrl);
					using SPWeb sPWeb = sPSite.RootWeb;
					sPWeb.AllowUnsafeUpdates = true;
					uint num = 7u;
					if (sPWeb.AllProperties.ContainsKey("MaxLROAge"))
					{
						num = (uint)sPWeb.AllProperties["MaxLROAge"];
					}
					if (num < 2)
					{
						num = 2u;
					}
					SPList listByUrl = Store.GetListByUrl(sPWeb, listUrlName);
					bool flag = true;
					int num2 = 0;
					do
					{
						SPQuery sPQuery = new SPQuery();
						ULS.SendTraceTag(926509665u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "LongRunningOperationJob - Deleting items from LRO list");
						sPQuery.Query = ContentIterator.ItemEnumerationOrderByID;
						sPQuery.ViewFields = "<FieldRef Name=\"Created\"/>";
						sPQuery.RowLimit = 100u;
						ULS.SendTraceTag(926509666u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "LongRunningOperationJob - Deleting top {0} items from LRO list", sPQuery.RowLimit);
						SPListItemCollection items = listByUrl.GetItems(sPQuery);
						int count = items.Count;
						DateTime dateTime = DateTime.Now;
						if (count > 0)
						{
							dateTime = CachedListItemUtils.GetDateTime(items[0], SPBuiltInFieldId.Created);
						}
						if (dateTime.AddDays(num) > DateTime.Now || count < 10)
						{
							ULS.SendTraceTag(1630763575u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "LongRunningOperationJob - Skipping Delete.  oldestCreatedDate - {0}, maxAge - {1}, now - {2}, itemCount - {3}", dateTime.ToString(), num.ToString(CultureInfo.InvariantCulture), DateTime.Now.ToString(), count.ToString(CultureInfo.InvariantCulture));
							break;
						}
						for (int num3 = items.Count - 1; num3 > -1; num3--)
						{
							try
							{
								if (CachedListItemUtils.GetDateTime(items[num3], SPBuiltInFieldId.Created).AddDays(num) < DateTime.Now)
								{
									items[num3].Delete();
									num2++;
									if (num2 > 200)
									{
										flag = false;
									}
								}
								else
								{
									flag = false;
								}
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(926509667u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "LongRunningOperationJob - Error deleting LRO list item.  {0}", ex.Message);
								if (CommonUtilities.IsFatalException(ex))
								{
									throw;
								}
							}
						}
						ULS.SendTraceTag(926509668u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "LongRunningOperationJob - Finished deleting items from LRO list");
						listByUrl = Store.GetListByUrl(sPWeb, listUrlName);
					}
					while (flag);
				}), delegate
				{
				}, delegate
				{
				});
			});
		}
	}
}
