using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.SharePoint.Administration;

internal class SPDocumentListInfoSampleJobDefinition : SPAllSitesJobDefinition
{
	internal enum SampleMethod
	{
		Fixed,
		Random
	}

	private const string ViewFields = "\r\n                            <FieldRef Name=\"UniqueId\"/>\r\n                            <FieldRef Name=\"FSObjType\"/>\r\n                            <FieldRef Name=\"File_x0020_Size\"/>\r\n                            <FieldRef Name=\"FileDirRef\"/>\r\n                            <FieldRef Name=\"File_x0020_Type\"/>\r\n                            <FieldRef Name=\"Created_x0020_Date\"/>\r\n                            <FieldRef Name=\"Last_x0020_Modified\"/>\r\n                            <FieldRef Name=\"ScopeId\"/>\r\n                            <FieldRef Name=\"_IsCurrentVersion\"/>\r\n                            <FieldRef Name=\"IsCheckedoutToLocal\"/>\r\n                            <FieldRef Name=\"SharedWithUsers\"/>\r\n                            <FieldRef Name=\"PrincipalCount\"/>\r\n                        ";

	private const string ViewQuery = "<OrderBy Override=\"TRUE\"><FieldRef Name=\"ID\" /></OrderBy>";

	private const string ViewAttributes = "Scope=\"Recursive\"";

	private const double DefaultPercentage = 100.0;

	internal const string DefaultNameRandomSample = "job-doclistinfo-randomsample";

	internal const string DefaultNameFixedSample = "job-doclistinfo-fixedsample";

	[Persisted]
	private SampleMethod sampleType;

	[Persisted]
	private double samplePercentage = 100.0;

	[Persisted]
	private Hashtable mandatorySiteSubscriptionIds = new Hashtable();

	private int docCount;

	private int listCount;

	private int ssidNotSampledCount;

	private int docsWithSharingError;

	private SPUsageManager usageManager;

	private HashSet<Guid> sampledSiteSubscriptionIds = new HashSet<Guid>();

	private long maxSampleValue;

	private long minSampleValue;

	private long salt;

	private Guid contentDbId;

	public override string DisplayName
	{
		get
		{
			if (sampleType == SampleMethod.Fixed)
			{
				return SPResource.GetString("SPDocumentListInfoFixedSampleJobTitle");
			}
			return SPResource.GetString("SPDocumentListInfoRandomSampleJobTitle");
		}
	}

	public override string Description
	{
		get
		{
			if (sampleType == SampleMethod.Fixed)
			{
				return SPResource.GetString("SPDocumentListInfoFixedSampleJobDescription");
			}
			return SPResource.GetString("SPDocumentListInfoRandomSampleJobDescription");
		}
	}

	public override bool EnableBackup => true;

	public double SamplePercentage
	{
		get
		{
			return samplePercentage;
		}
		set
		{
			if (value < 0.0 || value > 100.0)
			{
				throw new ArgumentOutOfRangeException("SamplePercentage", "Value should be between 0 and 100");
			}
			samplePercentage = value;
			UpdateSampleRangeValues();
		}
	}

	public int SampleType => (int)sampleType;

	public Hashtable MandatorySiteSubscriptionIds
	{
		get
		{
			return mandatorySiteSubscriptionIds;
		}
		set
		{
			mandatorySiteSubscriptionIds = value;
		}
	}

	public SPDocumentListInfoSampleJobDefinition()
	{
	}

	public SPDocumentListInfoSampleJobDefinition(string name, SPWebApplication webApplication, SampleMethod sampleType)
		: base(name, webApplication)
	{
		this.sampleType = sampleType;
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		VariantConfigurationSnapshot globalSnapshot = VariantConfiguration.GetGlobalSnapshot();
		IExpFeatureToggle expFeature = globalSnapshot.GetExpFeature<IExpFeatureToggle>(ExpFeatureId.DocListStaticData, new KeyValuePair<string, string>[0]);
		if (!expFeature.Enabled)
		{
			return;
		}
		DateTime utcNow = DateTime.UtcNow;
		ULS.SendTraceTag(4318674u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Document and List information collection job has started for content database with id: {0}", contentDatabase.DatabaseId.ToString("B"));
		docsWithSharingError = 0;
		docCount = 0;
		listCount = 0;
		ssidNotSampledCount = 0;
		string text = default(Guid).ToString("N");
		salt = Convert.ToInt64(text.Substring(0, 16), 16);
		UpdateSampleRangeValues();
		sampledSiteSubscriptionIds.Clear();
		bool flag = true;
		string value = string.Empty;
		usageManager = SPUsageManager.Local;
		if (!(usageManager == null) && usageManager.LoggingEnabled)
		{
			contentDbId = contentDatabase.Id;
			try
			{
				base.Execute(contentDatabase, jobState);
			}
			catch (Exception ex)
			{
				value = ex.ToString();
				flag = false;
				ULS.SendTraceTag(4318675u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Usage logging for the Document and List Info failed with an exception: {0}", ex.ToString());
			}
			int num = (int)(DateTime.UtcNow - utcNow).TotalSeconds;
			try
			{
				Dictionary<string, object> dictionary = new Dictionary<string, object>();
				dictionary.Add("DataType", "SampledDocuments");
				dictionary.Add("ContentDBId", contentDatabase.Id);
				dictionary.Add("TimerJobRunningResult", flag);
				dictionary.Add("RunningTimeInSec", num);
				dictionary.Add("RecordNumber", docCount);
				dictionary.Add("ErrorMessage", value);
				SPSimpleUsageEventLog.WriteLog("StaticDataUploader", dictionary);
				Dictionary<string, object> dictionary2 = new Dictionary<string, object>();
				dictionary2.Add("DataType", "SampledLists");
				dictionary2.Add("ContentDBId", contentDatabase.Id);
				dictionary2.Add("TimerJobRunningResult", flag);
				dictionary2.Add("RunningTimeInSec", num);
				dictionary2.Add("RecordNumber", listCount);
				dictionary2.Add("ErrorMessage", value);
				SPSimpleUsageEventLog.WriteLog("StaticDataUploader", dictionary2);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(4318676u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "logging telemetry stream for the Document and List Info failed with an exception: {0}", ex2.ToString());
			}
			ULS.SendTraceTag(6862104u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Document and List information collection job has not run {0} SSIDs", ssidNotSampledCount);
			if (docsWithSharingError > 0)
			{
				ULS.SendTraceTag(6939741u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Collecting sharing information for documents failed {0} times on Content DB: {1}", docsWithSharingError, contentDatabase.DatabaseId.ToString("B"));
			}
			ULS.SendTraceTag(4318677u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Document and List information collection job has finished for content database with id: {0} \n Time Spent: {1}", contentDatabase.DatabaseId.ToString("B"), DateTime.UtcNow.Subtract(utcNow).ToString());
		}
	}

	public override void ProcessSite(SPSite siteToProcess, SPJobState jobState)
	{
		if (siteToProcess == null)
		{
			return;
		}
		Guid iD = siteToProcess.ID;
		Guid siteSubscriptionId = Guid.Empty;
		try
		{
			if (siteToProcess.SiteSubscription != null)
			{
				siteSubscriptionId = siteToProcess.SiteSubscription.Id;
			}
			if (!ShouldSampleSiteSubscription(siteSubscriptionId))
			{
				ssidNotSampledCount++;
				ULS.SendTraceTag(6862105u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Based on Sampling, Document and List static information collection job has not been started for site subscription {0}", siteSubscriptionId.ToString("D"));
				return;
			}
			uint maxItemsPerThrottledOperation = siteToProcess.WebApplication.MaxItemsPerThrottledOperation;
			SPQuery sPQuery = new SPQuery();
			sPQuery.RowLimit = maxItemsPerThrottledOperation;
			sPQuery.ViewFields = "\r\n                            <FieldRef Name=\"UniqueId\"/>\r\n                            <FieldRef Name=\"FSObjType\"/>\r\n                            <FieldRef Name=\"File_x0020_Size\"/>\r\n                            <FieldRef Name=\"FileDirRef\"/>\r\n                            <FieldRef Name=\"File_x0020_Type\"/>\r\n                            <FieldRef Name=\"Created_x0020_Date\"/>\r\n                            <FieldRef Name=\"Last_x0020_Modified\"/>\r\n                            <FieldRef Name=\"ScopeId\"/>\r\n                            <FieldRef Name=\"_IsCurrentVersion\"/>\r\n                            <FieldRef Name=\"IsCheckedoutToLocal\"/>\r\n                            <FieldRef Name=\"SharedWithUsers\"/>\r\n                            <FieldRef Name=\"PrincipalCount\"/>\r\n                        ";
			sPQuery.ViewAttributes = "Scope=\"Recursive\"";
			sPQuery.Query = "<OrderBy Override=\"TRUE\"><FieldRef Name=\"ID\" /></OrderBy>";
			SPWebCollection allWebs = siteToProcess.AllWebs;
			foreach (SPWeb item in allWebs)
			{
				using (item)
				{
					Guid iD2 = item.ID;
					SPListCollection lists = item.Lists;
					foreach (SPList item2 in lists)
					{
						try
						{
							LogListInfo(item2, siteSubscriptionId, iD, iD2);
							listCount++;
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(6939742u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "List static information collection job has failed for site collection {0}, site subscription {1}, ListId {2}. Exception: {3}", siteToProcess.Url, siteSubscriptionId.ToString("D"), item2.ID.ToString("D"), ex.ToString());
						}
						try
						{
							if (item2.BaseTemplate == SPListTemplateType.DocumentLibrary || item2.BaseTemplate == SPListTemplateType.MySiteDocumentLibrary)
							{
								LogDocInfo(item2, sPQuery, siteSubscriptionId, iD, item);
							}
						}
						catch (Exception ex2)
						{
							ULS.SendTraceTag(6939743u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Document static information collection job has failed for site subscription {0}, SiteId{1}, ListID:{2} Exception: {3}", siteSubscriptionId.ToString("D"), siteToProcess.Url, item2.ID.ToString("D"), ex2.ToString());
						}
					}
				}
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(4318678u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Document and List static information collection job has failed for site collection {0}, site subscription {1}. Exception: {2}", siteToProcess.Url, siteSubscriptionId.ToString("D"), ex3.ToString());
		}
	}

	private void UpdateSampleRangeValues()
	{
		if (SamplePercentage < 99.9)
		{
			double num = SamplePercentage / 100.0;
			maxSampleValue = (long)(9.223372036854776E+18 * num);
			minSampleValue = (long)(-9.223372036854776E+18 * num);
		}
		else
		{
			maxSampleValue = long.MaxValue;
			minSampleValue = long.MinValue;
		}
		ULS.SendTraceTag(6398740u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Document and List static information collection job has MaxSample Value set to {0}, and MinSample value set to {1}.", maxSampleValue.ToString(CultureInfo.InvariantCulture), minSampleValue.ToString(CultureInfo.InvariantCulture));
	}

	private bool ShouldSampleSiteSubscription(Guid siteSubscriptionId)
	{
		if (siteSubscriptionId == Guid.Empty)
		{
			return true;
		}
		if ((mandatorySiteSubscriptionIds != null && mandatorySiteSubscriptionIds.ContainsKey(siteSubscriptionId)) || sampledSiteSubscriptionIds.Contains(siteSubscriptionId))
		{
			return true;
		}
		string text = siteSubscriptionId.ToString("N");
		long num = Convert.ToInt64(text.Substring(0, 16), 16);
		if (sampleType == SampleMethod.Random)
		{
			num = salt ^ num;
		}
		if (num >= minSampleValue && num <= maxSampleValue)
		{
			sampledSiteSubscriptionIds.Add(siteSubscriptionId);
			return true;
		}
		return false;
	}

	private void LogListInfo(SPList list, Guid siteSubscriptionId, Guid siteId, Guid webId)
	{
		if (list != null)
		{
			SPListInfoUsageEntry sPListInfoUsageEntry = new SPListInfoUsageEntry();
			sPListInfoUsageEntry.SiteId = siteId;
			sPListInfoUsageEntry.WebId = webId;
			sPListInfoUsageEntry.ListId = list.ID;
			sPListInfoUsageEntry.BaseType = (int)list.BaseType;
			sPListInfoUsageEntry.ServerTemplate = (int)list.BaseTemplate;
			sPListInfoUsageEntry.Created = list.Created;
			sPListInfoUsageEntry.ScopeId = ((list.SecurableObjectImpl == null) ? Guid.Empty : list.SecurableObjectImpl.ScopeId);
			sPListInfoUsageEntry.Modified = list.LastItemModifiedDate;
			sPListInfoUsageEntry.Version = list.Version;
			sPListInfoUsageEntry.Template = list.TemplateFeatureId;
			sPListInfoUsageEntry.ItemCount = list.ItemCount;
			sPListInfoUsageEntry.Followable = list.Followable;
			sPListInfoUsageEntry.SampleType = SampleType;
			sPListInfoUsageEntry.SamplePercentage = SamplePercentage;
			sPListInfoUsageEntry.SiteSubscriptionId = siteSubscriptionId;
			sPListInfoUsageEntry.Flags = list.Flags;
			sPListInfoUsageEntry.IrmEnabled = list.IrmEnabled;
			sPListInfoUsageEntry.IrmExpire = list.IrmExpire;
			sPListInfoUsageEntry.IrmReject = list.IrmReject;
			sPListInfoUsageEntry.ContentDBId = contentDbId;
			if (!usageManager.LogUsage(sPListInfoUsageEntry))
			{
				ULS.SendTraceTag(4318679u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Unable to write list static info usage entry. site subscription id:{0}, site id:{1}, web id: {2}, list id: {3}", siteSubscriptionId.ToString("D"), siteId.ToString("D"), webId.ToString("D"), list.ID.ToString("D"));
			}
		}
	}

	private void LogDocInfo(SPList docLib, SPQuery query, Guid siteSubscriptionId, Guid siteId, SPWeb web)
	{
		if (docLib == null || query == null)
		{
			return;
		}
		string text = null;
		Guid iD = docLib.ID;
		Guid iD2 = web.ID;
		while (true)
		{
			query.ListItemCollectionPosition = ((text == null) ? null : new SPListItemCollectionPosition(text));
			SPListItemCollection items = docLib.GetItems(query);
			for (int i = 0; i < items.Count; i++)
			{
				SPDocInfoUsageEntry sPDocInfoUsageEntry = new SPDocInfoUsageEntry();
				try
				{
					SPListItem sPListItem = items[i];
					sPDocInfoUsageEntry.SiteId = siteId;
					sPDocInfoUsageEntry.WebId = iD2;
					sPDocInfoUsageEntry.ListId = iD;
					sPDocInfoUsageEntry.DocumentId = (Guid)sPListItem["UniqueId"];
					sPDocInfoUsageEntry.ObjectType = (byte)(byte.TryParse((string)sPListItem["FSObjType"], NumberStyles.Integer, CultureInfo.InvariantCulture, out var result) ? result : 0);
					sPDocInfoUsageEntry.Size = (int.TryParse((string)sPListItem["File_x0020_Size"], NumberStyles.Integer, CultureInfo.InvariantCulture, out var result2) ? result2 : 0);
					sPDocInfoUsageEntry.DirName = web.GetWebRelativeUrlFromUrl((string)sPListItem["FileDirRef"]);
					sPDocInfoUsageEntry.Extension = (string)sPListItem["File_x0020_Type"];
					sPDocInfoUsageEntry.TimeCreated = (DateTime.TryParse((string)sPListItem["Created_x0020_Date"], CultureInfo.InvariantCulture, DateTimeStyles.None, out var result3) ? result3 : DateTime.MinValue);
					sPDocInfoUsageEntry.TimeLastModified = (DateTime.TryParse((string)sPListItem["Last_x0020_Modified"], CultureInfo.InvariantCulture, DateTimeStyles.None, out result3) ? result3 : DateTime.MinValue);
					sPDocInfoUsageEntry.ScopeId = (Guid.TryParse((string)sPListItem["ScopeId"], out var result4) ? result4 : Guid.Empty);
					sPDocInfoUsageEntry.IsCurrentVersion = (bool)sPListItem["_IsCurrentVersion"];
					sPDocInfoUsageEntry.IsCheckedoutToLocal = (int.TryParse((string)sPListItem["IsCheckedoutToLocal"], NumberStyles.Integer, CultureInfo.InvariantCulture, out result2) ? result2 : 0);
					try
					{
						if (docLib.BaseTemplate == SPListTemplateType.MySiteDocumentLibrary)
						{
							if (docLib.Fields.ContainsField("PrincipalCount"))
							{
								sPDocInfoUsageEntry.SharedPrincipalCount = (int.TryParse((string)sPListItem["PrincipalCount"], NumberStyles.Integer, CultureInfo.InvariantCulture, out result2) ? result2 : 0);
							}
							else
							{
								sPDocInfoUsageEntry.SharedPrincipalCount = 0;
							}
						}
						else if (docLib.Fields.ContainsField("SharedWithUsers"))
						{
							sPDocInfoUsageEntry.SharedPrincipalCount = ((SPFieldUserValueCollection)sPListItem["SharedWithUsers"]).Count;
						}
						else
						{
							sPDocInfoUsageEntry.SharedPrincipalCount = 0;
						}
					}
					catch (Exception ex)
					{
						sPDocInfoUsageEntry.SharedPrincipalCount = 0;
						docsWithSharingError = docsWithSharingError++;
						if (docsWithSharingError == 1)
						{
							ULS.SendTraceTag(6939744u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Error in getting Sharing information for Document in Tenant: {0} , Site: {1} , Web: {2} , List: {3} , Document: {4}. Error: {5}", siteSubscriptionId.ToString("D"), siteId.ToString("D"), iD2.ToString("D"), iD.ToString("D"), sPDocInfoUsageEntry.DocumentId.ToString("D"), ex.ToString());
						}
					}
					sPDocInfoUsageEntry.SampleType = SampleType;
					sPDocInfoUsageEntry.SamplePercentage = SamplePercentage;
					sPDocInfoUsageEntry.SiteSubscriptionId = siteSubscriptionId;
					sPDocInfoUsageEntry.ContentDBId = contentDbId;
					if (!usageManager.LogUsage(sPDocInfoUsageEntry))
					{
						ULS.SendTraceTag(4318680u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Unable to write document static info usage entry. site subscription id:{0}, site id:{1}, web id: {2}, list id: {3}, doc id: {4}", siteSubscriptionId.ToString("D"), siteId.ToString("D"), iD2.ToString("D"), iD.ToString("D"), sPDocInfoUsageEntry.DocumentId.ToString("D"));
					}
					docCount++;
				}
				catch (Exception ex2)
				{
					ULSCat msoulscat_WSS_General = ULSCat.msoulscat_WSS_General;
					object[] array = new object[5]
					{
						siteSubscriptionId.ToString("D"),
						siteId.ToString("D"),
						iD.ToString("D"),
						null,
						null
					};
					_ = sPDocInfoUsageEntry.DocumentId;
					array[3] = sPDocInfoUsageEntry.DocumentId.ToString("D");
					array[4] = ex2.ToString();
					ULS.SendTraceTag(6939745u, msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Document static information collection job has failed for site subscription {0}, SiteId{1}, ListID:{2}, DocumentId: {3}. Exception: {4}", array);
				}
			}
			if (items.Count < query.RowLimit || items.ListItemCollectionPosition == null)
			{
				break;
			}
			text = items.ListItemCollectionPosition.PagingInfo;
		}
	}
}
