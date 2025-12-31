using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Web;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles;

internal static class SharedWithViewWorker
{
	private const int recentItemsCountLimit = 50;

	private const int C_MAX_RSIROWLIMIT = 450;

	private const uint C_MAX_ROWLIMIT = 50u;

	private static Dictionary<string, IComparer<SharedWithMeViewListItem>> C_SharedWithMeComparers = new Dictionary<string, IComparer<SharedWithMeViewListItem>>
	{
		{
			"LastModifiedTimeAsc",
			SharedWithMeViewListItem.SortByModifiedDateAscending
		},
		{
			"LastModifiedTimeDesc",
			SharedWithMeViewListItem.SortByModifiedDateDescending
		},
		{
			"ModifiedByAsc",
			SharedWithMeViewListItem.SortByModifiedByAscending
		},
		{
			"ModifiedByDesc",
			SharedWithMeViewListItem.SortByModifiedByDescending
		},
		{
			"TitleAsc",
			SharedWithMeViewListItem.SortByTitleAscending
		},
		{
			"TitleDesc",
			SharedWithMeViewListItem.SortByTitleDescending
		},
		{
			"FileExtensionAsc",
			SharedWithMeViewListItem.SortByFileExtensionAscending
		},
		{
			"FileExtensionDesc",
			SharedWithMeViewListItem.SortByFileExtensionDescending
		}
	};

	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, bool isHighlightsView)
	{
		return GetListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, loginName, isHighlightsView, excludeFolders: false, excludeDocuments: false);
	}

	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, bool isHighlightsView, bool excludeFolders, bool excludeDocuments, bool includeCacheData, bool includeRSIData, int searchOffset)
	{
		return GetListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, loginName, isHighlightsView, excludeFolders, excludeDocuments);
	}

	public static string GetListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, bool isHighlightsView, bool excludeFolders, bool excludeDocuments)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(3281618u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "SharedWithViewWorker.GetListDataScript: Started SharedWithMe monitoring scope");
		using (new SPMonitoredScope("SharedWithMeViewWorker.GetListDataScript"))
		{
			List<SharedWithMeViewListItem> listItems = null;
			string errorMessage = string.Empty;
			int totalRows;
			try
			{
				if ((long)rowLimit > 50L)
				{
					throw new SPException("SharedWithViewWorker.GetListDataScript: requested rowLimit " + rowLimit + "is larger than allowed maximum of " + 50u);
				}
				string searchSortFieldName = GetSearchSortFieldName(sortFieldName);
				listItems = ((SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeViewIncludeRSI)) ? GetSearchResultsAsListItems(searchSortFieldName, isAscendingSort, offset, rowLimit, out totalRows, loginName, isHighlightsView, excludeFolders, excludeDocuments) : GetSharedWithResultsAsListItems(searchSortFieldName, isAscendingSort, offset, rowLimit, out totalRows, loginName, isHighlightsView, excludeFolders, excludeDocuments));
			}
			catch (SearchServiceNotFoundException ex)
			{
				totalRows = 0;
				errorMessage = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithMeErrorSearchDisabledText", null, SPContext.Current.Web.Language);
				ULS.SendTraceTag(1664413u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "MySiteDocLib:SharedWithMeViewWorker.GetListDataScript:Search service not found for Shared With Me view: " + ex.ToString());
			}
			catch (Exception ex2)
			{
				totalRows = 0;
				errorMessage = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithMeErrorText", null, SPContext.Current.Web.Language);
				ULS.SendTraceTag(1664414u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "MySiteDocLib:SharedWithMeViewWorker.GetListDataScript:Search query failed for Shared With Me view: " + ex2.ToString());
			}
			GenerateListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, stringWriter, listItems, totalRows, errorMessage);
		}
		return stringWriter.ToString();
	}

	internal static string GetGroupsSharedWithUsListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, bool excludeFolders, bool excludeDocuments, SPReliabilityMonitor monitor)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		List<SharedWithMeViewListItem> listItems = null;
		string errorMessage = string.Empty;
		int totalRows;
		try
		{
			if ((long)rowLimit > 50L)
			{
				monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886946u), "SharedWithViewWorker.GetGroupsSharedWithUsListDataScript: requested rowLimit too high");
				throw new SPException("SharedWithViewWorker.GetGroupsSharedWithUsListDataScript: requested rowLimit " + rowLimit + "is larger than allowed maximum of " + 50u);
			}
			string searchSortFieldName = GetSearchSortFieldName(sortFieldName);
			listItems = ((SPContext.Current == null || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeViewIncludeRSI)) ? GetSearchResultsAsListItems(searchSortFieldName, isAscendingSort, offset, rowLimit, out totalRows, loginName, isHighlightsView: false, excludeFolders, excludeDocuments, enableDynamicGroups: true) : GetSharedWithResultsAsListItems(searchSortFieldName, isAscendingSort, offset, rowLimit, out totalRows, loginName, isHighlightsView: false, excludeFolders, excludeDocuments, enableDynamicGroups: true));
		}
		catch (SearchServiceNotFoundException ex)
		{
			totalRows = 0;
			errorMessage = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithMeErrorSearchDisabledText", null, SPContext.Current.Web.Language);
			ULS.SendTraceTag(7886947u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "SharedWithViewWorker.GetGroupsSharedWithUsListDataScript:Search service not found: " + ex.ToString());
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7886976u), ex);
		}
		catch (Exception ex2)
		{
			totalRows = 0;
			errorMessage = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithMeErrorText", null, SPContext.Current.Web.Language);
			ULS.SendTraceTag(7886977u, ULSCat.msoulscat_SPS_Group, ULSTraceLevel.High, "SharedWithViewWorker.GetGroupsSharedWithUsListDataScript:Search query failed: " + ex2.ToString());
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7886978u), ex2);
		}
		GenerateListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, stringWriter, listItems, totalRows, errorMessage);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary["offset"] = offset.ToString(CultureInfo.InvariantCulture);
		dictionary["totalRows"] = totalRows.ToString(CultureInfo.InvariantCulture);
		monitor.Success(dictionary);
		return stringWriter.ToString();
	}

	private static void GenerateListDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, StringWriter stringWriter, List<SharedWithMeViewListItem> listItems, int totalRows, string errorMessage)
	{
		checked
		{
			using (SharedWithMeViewListDataJsonWriter writer = new SharedWithMeViewListDataJsonWriter(webPartQualifier, stringWriter))
			{
				using (new SharedWithMeViewArrayJsonWriter(webPartQualifier, stringWriter))
				{
					if (listItems != null)
					{
						for (int i = 0; i < listItems.Count; i++)
						{
							SharedWithMeViewListItem sharedWithMeViewListItem = listItems[i];
							bool isFinalListItem = i == listItems.Count - 1;
							using SharedWithMeViewItemJsonWriter writer2 = new SharedWithMeViewItemJsonWriter(webPartQualifier, isFinalListItem, stringWriter);
							sharedWithMeViewListItem.Write(writer2);
						}
					}
				}
				if (listItems != null && listItems.Count > 0)
				{
					SharedWithMeViewListProperties sharedWithMeViewListProperties = new SharedWithMeViewListProperties();
					int num = offset + 1;
					int num2 = num + listItems.Count - 1;
					sharedWithMeViewListProperties.AddField("FirstRow", num.ToString(CultureInfo.InvariantCulture));
					sharedWithMeViewListProperties.AddField("LastRow", num2.ToString(CultureInfo.InvariantCulture));
					sharedWithMeViewListProperties.AddField("TotalRows", totalRows.ToString(CultureInfo.InvariantCulture));
					sharedWithMeViewListProperties.AddField("SortField", sortFieldName);
					sharedWithMeViewListProperties.AddField("SortDir", isAscendingSort ? "ascending" : "descending");
					if (num > 1)
					{
						sharedWithMeViewListProperties.AddField("PrevHref", Math.Max(0, offset - rowLimit).ToString(CultureInfo.InvariantCulture));
					}
					if (num2 < totalRows)
					{
						sharedWithMeViewListProperties.AddField("NextHref", (offset + rowLimit).ToString(CultureInfo.InvariantCulture));
					}
					sharedWithMeViewListProperties.Write(writer);
				}
			}
			SPServiceContext current = SPServiceContext.Current;
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(current);
			Guid rawPartitionID = UserProfileApplicationProxy.GetRawPartitionID(current);
			string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, rawPartitionID);
			stringWriter.WriteLine("sharedWithMeViewCtx.ListSchema.UserDispParam = \"accountName\";");
			stringWriter.WriteLine("sharedWithMeViewCtx.ListSchema.UserDispUrl = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(mySitePortalUrl + "Person.aspx") + "\";");
			stringWriter.WriteLine("sharedWithMeViewCtx.CurrentUserLoginName = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPContext.Current.Web.CurrentUser.LoginName) + "\";");
			if (!string.IsNullOrWhiteSpace(errorMessage))
			{
				stringWriter.WriteLine("sharedWithMeViewCtx.ErrorMsgDelayed = \"" + SPHttpUtility.EcmaScriptStringLiteralEncode(errorMessage) + "\";");
			}
			stringWriter.WriteLine("RenderListView(sharedWithMeViewCtx, sharedWithMeViewCtx.wpq);");
			stringWriter.WriteLine("if (typeof(ProcessImn) != \"undefined\"){imnCount = 0; bIMNOnloadAttached = false; ProcessImn();}");
			if (listItems == null)
			{
				stringWriter.WriteLine("\nvar errorMessage = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(errorMessage) + "';\nUpdateSharedWithMeErrorMessage(errorMessage);");
			}
			else
			{
				ULS.SendTraceTag(3281619u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "SharedWithMeViewWorker.GenerateListDataScript: Successfully completed SharedWithMe monitoring scope");
			}
		}
	}

	public static string GetListData(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, bool isHighlightsView = false)
	{
		string searchSortFieldName = GetSearchSortFieldName(sortFieldName);
		int totalRows;
		List<SharedWithMeViewListItem> searchResultsAsListItems = GetSearchResultsAsListItems(searchSortFieldName, isAscendingSort, offset, rowLimit, out totalRows, loginName, isHighlightsView);
		return ConvertListDataToJSON(searchResultsAsListItems);
	}

	private static string ConvertListDataToJSON(List<SharedWithMeViewListItem> listItems)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		SharedWithMeViewListItem sharedWithMeViewListItem = new SharedWithMeViewListItem();
		sharedWithMeViewListItem.AddFieldAsArray("Rows", (listItems == null) ? new SharedWithMeViewListItem[0] : listItems.ToArray());
		using (SharedWithMeViewItemJsonWriter writer = new SharedWithMeViewItemJsonWriter(string.Empty, isFinalListItem: true, stringWriter))
		{
			sharedWithMeViewListItem.Write(writer);
		}
		return stringWriter.ToString();
	}

	public static string GetSharedWithPersonData(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, string person, string documentLibrary, bool onlyDocuments)
	{
		string searchSortFieldName = GetSearchSortFieldName(sortFieldName);
		ResultTableCollection results = ExecuteSharedWithPersonSearchQuery(searchSortFieldName, isAscendingSort, offset, rowLimit, loginName, person, documentLibrary, onlyDocuments);
		int totalRows;
		List<SharedWithMeViewListItem> listItems = ConvertSearchResultTableToListItems(results, out totalRows);
		return ConvertListDataToJSON(listItems);
	}

	public static string GetSharedWithPersonDataScript(string webPartQualifier, string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string userName, string person, string documentLibrary, bool onlyDocuments)
	{
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		ULS.SendTraceTag(4532097u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SharedWithViewWorker.GetSharedWithPersonDataScript: Started SharedWithView monitoring scope");
		using (new SPMonitoredScope("SharedWithViewWorker.GetSharedWithPersonDataScript"))
		{
			List<SharedWithMeViewListItem> listItems = null;
			string errorMessage = string.Empty;
			int totalRows;
			try
			{
				string searchSortFieldName = GetSearchSortFieldName(sortFieldName);
				ResultTableCollection results = ExecuteSharedWithPersonSearchQuery(searchSortFieldName, isAscendingSort, offset, rowLimit, userName, person, documentLibrary, onlyDocuments);
				listItems = ConvertSearchResultTableToListItems(results, out totalRows);
			}
			catch (SearchServiceNotFoundException ex)
			{
				totalRows = 0;
				errorMessage = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithMeErrorSearchDisabledText", null, SPContext.Current.Web.Language);
				ULS.SendTraceTag(4532098u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "MySiteDocLib:SharedWithMeViewWorker.GetSharedWithPersonDataScript:Search service not found for Shared With Person view: " + ex.ToString());
			}
			catch (Exception ex2)
			{
				totalRows = 0;
				errorMessage = SPUtility.GetLocalizedString("$Resources:spscore,PeopleFeatures_SharedWithMeErrorText", null, SPContext.Current.Web.Language);
				ULS.SendTraceTag(4532099u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "MySiteDocLib:SharedWithMeViewWorker.GetSharedWithPersonDataScript:Search query failed for Shared With Person view: " + ex2.ToString());
			}
			GenerateListDataScript(webPartQualifier, sortFieldName, isAscendingSort, offset, rowLimit, stringWriter, listItems, totalRows, errorMessage);
		}
		return stringWriter.ToString();
	}

	internal static string GetSearchSortFieldName(string sortFieldName)
	{
		return sortFieldName switch
		{
			"DocIcon" => "FileExtension", 
			"LinkFilename" => "Filename", 
			"Modified" => "LastModifiedTime", 
			"Editor" => "ModifiedBy", 
			"Author" => "Author", 
			_ => sortFieldName, 
		};
	}

	internal static IEnumerable<SharedWithMeDocument> GetSharedWithPersonResultsAsSharedWithMeDocs(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string currentUserLogin, string person)
	{
		string mySiteDocumentLibraryListUrl = MySiteDocumentLibraryUtil.GetMySiteDocumentLibraryListUrl(SPContext.Current.Web);
		string searchSortFieldName = GetSearchSortFieldName(sortFieldName);
		int totalRows = 0;
		ResultTableCollection results = ExecuteSharedWithPersonSearchQuery(searchSortFieldName, isAscendingSort, offset, rowLimit, currentUserLogin, person, mySiteDocumentLibraryListUrl, onlyDocuments: false);
		List<SharedWithMeViewListItem> listItems = ConvertSearchResultTableToListItems(results, out totalRows);
		return ConvertListItemsToSharedWithMeDocs(listItems, offset);
	}

	internal static IEnumerable<SharedWithMeDocument> GetSharedWithResultsAsSharedWithMeDocs(string sortFieldName, bool isAscendingSort, int offset, int rowLimit)
	{
		SPUser currentUser = SPContext.Current.Web.CurrentUser;
		int totalRows = 0;
		List<SharedWithMeViewListItem> sharedWithResultsAsListItems = GetSharedWithResultsAsListItems(sortFieldName, isAscendingSort, offset, rowLimit, out totalRows, currentUser.LoginName, isHighlightsView: false, excludeFolders: false, excludeDocuments: false);
		return ConvertListItemsToSharedWithMeDocs(sharedWithResultsAsListItems, offset);
	}

	internal static IEnumerable<SharedWithMeDocument> ConvertListItemsToSharedWithMeDocs(List<SharedWithMeViewListItem> listItems, int offset)
	{
		using (new SPMonitoredScope("SharedWithMeViewWorker.ConvertListItemsToSharedWithMeDocs"))
		{
			int itemCount = offset;
			foreach (SharedWithMeViewListItem item in listItems)
			{
				SharedWithMeDocument doc = new SharedWithMeDocument();
				foreach (string valueField in item.GetValueFields())
				{
					string value = item.GetValue(valueField);
					SetDocField(doc, valueField, value);
				}
				foreach (string arrayField in item.GetArrayFields())
				{
					SharedWithMeViewListObject[] arrayValue = item.GetArrayValue(arrayField);
					SetDocField(doc, arrayField, arrayValue);
				}
				int id;
				itemCount = (id = checked(itemCount + 1));
				doc.Id = id;
				yield return doc;
			}
		}
	}

	internal static List<SharedWithMeViewListItem> GetSharedWithResultsAsListItems(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, out int totalRows, string userLoginName, bool isHighlightsView, bool excludeFolders, bool excludeDocuments, bool enableDynamicGroups = false)
	{
		bool flag = false;
		if (!excludeFolders && excludeDocuments)
		{
			flag = true;
		}
		if (flag)
		{
			LogMonitorMsg(TaggingUtilities.ReserveTag(4997402u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Shared Folders View - Enabled");
		}
		else
		{
			LogMonitorMsg(TaggingUtilities.ReserveTag(4997403u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Shared With Me - Enabled");
		}
		checked
		{
			using (new SPMonitoredScope("SharedWithMeViewWorker.GetSharedWithResultsAsListItems"))
			{
				List<SharedWithMeViewListItem> result = null;
				List<SharedWithMeViewListItem> list = null;
				List<SharedWithMeViewListItem> list2 = null;
				totalRows = 0;
				try
				{
					int totalRows2 = 0;
					try
					{
						list2 = GetRecentlySharedAsListItems(sortFieldName, isAscendingSort, 0, 51, out totalRows2, userLoginName, excludeFolders, excludeDocuments);
					}
					catch (Exception ex)
					{
						LogMonitorMsg(TaggingUtilities.ReserveTag(5801884u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Get Recently Shared Items - Failed, exception: {0}", ULSTraceLevel.Unexpected, ex);
					}
					if (totalRows2 > 0)
					{
						SPReliabilityMonitorBase.WriteStartTag(5801885u, "SharedWithUserRSIList_RSIItemsExist");
					}
					int totalRows3 = 0;
					int count = list2.Count;
					int offset2 = Math.Max(0, offset - count);
					int rowLimit2 = Math.Min(offset, count) + rowLimit;
					try
					{
						list = GetSearchResultsAsListItems(sortFieldName, isAscendingSort, offset2, rowLimit2, out totalRows3, userLoginName, isHighlightsView, excludeFolders, excludeDocuments, enableDynamicGroups);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(6689879u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Unexpected, "SharedWithViewWorker.GetSharedWithResultAsListItems - Get Recently Shared Items - Failed, exception: {0}", ex2);
						throw;
					}
					int dupedRows = 0;
					result = MergeAndSortRecentSharedAndSearchItems(list2, list, Math.Min(offset, count), rowLimit, sortFieldName, isAscendingSort, out dupedRows);
					totalRows = count + totalRows3 - dupedRows;
					ULS.SendTraceTag(5801887u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "SharedWithViewWorker.GetSharedWithResultsAsListItems: Total items from RSI List={0}. Returned items from RSI={1}. Total items from search={2}. Duplicates removed={3}", totalRows2.ToString(CultureInfo.InvariantCulture), count.ToString(CultureInfo.InvariantCulture), totalRows3.ToString(CultureInfo.InvariantCulture), dupedRows.ToString(CultureInfo.InvariantCulture));
				}
				catch (Exception ex3)
				{
					if (flag)
					{
						LogMonitorMsg(TaggingUtilities.ReserveTag(4997404u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Shared Folders View - Failed, exception: {0}", ULSTraceLevel.Unexpected, ex3);
					}
					else
					{
						LogMonitorMsg(TaggingUtilities.ReserveTag(4997405u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Shared With Me - Failed, exception: {0}", ULSTraceLevel.Unexpected, ex3);
					}
				}
				if (flag)
				{
					LogMonitorMsg(TaggingUtilities.ReserveTag(4997406u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Shared Folders View - Completed");
				}
				else
				{
					LogMonitorMsg(TaggingUtilities.ReserveTag(4997407u), "SharedWithViewWorker.GetSharedWithResultAsListItems - Shared With Me - Completed");
				}
				return result;
			}
		}
	}

	private static List<SharedWithMeViewListItem> MergeAndSortRecentSharedAndSearchItems(List<SharedWithMeViewListItem> recentItems, List<SharedWithMeViewListItem> searchItems, int offset, int rowLimit, string sortFieldName, bool isAscendingSort, out int dupedRows)
	{
		checked
		{
			using (new SPMonitoredScope("SharedWithMeViewWorker.MergeAndSortRecentSharedAndSearchItems"))
			{
				dupedRows = 0;
				if (recentItems == null || recentItems.Count == 0)
				{
					searchItems?.RemoveRange(0, Math.Min(offset, searchItems.Count));
					return searchItems;
				}
				if (searchItems == null || searchItems.Count == 0)
				{
					recentItems?.RemoveRange(0, Math.Min(offset, recentItems.Count));
					return recentItems;
				}
				List<SharedWithMeViewListItem> list = new List<SharedWithMeViewListItem>();
				int num = 0;
				int num2 = 0;
				bool flag = false;
				try
				{
					if (string.IsNullOrWhiteSpace(sortFieldName) || list == null)
					{
						throw new ArgumentException("SharedWithViewWorker.MergeAndSortRecentSharedAndSearchItems: invalid input parameter");
					}
					IComparer<SharedWithMeViewListItem> value = null;
					string key = sortFieldName + (isAscendingSort ? "Asc" : "Desc");
					if (C_SharedWithMeComparers.TryGetValue(key, out value) && value != null)
					{
						while (list.Count < offset + rowLimit)
						{
							if (num2 >= recentItems.Count && num >= searchItems.Count)
							{
								break;
							}
							SharedWithMeViewListItem itemToAppend = null;
							if (num2 == 51 && !flag)
							{
								LogMonitorMsg(TaggingUtilities.ReserveTag(6297538u), "SharedWithViewWorker.MergeAndSortRecentSharedAndSearchItems - During merge the index pointer of RSI has moved to {0} where it should not exceed {1}. Consider increase recentItemsCountLimit to a higher value, but make sure it is below {2}.", ULSTraceLevel.High, num2, 50, 450);
								flag = true;
							}
							if (num2 >= recentItems.Count)
							{
								itemToAppend = searchItems[num];
								num++;
							}
							else if (num >= searchItems.Count)
							{
								itemToAppend = recentItems[num2];
								num2++;
							}
							else if (value.Compare(recentItems[num2], searchItems[num]) > 0)
							{
								itemToAppend = searchItems[num];
								num++;
							}
							else
							{
								itemToAppend = recentItems[num2];
								num2++;
							}
							SharedWithMeViewListItem sharedWithMeViewListItem = list.Find((SharedWithMeViewListItem x) => Guid.Parse(x.GetValue("UniqueId")) == Guid.Parse(itemToAppend.GetValue("UniqueId")) && Guid.Parse(x.GetValue("WebId")) == Guid.Parse(itemToAppend.GetValue("WebId")) && Guid.Parse(x.GetValue("SiteId")) == Guid.Parse(itemToAppend.GetValue("SiteId")));
							if (sharedWithMeViewListItem != null)
							{
								dupedRows++;
							}
							else
							{
								list.Add(itemToAppend);
							}
						}
						list.RemoveRange(0, Math.Min(offset, list.Count));
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(5801888u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "SharedWithViewWorker.MergeAndSortRecentSharedAndSearchItems: error merging the SharedWithMeViewListItem, exception: {0}", ex);
				}
				return list;
			}
		}
	}

	private static void SortSharedWithMeList(string keyFieldName, bool isAscendingSort, ref List<SharedWithMeViewListItem> sortedList)
	{
		try
		{
			if (string.IsNullOrWhiteSpace(keyFieldName) || sortedList == null)
			{
				throw new ArgumentException("SharedWithViewWorker.SortSharedWithMeList: invalid input parameter");
			}
			IComparer<SharedWithMeViewListItem> value = null;
			string key = keyFieldName + (isAscendingSort ? "Asc" : "Desc");
			if (C_SharedWithMeComparers.TryGetValue(key, out value) && value != null)
			{
				sortedList.Sort(value);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4997409u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, "SharedWithViewWorker.SortSharedWithMeList: error sorting the SharedWithMeViewListItem, exception: {0}", ex);
		}
	}

	internal static List<SharedWithMeViewListItem> GetSearchResultsAsListItems(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, out int totalRows, string loginName, bool isHighlightsView, bool excludeFolders = false, bool excludeDocuments = false, bool enableDynamicGroups = false)
	{
		using (new SPMonitoredScope("SharedWithMeViewWorker.GetSearchResultsAsListItems"))
		{
			totalRows = 0;
			ResultTableCollection results = (isHighlightsView ? ExecuteSearchHighlightsQuery(offset, rowLimit, loginName) : ExecuteSearchQuery(sortFieldName, isAscendingSort, offset, rowLimit, loginName, excludeFolders, excludeDocuments, enableDynamicGroups));
			return ConvertSearchResultTableToListItems(results, out totalRows);
		}
	}

	internal static List<SharedWithMeViewListItem> GetRecentlySharedAsListItems(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, out int totalRows, string loginName, bool excludeFolders = false, bool excludeDocuments = false)
	{
		checked
		{
			using (new SPMonitoredScope("SharedWithMeViewWorker.GetRecentlySharedAsListItems"))
			{
				totalRows = 0;
				SPListItemCollection sPListItemCollection = null;
				List<SharedWithMeViewListItem> sortedList = new List<SharedWithMeViewListItem>();
				using (new SPSecurity.GrantAdditionalPermissionsInScope(SPBasePermissions.ViewListItems))
				{
					SPList sPList = null;
					if (ServerApplication.IsSPO)
					{
						if (SPContext.Current == null || SPContext.Current.SiteSubscription == null)
						{
							LogMonitorMsg(TaggingUtilities.ReserveTag(5797596u), "SharedWithViewWorker.GetRecentlySharedAsListItems - SPContext.Current is null or SPContext.Current.SiteSubscription is null.", ULSTraceLevel.Unexpected);
							return sortedList;
						}
						try
						{
							sPList = SPTenantStore.LoadFromSiteSubscriptionId(SPContext.Current.SiteSubscription.Id).TryGetList("Recently Shared Items");
						}
						catch (FileNotFoundException ex)
						{
							LogMonitorMsg(TaggingUtilities.ReserveTag(6099866u), "SharedWithViewWorker.GetRecentlySharedAsListItems: Tenant has no fundamental site so list couldn't be retrieved. Exception: {0}", ULSTraceLevel.Unexpected, ex);
						}
					}
					else
					{
						string text = null;
						try
						{
							text = ProfileLoader.GetProfileLoader(SPServiceContext.Current).GetUserProfileManager().MySiteHostUrl;
						}
						catch (Exception ex2)
						{
							LogMonitorMsg(TaggingUtilities.ReserveTag(16831450u), "SharedWithViewWorker.GetRecentlySharedAsListItems: Cannot retrieve MySiteHost url. Exception: {0}", ULSTraceLevel.Unexpected, ex2);
						}
						if (!string.IsNullOrEmpty(text))
						{
							try
							{
								SPSite sPSite = new SPSite(text, SPUserToken.SystemAccount);
								sPList = sPSite.RootWeb.Lists.TryGetList("Recently Shared Items");
							}
							catch (Exception ex3)
							{
								LogMonitorMsg(TaggingUtilities.ReserveTag(16831451u), "SharedWithViewWorker.GetRecentlySharedAsListItems: Cannot retrieve RecentlySharedItems list from MySiteHost. Exception: {0}", ULSTraceLevel.Unexpected, ex3);
							}
						}
					}
					if (sPList == null)
					{
						ULS.SendTraceTag(5797597u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Monitorable, "SharedWithViewWorker.GetRecentlySharedAsListItems: RecentlySharedItems list does not exist.");
					}
					else
					{
						SPUser byLoginNoThrow = sPList.ParentWeb.SiteUsers.GetByLoginNoThrow(loginName);
						if (byLoginNoThrow != null)
						{
							string text2 = "Shared_x0020_With";
							string text3 = "Shared_x0020_Date";
							int num = -1;
							SPQuery sPQuery = new SPQuery();
							sPQuery.Query = string.Format(CultureInfo.InvariantCulture, "<Where><And><In><FieldRef Name=\"{0}\" LookupId=\"TRUE\"/><Values><Value Type=\"Integer\">{1}</Value></Values></In><Gt><FieldRef Name=\"{2}\" /><Value Type=\"DateTime\"><Today OffsetDays=\"{3}\" /></Value></Gt></And></Where>", text2, byLoginNoThrow.ID, text3, num.ToString());
							sPQuery.ViewAttributes = "Scope=\"RecursiveAll\"";
							sPListItemCollection = sPList.GetItems(sPQuery);
							if (sPListItemCollection != null)
							{
								SPWeb web = SPContext.Current.Web;
								for (int i = 0; i < sPListItemCollection.Count; i++)
								{
									try
									{
										string value = ((sPListItemCollection[i]["Prog Id"] == null) ? null : sPListItemCollection[i]["Prog Id"].ToString());
										bool flag = sPListItemCollection[i]["FileSystemObjectType"].ToString() == "Folder" && string.IsNullOrWhiteSpace(value);
										if ((!excludeFolders || !flag) && (!excludeDocuments || flag))
										{
											SharedWithMeViewListItem sharedWithMeViewListItem = new SharedWithMeViewListItem();
											SetSharedWithMeViewListItemValue(web, sharedWithMeViewListItem, sPListItemCollection[i]);
											sortedList.Add(sharedWithMeViewListItem);
										}
									}
									catch (Exception ex4)
									{
										LogMonitorMsg(TaggingUtilities.ReserveTag(5797598u), "SharedWithViewWorker.GetRecentlySharedAsListItems - Failed to convert RSI list item to SharedWithMeViewListItem. Exception: {0}", ULSTraceLevel.Unexpected, ex4);
									}
								}
								totalRows = sortedList.Count;
								SortSharedWithMeList(sortFieldName, isAscendingSort, ref sortedList);
								sortedList.RemoveRange(0, Math.Min(offset, sortedList.Count));
								if (sortedList.Count > rowLimit)
								{
									sortedList.RemoveRange(rowLimit, sortedList.Count - rowLimit);
								}
							}
						}
					}
				}
				return sortedList;
			}
		}
	}

	private static void AddFieldToViewListItem(SharedWithMeViewListItem targetItem, string targetFieldName, string sourceFieldName, SPListItem sourceItem, SPWeb web)
	{
		try
		{
			switch (targetFieldName)
			{
			case "UniqueId":
			case "SiteId":
			case "WebId":
			case "ID":
			case "FileLeafRef":
			case "FileRef":
			case "ParentLink":
			case "ListItemId":
			case "ServerRedirectedURL":
			case "ServerRedirectedEmbedUrl":
			case "ServerRedirectedPreviewUrl":
			case "SiteUrl":
			case "Title":
				if (sourceItem[sourceFieldName] != null)
				{
					targetItem.AddField(targetFieldName, sourceItem[sourceFieldName].ToString());
				}
				break;
			case "Path":
				if (sourceItem[sourceFieldName] != null)
				{
					string text = sourceItem[sourceFieldName].ToString();
					targetItem.AddField(targetFieldName, text);
					string text2 = Path.GetExtension(text);
					if (text2.StartsWith(".", StringComparison.OrdinalIgnoreCase))
					{
						text2 = text2.Substring(1);
					}
					targetItem.AddField("File_x0020_Type", text2);
				}
				break;
			case "Modified":
				if (sourceItem[sourceFieldName] != null)
				{
					targetItem.AddField(targetFieldName, SPUtility.FormatDate(web, (DateTime)sourceItem[sourceFieldName], SPDateFormat.DateTime));
					targetItem.AddField("Modified.FriendlyDisplay", SPRelativeDateTime.GetRelativeDateTimeJavaScriptString(web, DateTime.UtcNow, SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime((DateTime)sourceItem[sourceFieldName]), bIncludeTime: true));
				}
				break;
			case "Editor":
			{
				string fieldName = "SourceItemModifiedBy";
				string fieldValue = (string)sourceItem[fieldName];
				SharedWithMeViewListObject[] userArrayFromFieldValue = GetUserArrayFromFieldValue(fieldValue);
				targetItem.AddFieldAsArray("Editor", userArrayFromFieldValue);
				break;
			}
			case "LinkingUrl":
				if (sourceItem[sourceFieldName] != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeDurableLinks))
				{
					targetItem.AddField(targetFieldName, sourceItem[sourceFieldName].ToString());
				}
				break;
			}
		}
		catch (Exception ex)
		{
			LogMonitorMsg(TaggingUtilities.ReserveTag(5797599u), "SharedWithViewWorker.AddFieldToViewListItem - Failed to set field value for field {0}, exception: {1}", ULSTraceLevel.Unexpected, targetFieldName, ex);
		}
	}

	private static void SetSharedWithMeViewListItemValue(SPWeb web, SharedWithMeViewListItem listItem, SPListItem rsiItem)
	{
		AddFieldToViewListItem(listItem, "ID", "Item Id", rsiItem, web);
		AddFieldToViewListItem(listItem, "SiteId", "SiteId", rsiItem, web);
		AddFieldToViewListItem(listItem, "WebId", "WebId", rsiItem, web);
		AddFieldToViewListItem(listItem, "UniqueId", "ItemUniqueId", rsiItem, web);
		AddFieldToViewListItem(listItem, "ParentLink", "Parent ListView Url", rsiItem, web);
		AddFieldToViewListItem(listItem, "ListItemId", "Item Id", rsiItem, web);
		AddFieldToViewListItem(listItem, "Modified", "Modified", rsiItem, web);
		AddFieldToViewListItem(listItem, "Editor", "Modified By", rsiItem, web);
		AddFieldToViewListItem(listItem, "ServerRedirectedURL", "Server Redirected Url", rsiItem, web);
		AddFieldToViewListItem(listItem, "ServerRedirectedEmbedUrl", "Server Redirected Embed Url", rsiItem, web);
		AddFieldToViewListItem(listItem, "ServerRedirectedPreviewUrl", "Server Redirected Preview Url", rsiItem, web);
		AddFieldToViewListItem(listItem, "SiteUrl", "Site Url", rsiItem, web);
		AddFieldToViewListItem(listItem, "Title", "Title", rsiItem, web);
		AddFieldToViewListItem(listItem, "FileLeafRef", "Title", rsiItem, web);
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeDurableLinks))
		{
			AddFieldToViewListItem(listItem, "LinkingUrl", "LinkingUrl", rsiItem, web);
		}
		string progId = ((rsiItem["Prog Id"] == null) ? null : rsiItem["Prog Id"].ToString());
		AddFileTypeFieldsToListItem(web, listItem, rsiItem["RecentlySharedItemPath"].ToString(), rsiItem["FileSystemObjectType"].ToString() == "Folder", progId);
		listItem.AddField("PermMask", "0x0");
	}

	private static List<SharedWithMeViewListItem> ConvertSearchResultTableToListItems(ResultTableCollection results, out int totalRows)
	{
		List<SharedWithMeViewListItem> list = new List<SharedWithMeViewListItem>();
		totalRows = 0;
		checked
		{
			if (results != null)
			{
				foreach (ResultTable item in results.Filter("TableType", KnownTableTypes.RelevantResults))
				{
					totalRows += item.TotalRows;
					foreach (DataRow row in item.Table.Rows)
					{
						SharedWithMeViewListItem sharedWithMeViewListItem = new SharedWithMeViewListItem();
						foreach (DataColumn column in item.Table.Columns)
						{
							string columnName = column.ColumnName;
							object searchFieldValue = row.ItemArray[column.Ordinal];
							if (columnName != "Path" && columnName != "DefaultEncodingUrl")
							{
								AddSearchFieldToListItem(sharedWithMeViewListItem, columnName, searchFieldValue);
							}
						}
						AddSearchResultFileTypeFieldsToListItem(SPContext.Current.Web, sharedWithMeViewListItem, row);
						sharedWithMeViewListItem.AddField("PermMask", "0x0");
						list.Add(sharedWithMeViewListItem);
					}
				}
			}
			return list;
		}
	}

	private static ResultTableCollection ExecuteSearchHighlightsQuery(int offset, int rowLimit, string loginName)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU22))
		{
			loginName = GetEncodedLoginName(loginName);
		}
		SPWeb web = SPContext.Current.Web;
		string text = (web.IsAppWeb ? web.NonHostHeaderUrl : web.Url);
		using KeywordQuery keywordQuery = new KeywordQuery(SPContext.Current.Site);
		keywordQuery.QueryText = string.Format(CultureInfo.InvariantCulture, "SharedWithUsersOWSUSER:\"{0}\" OR ( path:\"{1}\" AND IsDocument=1 )", new object[2] { loginName, text });
		keywordQuery.ClientType = "GroupHighlights";
		keywordQuery.Id = "GroupHighlightsView";
		SetCommonKeywordQueryProperties("Rank", isAscendingSort: false, offset, rowLimit, keywordQuery);
		IExpFeatureDocViewRanking expFeature = VariantConfiguration.GetExpFeature<IExpFeatureDocViewRanking>(SPContext.Current, ExpFeatureId.HighlightsViewRanking, new KeyValuePair<string, string>[0]);
		if (string.IsNullOrEmpty(expFeature.RankingModelId))
		{
			keywordQuery.RankingModelId = "D4AC6500-D1D0-48AA-86D4-8FE9A57A74AF";
		}
		else
		{
			keywordQuery.RankingModelId = expFeature.RankingModelId;
		}
		ResultTableCollection result = null;
		using (new SPMonitoredScope("SharedWithMeViewWorker.ExecuteSearchHighlightsQuery"))
		{
			SearchExecutor searchExecutor = new SearchExecutor();
			result = searchExecutor.ExecuteQuery_Client(keywordQuery);
		}
		return result;
	}

	private static ResultTableCollection ExecuteSearchQuery(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string loginName, bool excludeFolders = false, bool excludeDocuments = false, bool enableDynamicGroups = false)
	{
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SPX_GU22))
		{
			loginName = GetEncodedLoginName(loginName);
		}
		using KeywordQuery keywordQuery = new KeywordQuery(SPContext.Current.Site);
		string text = "SharedWithUsersOWSUSER:\"" + loginName + "\"";
		if (excludeFolders || excludeDocuments)
		{
			text += (excludeFolders ? " AND IsContainer=0  OR (IsContainer=1 AND ServerRedirectedURL:\"*http*\")" : string.Empty);
			text += (excludeDocuments ? " AND IsContainer=1 AND (NOT ServerRedirectedURL:\"*http*\")" : string.Empty);
		}
		keywordQuery.QueryText = text;
		keywordQuery.ClientType = "DocsSharedWithMe";
		keywordQuery.Id = "SharedWithMeViewWebPart";
		if (enableDynamicGroups)
		{
			keywordQuery.Properties["EnableDynamicGroups"] = true;
		}
		SetCommonKeywordQueryProperties(sortFieldName, isAscendingSort, offset, rowLimit, keywordQuery);
		ResultTableCollection result = null;
		using (new SPMonitoredScope("SharedWithMeViewWorker.ExecuteSearchQuery"))
		{
			SearchExecutor searchExecutor = new SearchExecutor();
			result = searchExecutor.ExecuteQuery_Client(keywordQuery);
		}
		return result;
	}

	private static ResultTableCollection ExecuteSharedWithPersonSearchQuery(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, string userName, string person, string documentLibrary, bool onlyDocuments)
	{
		using KeywordQuery keywordQuery = new KeywordQuery(SPContext.Current.Site);
		keywordQuery.QueryText = string.Format(CultureInfo.InvariantCulture, "((Author=\"{0}\" SharedWithUsersOWSUser:\"{1}\") OR (Author=\"{1}\" SharedWithUsersOWSUser:\"{0}\") OR (SharedWithUsersOWSUser:\"{0}\" AND SharedWithUsersOWSUser:\"{1}\") OR (ModifiedBy=\"{1}\" SharedWithUsersOWSUser:\"{0}\") OR (ModifiedBy=\"{0}\" SharedWithUsersOWSUser:\"{1}\"){2}){3}", person, userName, (!string.IsNullOrWhiteSpace(documentLibrary)) ? string.Format(CultureInfo.InvariantCulture, " OR (Path:\"{0}\")", new object[1] { documentLibrary }) : string.Empty, onlyDocuments ? " AND IsDocument=1" : string.Empty);
		keywordQuery.ClientType = "DocsSharedWithPerson";
		keywordQuery.Id = "DocumentsWebPart";
		if (string.IsNullOrWhiteSpace(sortFieldName))
		{
			sortFieldName = "LastModifiedTime";
		}
		SetCommonKeywordQueryProperties(sortFieldName, isAscendingSort, offset, rowLimit, keywordQuery);
		ResultTableCollection result = null;
		using (new SPMonitoredScope("SharedWithMeViewWorker.ExecuteDocumentsSharedWithPersonSearchQuery"))
		{
			SearchExecutor searchExecutor = new SearchExecutor();
			result = searchExecutor.ExecuteQuery_Client(keywordQuery);
		}
		return result;
	}

	private static string GetEncodedLoginName(string loginName)
	{
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		byte[] bytes = uTF8Encoding.GetBytes(loginName);
		return BitConverter.ToString(bytes).Replace("-", string.Empty);
	}

	private static void SetCommonKeywordQueryProperties(string sortFieldName, bool isAscendingSort, int offset, int rowLimit, KeywordQuery keywordQuery)
	{
		keywordQuery.Culture = SPContext.Current.Web.UICulture;
		keywordQuery.TimeZone = GetUtcTimeZone();
		keywordQuery.StartRow = offset;
		keywordQuery.RowLimit = rowLimit;
		keywordQuery.ProcessBestBets = false;
		keywordQuery.BypassResultTypes = true;
		keywordQuery.EnableInterleaving = false;
		keywordQuery.EnableQueryRules = false;
		keywordQuery.EnableStemming = true;
		keywordQuery.TrimDuplicates = false;
		SortDirection direction = ((!isAscendingSort) ? SortDirection.Descending : SortDirection.Ascending);
		keywordQuery.SortList.Add(sortFieldName, direction);
		keywordQuery.SelectProperties.Add("Author");
		keywordQuery.SelectProperties.Add("ContentTypeId");
		keywordQuery.SelectProperties.Add("IsMyDocuments");
		keywordQuery.SelectProperties.Add("LastModifiedTime");
		keywordQuery.SelectProperties.Add("ListID");
		keywordQuery.SelectProperties.Add("ListItemID");
		keywordQuery.SelectProperties.Add("EditorOWSUSER");
		keywordQuery.SelectProperties.Add("ServerRedirectedURL");
		keywordQuery.SelectProperties.Add("ServerRedirectedEmbedURL");
		keywordQuery.SelectProperties.Add("ServerRedirectedPreviewURL");
		keywordQuery.SelectProperties.Add("SiteID");
		keywordQuery.SelectProperties.Add("WebID");
		keywordQuery.SelectProperties.Add("UniqueID");
		keywordQuery.SelectProperties.Add("SPSiteURL");
		keywordQuery.SelectProperties.Add("Path");
		keywordQuery.SelectProperties.Add("DefaultEncodingUrl");
		keywordQuery.SelectProperties.Add("Title");
		keywordQuery.SelectProperties.Add("ParentLink");
		keywordQuery.SelectProperties.Add("IsContainer");
		keywordQuery.SelectProperties.Add("ProgID");
		if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeDurableLinks))
		{
			keywordQuery.SelectProperties.Add("LinkingUrl");
		}
	}

	private static SPTimeZone GetUtcTimeZone()
	{
		SPTimeZone result = null;
		SPTimeZoneCollection globalTimeZones = SPRegionalSettings.GlobalTimeZones;
		if (globalTimeZones != null)
		{
			foreach (SPTimeZone item in globalTimeZones)
			{
				if (item.ID == 2)
				{
					result = item;
					break;
				}
			}
		}
		return result;
	}

	private static void AddSearchFieldToListItem(SharedWithMeViewListItem listItem, string searchFieldName, object searchFieldValue)
	{
		SPWeb web = SPContext.Current.Web;
		string text = searchFieldValue.ToString();
		switch (searchFieldName)
		{
		case "Author":
		{
			SharedWithMeViewListObject[] userArrayFromFieldValue3 = GetUserArrayFromFieldValue(text);
			listItem.AddFieldAsArray("Author", userArrayFromFieldValue3);
			break;
		}
		case "ContentTypeId":
			listItem.AddField("ContentTypeId", text);
			break;
		case "DocId":
			listItem.AddField("ID", text);
			break;
		case "IsMyDocuments":
			listItem.AddFieldAsBoolean("IsMyDocuments", text);
			break;
		case "ListID":
			listItem.AddField("ListId", text);
			break;
		case "ListItemID":
			listItem.AddField("ListItemId", text);
			break;
		case "LastModifiedTime":
			try
			{
				text = SPUtility.FormatDate(web, (DateTime)searchFieldValue, SPDateFormat.DateTime);
				listItem.AddField("Modified.FriendlyDisplay", SPRelativeDateTime.GetRelativeDateTimeJavaScriptString(web, DateTime.UtcNow, SPContext.Current.RegionalSettings.TimeZone.UTCToLocalTime((DateTime)searchFieldValue), bIncludeTime: true));
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(6342743u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "MySiteDocLib:SharedWithMeViewWorker.AddSearchFieldToListItem:Exception formatting date '" + ((DateTime)searchFieldValue/*cast due to .constrained prefix*/).ToString() + "': " + ex.ToString());
			}
			listItem.AddField("Modified", text);
			break;
		case "EditorOWSUSER":
		{
			SharedWithMeViewListObject[] userArrayFromFieldValue2 = GetUserArrayFromFieldValue(text);
			listItem.AddFieldAsArray("Editor", userArrayFromFieldValue2);
			break;
		}
		case "Path":
		{
			string value2 = MakeServerRelativeUrl(text);
			string text2 = Path.GetExtension(text);
			if (text2.StartsWith(".", StringComparison.OrdinalIgnoreCase))
			{
				text2 = text2.Substring(1);
			}
			listItem.AddField("FileRef", value2);
			listItem.AddField("File_x0020_Type", text2);
			listItem.AddField("Path", text);
			break;
		}
		case "ServerRedirectedURL":
			listItem.AddField("ServerRedirectedURL", text);
			break;
		case "ServerRedirectedEmbedURL":
			listItem.AddField("ServerRedirectedEmbedUrl", text);
			break;
		case "ServerRedirectedPreviewURL":
			listItem.AddField("ServerRedirectedPreviewUrl", text);
			break;
		case "SharedWithInternal":
		{
			SharedWithMeViewListObject[] userArrayFromFieldValue = GetUserArrayFromFieldValue(text);
			listItem.AddFieldAsArray("SharedWithInternal", userArrayFromFieldValue);
			break;
		}
		case "SiteID":
			listItem.AddField("SiteId", text);
			break;
		case "WebID":
			listItem.AddField("WebId", text);
			break;
		case "UniqueID":
			listItem.AddField("UniqueId", text);
			break;
		case "SPSiteURL":
		{
			string value = MakeServerRelativeUrl(text);
			listItem.AddField("SiteUrl", value);
			break;
		}
		case "Title":
			listItem.AddField("Title", SPHttpUtility.HtmlEncode(text));
			break;
		case "ParentLink":
			listItem.AddField("ParentLink", text);
			break;
		case "LinkingUrl":
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeDurableLinks))
			{
				listItem.AddField("LinkingUrl", text);
			}
			break;
		}
	}

	private static void SetDocField(SharedWithMeDocument doc, string fieldName, SharedWithMeViewListObject[] arrayValue)
	{
		switch (fieldName)
		{
		case "Author":
			doc.Authors = GetSharedWithMeDocUserFromUserArray(arrayValue);
			break;
		case "Editor":
			doc.Editors = GetSharedWithMeDocUserFromUserArray(arrayValue);
			break;
		case "SharedWithInternal":
			doc.SharedWithInternal = GetSharedWithMeDocUserFromUserArray(arrayValue);
			break;
		}
	}

	private static void SetDocField(SharedWithMeDocument doc, string fieldName, string fieldValue)
	{
		switch (fieldName)
		{
		case "ContentTypeId":
			doc.ContentTypeId = new SPContentTypeId(fieldValue);
			break;
		case "DocId":
			doc.DocId = fieldValue;
			break;
		case "FileLeafRef":
			doc.FileLeafRef = fieldValue;
			break;
		case "Path":
			doc.UrlPath = fieldValue;
			break;
		case "File_x0020_Type":
			doc.Extension = fieldValue;
			break;
		case "FSObjType":
			doc.IsContainer = fieldValue == "1";
			break;
		case "IsMyDocuments":
			doc.IsMyDocument = bool.Parse(fieldValue);
			break;
		case "ListId":
			doc.ListId = fieldValue;
			break;
		case "ListItemId":
			doc.ListItemId = fieldValue;
			break;
		case "Modified":
			try
			{
				doc.Modified = SPUtility.ParseDate(SPContext.Current.Web, fieldValue, SPDateFormat.DateTime, bToUTC: false);
				break;
			}
			catch (SPException ex)
			{
				doc.Modified = DateTime.MinValue;
				ULS.SendTraceTag(6612549u, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.High, "MySiteDocLib:SharedWithMeViewWorker.SetDocField:Exception formatting date '" + fieldValue + "': " + ex.ToString());
				break;
			}
		case "FileRef":
			doc.FileRef = fieldValue;
			break;
		case "ServerRedirectedURL":
			doc.ServerRedirectedUrl = fieldValue;
			break;
		case "ServerRedirectedEmbedURL":
			doc.ServerRedirectedEmbedUrl = fieldValue;
			break;
		case "ServerRedirectedPreviewURL":
			doc.ServerRedirectedPreviewUrl = fieldValue;
			break;
		case "SiteId":
			doc.SiteId = fieldValue;
			break;
		case "WebId":
			doc.WebId = fieldValue;
			break;
		case "UniqueId":
			doc.UniqueId = fieldValue;
			break;
		case "SiteUrl":
			doc.SiteUrl = fieldValue;
			break;
		case "File_x0020_Type.progid":
			doc.ProgId = fieldValue;
			break;
		case "Title":
			doc.Title = fieldValue;
			break;
		case "ParentLink":
			doc.ParentLink = fieldValue;
			break;
		case "LinkingUrl":
			if (VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.SharedWithMeDurableLinks))
			{
				doc.LinkingUrl = fieldValue;
			}
			break;
		}
	}

	private static IEnumerable<SharedWithMeDocumentUser> GetSharedWithMeDocUserFromUserArray(SharedWithMeViewListObject[] userArray)
	{
		return userArray.Select((SharedWithMeViewListObject user) => new SharedWithMeDocumentUser(user.GetValue("title"), user.GetValue("loginName"), user.GetValue("sip")));
	}

	private static string MakeServerRelativeUrl(string absoluteUrl)
	{
		Uri uri = new Uri(absoluteUrl);
		string text = uri.PathAndQuery;
		if (text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text = text.Substring(0, checked(text.Length - 1));
		}
		return text;
	}

	private static SharedWithMeViewListObject[] GetUserArrayFromFieldValue(string fieldValue)
	{
		List<SharedWithMeViewListObject> list = new List<SharedWithMeViewListObject>();
		string text = ";#";
		string text2 = " | ";
		string[] array = fieldValue.Split(new string[1] { text }, StringSplitOptions.RemoveEmptyEntries);
		checked
		{
			for (int i = 0; i < array.Length; i++)
			{
				string value = "0";
				string[] array2 = array[i].Split(new string[1] { text2 }, StringSplitOptions.None);
				string text3 = string.Empty;
				string value2 = string.Empty;
				string text4 = string.Empty;
				if (array2.Length >= 3)
				{
					text3 = array2[0];
					value2 = array2[1];
					text4 = array2[2];
					string[] array3 = text4.Split(new string[1] { " " }, 2, StringSplitOptions.RemoveEmptyEntries);
					if (array3.Length == 2)
					{
						text4 = array3[1];
					}
				}
				string[] array4 = text3.Split(new string[2] { ";", "   " }, StringSplitOptions.None);
				if (array4.Length > 1)
				{
					text3 = array4[array4.Length - 1];
				}
				if (!string.IsNullOrWhiteSpace(value2))
				{
					SharedWithMeViewListObject sharedWithMeViewListObject = new SharedWithMeViewListObject();
					sharedWithMeViewListObject.AddField("id", value);
					sharedWithMeViewListObject.AddField("value", value2);
					sharedWithMeViewListObject.AddField("title", value2);
					sharedWithMeViewListObject.AddField("loginName", text4);
					sharedWithMeViewListObject.AddField("accountName", text4);
					sharedWithMeViewListObject.AddField("email", text3);
					sharedWithMeViewListObject.AddField("sip", text3);
					list.Add(sharedWithMeViewListObject);
				}
			}
			return list.ToArray();
		}
	}

	private static void AddSearchResultFileTypeFieldsToListItem(SPWeb web, SharedWithMeViewListItem listItem, DataRow resultsRow)
	{
		object obj = resultsRow["Path"];
		object obj2 = resultsRow["DefaultEncodingUrl"];
		object obj3 = resultsRow["IsContainer"];
		object obj4 = null;
		if (resultsRow.Table.Columns.Contains("ProgID"))
		{
			obj4 = resultsRow["ProgID"];
		}
		string empty = string.Empty;
		string progId = ((obj4 != null) ? obj4.ToString() : string.Empty);
		bool flag = obj3 != null && bool.Parse(obj3.ToString());
		empty = ((!flag) ? ((obj2 != null) ? HttpUtility.UrlDecode(obj2.ToString()) : string.Empty) : ((obj != null) ? obj.ToString() : string.Empty));
		listItem.AddField("FileLeafRef", Path.GetFileName(empty));
		AddFileTypeFieldsToListItem(web, listItem, empty, flag, progId);
	}

	private static void AddFileTypeFieldsToListItem(SPWeb web, SharedWithMeViewListItem listItem, string path, bool isFolder, string progId)
	{
		AddSearchFieldToListItem(listItem, "Path", path);
		if (isFolder && string.IsNullOrEmpty(progId))
		{
			listItem.AddField("FSObjType", "1");
			listItem.AddField("HTML_x0020_File_x0020_Type.File_x0020_Type.mapall", string.Empty);
			listItem.AddField("HTML_x0020_File_x0020_Type.File_x0020_Type.mapcon", string.Empty);
			listItem.AddField("HTML_x0020_File_x0020_Type.File_x0020_Type.mapico", string.Empty);
			return;
		}
		listItem.AddField("FSObjType", "0");
		listItem.AddField("File_x0020_Type.url", "FALSE");
		if (string.IsNullOrEmpty(progId))
		{
			string text = Path.GetExtension(path);
			if (text.StartsWith(".", StringComparison.OrdinalIgnoreCase))
			{
				text = text.Substring(1);
			}
			progId = SPUtility.HtmlTransProgID(text);
		}
		listItem.AddField("File_x0020_Type.progid", progId);
		listItem.AddField("File_x0020_Type.mapcon", progId);
		string fileName = Path.GetFileName(path);
		string text2 = SPUtility.MapToControl(web, fileName, progId);
		string text3 = SPUtility.MapToIcon(web, fileName, progId);
		listItem.AddField("HTML_x0020_File_x0020_Type.File_x0020_Type.mapall", text3 + "|" + progId + "|" + text2);
		listItem.AddField("HTML_x0020_File_x0020_Type.File_x0020_Type.mapcon", text2);
		listItem.AddField("HTML_x0020_File_x0020_Type.File_x0020_Type.mapico", text3);
	}

	private static void LogMonitorMsg(uint tag, string message, params object[] data)
	{
		SPReliabilityMonitorBase.WriteRawTag(tag);
		ULS.SendTraceTag(tag, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ULSTraceLevel.Medium, message, data);
	}

	private static void LogMonitorMsg(uint tag, string message, ULSTraceLevel ulsLevel, params object[] data)
	{
		SPReliabilityMonitorBase.WriteRawTag(tag);
		ULS.SendTraceTag(tag, ULSCat.msoulscat_SPS_MySiteDocumentLibrary, ulsLevel, message, data);
	}
}
