using System;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync.Internal;

internal static class SyndicationUtility
{
	internal const int LogEntryCountLimit = 10000;

	internal const string FieldNamePublishedObjectName = "PublishedObjectName";

	internal const string FieldNameFailureStage = "Failure Stage";

	internal const string FieldNameFailureMessage = "Failure Message";

	internal const string FieldNameFailureTime = "Failure Time";

	private const int MaxTPTextLength = 255;

	internal static Guid FieldIdPublishedObjectName = new Guid("0DCC80E6-0DBC-43ec-8898-EDFA079CC090");

	internal static Guid FieldIdFailureStage = new Guid("66588628-AE45-4b6f-86E9-EE2D99A1036A");

	internal static Guid FieldIdFailureMessage = new Guid("C480765A-ECF5-463c-9020-1C8484FBEDBF");

	internal static Guid FieldIdFailureTime = new Guid("5535830C-8ED2-420c-8712-D6E51D9D17C4");

	internal static bool IsHubSite(Uri hubUri, Uri targetUri)
	{
		CommonUtilities.ConfirmNotNull(hubUri, "hubUri");
		CommonUtilities.ConfirmNotNull(targetUri, "targetUri");
		bool flag = hubUri.Equals(targetUri);
		if (!flag)
		{
			string text = hubUri.ToString();
			string text2 = targetUri.ToString();
			text = text.TrimEnd('/');
			text2 = text2.TrimEnd('/');
			flag = text.Equals(text2, StringComparison.OrdinalIgnoreCase);
		}
		return flag;
	}

	internal static string GetReadableStatus(SyndicationStatus status)
	{
		string text = null;
		switch (status)
		{
		case SyndicationStatus.Publishing:
			return Resources.GetString("ErrorStagePublishing");
		case SyndicationStatus.ContentTypeSealing:
			return Resources.GetString("ErrorStageSealing");
		case SyndicationStatus.ContentTypeUnsharing:
			return Resources.GetString("ErrorStageUnseal");
		case SyndicationStatus.Importing:
		case SyndicationStatus.ImportingContentType:
		case SyndicationStatus.ImportingNonContentType:
			return Resources.GetString("ErrorStageImport");
		case SyndicationStatus.PackageRetrieving:
			return Resources.GetString("ErrorStagePackageRetrieving");
		case SyndicationStatus.PreCheck:
			return Resources.GetString("ErrorStagePreCheck");
		case SyndicationStatus.SiteRefreshing:
			return Resources.GetString("ErrorStageSiteRefreshing");
		case SyndicationStatus.WorkflowImporting:
			return Resources.GetString("ErrorStageWorkflowImporting");
		case SyndicationStatus.TimeStampRetrieving:
			return Resources.GetString("ErrorStageTimeStampRetrieving");
		case SyndicationStatus.TimeStampUpdating:
			return Resources.GetString("ErrorStageTimeStampUpdating");
		case SyndicationStatus.LogTrimming:
			return Resources.GetString("ErrorLogTrimming");
		case SyndicationStatus.LogSynchronizing:
			return Resources.GetString("ErrorStageLogSynchronizing");
		case SyndicationStatus.Unpublishing:
			return Resources.GetString("ErrorStageUnpublishing");
		case SyndicationStatus.Failed:
			return Resources.GetString("ErrorStageFailed");
		case SyndicationStatus.Succeeded:
			return Resources.GetString("ErrorStageSucceeded");
		case SyndicationStatus.None:
			return Resources.GetString("ErrorStageNone");
		default:
			return Resources.GetString("ErrorStageNoInfo");
		}
	}

	internal static SPList GetLogList(SPWeb rootWeb, bool isApplicationLog)
	{
		string listName = (isApplicationLog ? "ContentTypeAppLog" : "ContentTypeSyncLog");
		string listSiteRelativeUrl = GetListSiteRelativeUrl(rootWeb, listName);
		return GetListIfExists(rootWeb, listSiteRelativeUrl);
	}

	internal static string GetListSiteRelativeUrl(SPWeb rootWeb, string listName)
	{
		string text = rootWeb.ServerRelativeUrl;
		if (text.EndsWith("/", StringComparison.OrdinalIgnoreCase))
		{
			text = text.Substring(0, checked(text.Length - 1));
		}
		return text + "/Lists/" + listName;
	}

	internal static SPList GetListIfExists(SPWeb rootWeb, string listSiteRelativeUrl)
	{
		SPList sPList = null;
		try
		{
			return rootWeb.GetList(listSiteRelativeUrl);
		}
		catch (FileNotFoundException)
		{
			return null;
		}
	}

	internal static void AddFieldIfNotExisting(SPList list, Guid fieldId, string fieldName, string fieldDisplayName, SPFieldType fieldType, bool isRequired)
	{
		AddFieldIfNotExisting(list, fieldId, fieldName, fieldDisplayName, fieldType, isRequired, isIndexed: false);
	}

	internal static void AddFieldIfNotExisting(SPList list, Guid fieldId, string fieldName, string fieldDisplayName, SPFieldType fieldType, bool isRequired, bool isIndexed)
	{
		SPField sPField = null;
		try
		{
			sPField = list.Fields[fieldId];
		}
		catch (ArgumentException)
		{
			sPField = null;
		}
		if (sPField == null)
		{
			list.Fields.AddFieldAsXml(GetListFieldXml(fieldName, fieldDisplayName, fieldType, isRequired, fieldId, isIndexed), addToDefaultView: true, SPAddFieldOptions.AddFieldInternalNameHint | SPAddFieldOptions.AddFieldCheckDisplayName);
		}
	}

	internal static string GetListFieldXml(string fieldName, string displayName, SPFieldType fieldType, bool isRequired, Guid fieldId, bool isIndexed)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "<Field Name=\"{0}\" StaticName=\"{0}\" DisplayName=\"{1}\" Type=\"{2}\"  Required=\"{3}\" ID=\"{4}\" Indexed=\"{5}\" SourceID=\"http://schemas.microsoft.com/sharepoint/v3\" ", fieldName, displayName, fieldType.ToString(), isRequired ? "TRUE" : "FALSE", fieldId.ToString("D"), isIndexed ? "TRUE" : "FALSE");
		stringBuilder.AppendFormat(CultureInfo.InvariantCulture, "></Field>");
		return stringBuilder.ToString();
	}

	internal static void RemoveList(SPWeb rootWeb, string listName)
	{
		string listSiteRelativeUrl = GetListSiteRelativeUrl(rootWeb, listName);
		SPList listIfExists = GetListIfExists(rootWeb, listSiteRelativeUrl);
		if (listIfExists != null)
		{
			if (!listIfExists.AllowDeletion)
			{
				listIfExists.AllowDeletion = true;
				listIfExists.Update();
			}
			listIfExists.Delete();
		}
		else
		{
			ULS.SendTraceTag(947531824u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "The list {0} does not exist when MetadataHub feature is deactivated.", listName);
		}
	}

	internal static void TrimLogList(SPList logList)
	{
		checked
		{
			if (logList.ItemCount >= 10000)
			{
				int itemCountToDelete = logList.ItemCount - 8750;
				ContentIterator iterator = new ContentIterator();
				SPQuery sPQuery = new SPQuery();
				sPQuery.Query = ContentIterator.ItemEnumerationOrderByID;
				sPQuery.RowLimit = 200u;
				int count = 0;
				iterator.ProcessListItems(logList, sPQuery, fIterateInReverseOrder: false, delegate(SPListItem item)
				{
					item.Delete();
					count++;
					iterator.Cancel = count >= itemCountToDelete;
				}, (SPListItem item, Exception e) => true);
			}
		}
	}

	internal static bool ShouldCheckDocIdFeature(SPContentTypeId contentTypeId)
	{
		return contentTypeId.IsChildOf(SPBuiltInContentTypeId.Document) || contentTypeId.IsChildOf(ContentTypeIds.DocumentSet);
	}

	internal static bool ShouldCheckDocsetFeature(SPContentTypeId contentTypeId, SPSite targetSite)
	{
		bool result = contentTypeId.IsChildOf(ContentTypeIds.DocumentSet);
		SPFeature sPFeature = targetSite.Features[Microsoft.Office.Server.Internal.FeatureIds.DocumentSet];
		if (sPFeature == null)
		{
			result = false;
		}
		return result;
	}

	internal static void EnsureLogListExists(SPWeb rootWeb, bool isApplicationLog)
	{
		SPList logList = GetLogList(rootWeb, isApplicationLog);
		if (logList == null)
		{
			bool allowUnsafeUpdates = rootWeb.AllowUnsafeUpdates;
			try
			{
				rootWeb.AllowUnsafeUpdates = true;
				MetadataHubFeatureReceiver.EnsureLogList(rootWeb, isApplicationLog);
			}
			finally
			{
				rootWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	internal static void AssignValueToMessageField(SPListItem item, string value)
	{
		if (value.Length > 255)
		{
			value = value.Substring(0, 255);
		}
		item[FieldIdFailureMessage] = value;
	}
}
