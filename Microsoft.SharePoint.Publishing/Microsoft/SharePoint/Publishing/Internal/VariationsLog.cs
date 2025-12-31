using System;
using System.Collections.Generic;
using System.Text;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class VariationsLog : IVariationsLog, IDisposable
{
	private const string VariationsLogListUrlName = "VariationLogs";

	private const string LogListSuccessesInternalName = "Successes";

	private const string LogListErrorsInternalName = "Errors";

	private const string LogListCorrelationInternalName = "CorrelationId";

	private SPSite logSite;

	private SPList logList;

	private SPListItem logItem;

	private List<string> successStrings = new List<string>();

	private List<string> errorStrings = new List<string>();

	private bool autoCommit = true;

	private LongRunningOperationJob.OperationType logType;

	bool IVariationsLog.AutoCommit
	{
		get
		{
			return autoCommit;
		}
		set
		{
			autoCommit = value;
		}
	}

	LongRunningOperationJob.OperationType IVariationsLog.TypeOfOperation
	{
		get
		{
			return logType;
		}
		set
		{
			logType = value;
		}
	}

	private bool IsValid => logItem != null;

	internal VariationsLog(Guid siteId, LongRunningOperationJob.OperationType type, string title)
	{
		logSite = new SPSite(siteId);
		EnsureVariationsLogList();
		if (logList != null)
		{
			logItem = logList.AddItem();
			logItem[SPBuiltInFieldId.Title] = title;
			logItem.Update();
		}
		logType = type;
	}

	private void Close()
	{
		string text = string.Empty;
		if (logSite != null)
		{
			text = logSite.Url;
			logSite.Close();
			logSite = null;
			logList = null;
			logItem = null;
		}
		if (HttpContext.Current == null && !string.IsNullOrEmpty(text))
		{
			LongRunningOperationStatus.PurgeOldEntries(text, "VariationLogs");
		}
	}

	void IDisposable.Dispose()
	{
		Close();
	}

	internal static string VariationsLogListUrl(SPSite site)
	{
		SPList list = null;
		string result = string.Empty;
		if (CommonUtilities.TryGetListByUrl(site.RootWeb, "VariationLogs", out list) && list != null && checkRequiredFields(list))
		{
			result = list.RootFolder.ServerRelativeUrl;
		}
		return result;
	}

	void IVariationsLog.AddSuccess(string successMessage)
	{
		if (IsValid)
		{
			MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("VariationsLog.AddSuccess", 1000u, 1, 1);
			using (monitoredScopeWrapper.CreateScope())
			{
				successStrings.Add(successMessage);
				if (autoCommit)
				{
					logItem["Successes"] = GenerateHtmlList(successStrings);
					logItem.Update();
				}
				return;
			}
		}
		ULS.SendTraceTag(1159513u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "attempt to log the following success string into the variations log list", successMessage);
	}

	void IVariationsLog.AddError(string errorMessage)
	{
		if (IsValid)
		{
			MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("VariationsLog.AddError", 1000u, 1, 1);
			using (monitoredScopeWrapper.CreateScope())
			{
				errorStrings.Add(errorMessage);
				setCorrelationId();
				if (autoCommit)
				{
					logItem["Errors"] = GenerateHtmlList(errorStrings);
					logItem.Update();
				}
				return;
			}
		}
		ULS.SendTraceTag(1159514u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "attempt to log the following error string into the variations log list", errorMessage);
	}

	void IVariationsLog.LogErrors(List<VariationCreateUpdateError> errors)
	{
		if (IsValid)
		{
			MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("VariationsLog.LogErrors", 1000u, 1, 1);
			using (monitoredScopeWrapper.CreateScope())
			{
				foreach (VariationCreateUpdateError error in errors)
				{
					errorStrings.Add(error.ErrorMessage);
				}
				if (errors.Count > 0)
				{
					setCorrelationId();
				}
				logItem["Errors"] = GenerateHtmlList(errorStrings);
				logItem.Update();
				return;
			}
		}
		foreach (VariationCreateUpdateError error2 in errors)
		{
			ULS.SendTraceTag(1159515u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "attempt to log the following error string into the variations log list", error2.ErrorMessage);
		}
	}

	void IVariationsLog.Update()
	{
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("VariationsLog.Update", 1000u, 1, 1);
		using (monitoredScopeWrapper.CreateScope())
		{
			if (logItem != null)
			{
				logItem["Successes"] = GenerateHtmlList(successStrings);
				logItem["Errors"] = GenerateHtmlList(errorStrings);
				logItem.Update();
			}
		}
	}

	void IVariationsLog.CloseSiteAndWeb()
	{
		Close();
	}

	private SPList CreateVariationsLogList()
	{
		SPList sPList = null;
		string text = Resources.GetString("VariationsLogListTitle");
		try
		{
			SPListCollection lists = logSite.RootWeb.Lists;
			bool newListCreated = false;
			sPList = ProvisioningHelper.AddList(lists, "VariationLogs", text, "", WssFeatureIds.CustomList, null, SPListTemplateType.GenericList, out newListCreated);
			sPList.ForceCheckout = false;
			sPList.EnableVersioning = false;
			sPList.EnableFolderCreation = false;
			sPList.EnableDeployWithDependentList = false;
			sPList.Update();
			ProvisioningHelper.DisableCrawlOnList(sPList);
			if (newListCreated)
			{
				SPFieldMultiLineText sPFieldMultiLineText = null;
				sPList.Fields.Add("Successes", SPFieldType.Note, bRequired: false);
				sPFieldMultiLineText = sPList.Fields["Successes"] as SPFieldMultiLineText;
				sPFieldMultiLineText.Title = "$Resources:cmscore,LogListSuccessesDisplayName";
				sPFieldMultiLineText.RichText = true;
				sPFieldMultiLineText.RichTextMode = SPRichTextMode.Compatible;
				sPFieldMultiLineText.Update();
				sPList.Fields.Add("Errors", SPFieldType.Note, bRequired: false);
				sPFieldMultiLineText = sPList.Fields["Errors"] as SPFieldMultiLineText;
				sPFieldMultiLineText.Title = "$Resources:cmscore,LogListErrorsDisplayName";
				sPFieldMultiLineText.RichText = true;
				sPFieldMultiLineText.RichTextMode = SPRichTextMode.Compatible;
				sPFieldMultiLineText.Update();
				sPList.Fields.Add("CorrelationId", SPFieldType.Text, bRequired: false);
				SPField sPField = sPList.Fields["CorrelationId"];
				sPField.Title = "$Resources:cmscore,LogListCorrelationDisplayName";
				sPField.Indexed = true;
				sPField.Update();
				SPView defaultView = sPList.DefaultView;
				if (defaultView != null)
				{
					ULS.SendTraceTag(1159516u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Adding cache fields to page layouts.");
					SPViewFieldCollection viewFields = defaultView.ViewFields;
					SPFieldDateTime sPFieldDateTime = sPList.Fields[SPBuiltInFieldId.Created] as SPFieldDateTime;
					sPFieldDateTime.FriendlyDisplayFormat = SPDateTimeFieldFriendlyFormatType.Disabled;
					sPFieldDateTime.Update();
					viewFields.Add(sPFieldDateTime);
					sPFieldDateTime = sPList.Fields[SPBuiltInFieldId.Modified] as SPFieldDateTime;
					sPFieldDateTime.FriendlyDisplayFormat = SPDateTimeFieldFriendlyFormatType.Disabled;
					sPFieldDateTime.Update();
					viewFields.Add(sPFieldDateTime);
					viewFields.Add("Successes");
					viewFields.Add("Errors");
					viewFields.Add("CorrelationId");
					defaultView.Query = "<OrderBy><FieldRef Name='ID' Ascending='False'/></OrderBy>";
					defaultView.Update();
				}
			}
			ULS.SendTraceTag(1159517u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Root '{0}' list created.", text);
		}
		catch (Exception ex)
		{
			if (CommonUtilities.IsFatalException(ex))
			{
				throw;
			}
			ULS.SendTraceTag(1159518u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "Exception {0} when attempting to create list {1} in {2}", ex.ToString(), text, logSite.Url.ToString());
		}
		return sPList;
	}

	private static bool checkRequiredFields(SPList list)
	{
		bool result = false;
		if (list.Fields.ContainsField("Successes") && list.Fields.ContainsField("Errors"))
		{
			result = true;
		}
		return result;
	}

	private void EnsureVariationsLogList()
	{
		if (!CommonUtilities.TryGetListByUrl(logSite.RootWeb, "VariationLogs", out logList))
		{
			logList = CreateVariationsLogList();
		}
		else if (!checkRequiredFields(logList))
		{
			ULS.SendTraceTag(1159519u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "List {0} in site {1}, ID {2} doesn't have fields for logging success/errors - can't log variations operations", "VariationLogs", logSite.Url.ToString(), logSite.ID.ToString());
			logList = null;
		}
	}

	private static string GenerateHtmlList(List<string> unencodedStrings)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<ul>");
		foreach (string unencodedString in unencodedStrings)
		{
			stringBuilder.Append("<li>");
			stringBuilder.Append(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(unencodedString));
			stringBuilder.Append("</li>");
		}
		stringBuilder.Append("</ul>");
		return stringBuilder.ToString();
	}

	private void setCorrelationId()
	{
		if (logItem.Fields.ContainsField("CorrelationId") && string.IsNullOrEmpty(logItem["CorrelationId"] as string))
		{
			Guid guid = ULS.CorrelationGetVisibleID();
			if (!guid.Equals(Guid.Empty))
			{
				logItem["CorrelationId"] = guid.ToString();
			}
		}
	}
}
