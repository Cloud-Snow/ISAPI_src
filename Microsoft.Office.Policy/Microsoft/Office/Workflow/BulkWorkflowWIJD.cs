using System;
using System.Collections;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.SearchAndProcess;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowUtil;

namespace Microsoft.Office.Workflow;

/// <summary>Used to create work item timer jobs that are used to update a collection of workflows.</summary>
[Guid("609a42eb-6701-46b4-a68a-6c6bf0e99745")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class BulkWorkflowWIJD : SPWorkItemJobDefinition
{
	internal const string JobName = "BulkWorkflow";

	private SearchAndProcessWIJD.SearchAndProcessWorkItemCoreState m_timerJobState;

	public override bool EnableBackup => true;

	public override string DisplayName => Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_Title);

	public override string Description => Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_Description);

	/// <summary>Returns the type of the bulk workflow work item.</summary>
	/// <returns>Always returns a GUID value of "0bc7de05-bb37-4748-bae6-cde15b674fc1."</returns>
	public static Guid BulkWorkflowWIType => new Guid("0bc7de05-bb37-4748-bae6-cde15b674fc1");

	/// <summary>The name of the bulk workflow timer job. </summary>
	/// <returns>Always returns a string value of BulkWorkflow.</returns>
	public static string BulkWorkflowJobName => "BulkWorkflow";

	/// <summary>Gets the title of the bulk workflow job definition.</summary>
	/// <returns>A string value that contains the title of the bulk workflow job definition.</returns>
	public static string BulkWorkflowTitle => Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_Title);

	/// <summary>Initializes a new instance of the BulkWorklowWIJD class.</summary>
	public BulkWorkflowWIJD()
	{
	}

	/// <summary>Initializes a new instance of the BulkWorklowWIJD class.</summary>
	/// <param name="webApplication">The url of the Web application that contains the collection of workflows for bulk processing.</param>
	public BulkWorkflowWIJD(SPWebApplication webApplication)
		: base(BulkWorkflowJobName, webApplication)
	{
	}

	/// <summary>Returns the value from BulkWorkflowWIType.</summary>
	/// <returns>Returns a GUID that specifies the type of a specified work item.</returns>
	public override Guid WorkItemType()
	{
		return BulkWorkflowWIType;
	}

	public override void Execute(SPJobState jobState)
	{
		DateTime now = DateTime.Now;
		ULS.SendTraceTag(1634693988u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "'Bulk Workflow' Timer Job has started", null);
		m_timerJobState = new SearchAndProcessWIJD.SearchAndProcessWorkItemCoreState();
		try
		{
			base.Execute(jobState);
		}
		finally
		{
			m_timerJobState.Dispose();
			m_timerJobState = null;
		}
		DateTime now2 = DateTime.Now;
		ULS.SendTraceTag(1634693989u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "'Bulk Workflow' Timer Job has finished.\nTime Spent: {0}", now2.Subtract(now).ToString());
	}

	protected override bool ProcessWorkItem(SPContentDatabase db, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		TimerJobUtility timerJobUtility = new TimerJobUtility("'Bulk Workflow' Timer Job", jobState);
		return timerJobUtility.ProcessWorkItem(workItems, workItem, m_timerJobState, delegate(SPWorkItem wi, WorkItemTimerJobState timerJobState)
		{
			CultureUtility.RunWithWebCulture(timerJobState.Web, delegate
			{
				ProcessWorkItemCore(wi, (SearchAndProcessWIJD.SearchAndProcessWorkItemCoreState)timerJobState);
			});
		});
	}

	private static void ProcessWorkItemCore(SPWorkItem wi, SearchAndProcessWIJD.SearchAndProcessWorkItemCoreState timerJobState)
	{
		try
		{
			BulkWorkflowWorkItem bulkWorkflowWorkItem = BulkWorkflowWorkItem.Deserialize(wi.TextPayload);
			SPUser user = timerJobState.User;
			string email = user.Email;
			string emailStyles = timerJobState.EmailStyles;
			using SPSite sPSite = new SPSite(wi.SiteId, user.UserToken);
			using SPWeb sPWeb = sPSite.OpenWeb(wi.WebId);
			SPWorkflowTemplate sPWorkflowTemplate = sPWeb.WorkflowTemplates[bulkWorkflowWorkItem.WorkflowTemplateId];
			string strTaskFormName = (string)sPWorkflowTemplate["Task" + bulkWorkflowWorkItem.TaskType.ToString(CultureInfo.InvariantCulture) + "_BulkActionableFormName"];
			string name = sPWorkflowTemplate.Name;
			SPWorkflowAssociation sPWorkflowAssociation = null;
			Guid empty = Guid.Empty;
			SPWorkflow sPWorkflow = null;
			int num = 0;
			Hashtable hashtable = new Hashtable();
			Guid empty2 = Guid.Empty;
			StringBuilder stringBuilder = null;
			StringBuilder stringBuilder2 = null;
			int num2 = 0;
			int num3 = 0;
			SPListItemCollectionPosition pos = null;
			do
			{
				ArrayList filtersList = new ArrayList();
				SPListItemCollection listItems = BulkWrkTaskUtil.GetListItems(bulkWorkflowWorkItem.GetQueryString(), sPWeb, ref pos, ref filtersList, wi.Created);
				if (stringBuilder == null)
				{
					stringBuilder = EmailBodyHeaderStart(emailStyles, sPWeb, filtersList, strTaskFormName, name, bulkWorkflowWorkItem, wi.Created);
				}
				foreach (SPListItem item in listItems)
				{
					empty = new Guid((string)item["WorkflowInstanceID"]);
					num = (int)item["TaskType"];
					sPWorkflow = new SPWorkflow(sPWeb, empty);
					empty2 = sPWorkflow.AssociationId;
					if (!hashtable.Contains(empty2))
					{
						sPWorkflowAssociation = sPWorkflow.ParentAssociation;
						hashtable[empty2] = sPWorkflowAssociation;
					}
					else
					{
						sPWorkflowAssociation = (SPWorkflowAssociation)hashtable[empty2];
					}
					if (!(sPWorkflowAssociation.BaseId == bulkWorkflowWorkItem.WorkflowTemplateId) || num != bulkWorkflowWorkItem.TaskType)
					{
						continue;
					}
					num2++;
					string fieldValue = (string)item[SPBuiltInFieldId.WorkflowLink];
					SPFieldUrlValue sPFieldUrlValue = new SPFieldUrlValue(fieldValue);
					string description = sPFieldUrlValue.Description;
					string url = sPFieldUrlValue.Url;
					string strItem = "<A HREF='" + url + "'>" + description + "</A>";
					bool flag = false;
					string text = string.Empty;
					Hashtable hashtable2 = XmlUtil.XmlToHashtable(bulkWorkflowWorkItem.FormData);
					FormUtil.ConvertToWSSTypes(item, hashtable2);
					try
					{
						flag = SPWorkflowTask.AlterTask(item, hashtable2, fSynchronous: true);
					}
					catch (Exception ex)
					{
						flag = false;
						text = ex.Message;
					}
					if (!flag)
					{
						num3++;
						if (num3 == 1)
						{
							stringBuilder2 = EmailBodyTableStart();
						}
						if (string.IsNullOrEmpty(text))
						{
							text = Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_TaskFailure);
						}
						EmailBodyTableAddRow(stringBuilder2, strItem, Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_Error), text, num2 % 2);
					}
				}
			}
			while (pos != null);
			if (num2 == 0)
			{
				EmailBodyShortFinish(stringBuilder, sPWeb, num2, num3, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_NoBulkActionableTasks));
				Utility.EmailBodyClose(stringBuilder, sPWeb);
				Utility.SendEmail(sPSite.WebApplication, bulkWorkflowWorkItem.UsersToNotify, email, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_EmailNotification), stringBuilder.ToString(), bIsBodyHtml: true);
			}
			else if (num3 == 0)
			{
				string strMessage = ((num2 == 1) ? Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_SuccessfulCompletionSingular) : string.Format(CultureInfo.InvariantCulture, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_SuccessfulCompletionPlural), new object[1] { num2 }));
				EmailBodyShortFinish(stringBuilder, sPWeb, num2, num3, strMessage);
				Utility.EmailBodyClose(stringBuilder, sPWeb);
				Utility.SendEmail(sPSite.WebApplication, bulkWorkflowWorkItem.UsersToNotify, email, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_EmailNotification), stringBuilder.ToString(), bIsBodyHtml: true);
			}
			else
			{
				EmailBodyHeaderFinish(stringBuilder, num2, num3, sPWeb);
				stringBuilder.Append(stringBuilder2.ToString());
				Utility.EmailBodyFrameEnd(stringBuilder);
				Utility.EmailBodyClose(stringBuilder, sPWeb);
				Utility.SendEmail(sPSite.WebApplication, bulkWorkflowWorkItem.UsersToNotify, email, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_EmailNotification), stringBuilder.ToString(), bIsBodyHtml: true);
			}
		}
		catch (Exception ex2)
		{
			ULSEvent.eventExceptionInWorkflowBulkTaskCompletion.Send(ex2.Message, ex2.StackTrace);
		}
	}

	private static StringBuilder EmailBodyHeaderStart(string strStyles, SPWeb web, ArrayList filtersList, string strTaskFormName, string strTemplateName, BulkWorkflowWorkItem bwwi, DateTime workItemCreated)
	{
		StringBuilder stringBuilder = Utility.EmailBodyStart(strStyles, web);
		Utility.AddEmailTitle(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_Title));
		Utility.EmailBodyFrameStart(stringBuilder);
		Utility.EmailBodyHeaderFrameStart(stringBuilder);
		Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_WFTemplateName), SPHttpUtility.HtmlEncode(strTemplateName));
		Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_TaskName), SPHttpUtility.HtmlEncode(strTaskFormName));
		string uriString = bwwi.GetQueryString()["Source"];
		Uri uri = new Uri(uriString);
		Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_TaskListName), "<A HREF='" + uri.GetLeftPart(UriPartial.Path) + "'>" + uri.GetLeftPart(UriPartial.Path) + "</A>");
		for (int i = 0; i < filtersList.Count; i++)
		{
			FilterField filterField = (FilterField)filtersList[i];
			Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_FilterField), SPHttpUtility.HtmlEncode(filterField.DisplayName));
			Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_FilterValue), SPHttpUtility.HtmlEncode(filterField.Value));
		}
		Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJd_ProcessedBefore), web.RegionalSettings.TimeZone.UTCToLocalTime(workItemCreated).ToString());
		Utility.EmailBodyHeaderAddField(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_StartedAt), web.RegionalSettings.TimeZone.UTCToLocalTime(DateTime.UtcNow).ToString());
		return stringBuilder;
	}

	private static void EmailBodyHeaderFinish(StringBuilder sbEmailBody, int cItemsProcessed, int cItemsFailed, SPWeb web)
	{
		Utility.EmailBodyHeaderAddField(sbEmailBody, Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_CompletedAt), web.RegionalSettings.TimeZone.UTCToLocalTime(DateTime.UtcNow).ToString());
		Utility.EmailBodyHeaderAddField(sbEmailBody, Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_ItemsProcessed), cItemsProcessed.ToString(CultureInfo.CurrentCulture));
		Utility.EmailBodyHeaderAddField(sbEmailBody, Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_ItemsFailed), cItemsFailed.ToString(CultureInfo.CurrentCulture));
		Utility.EmailBodyHeaderFrameEnd(sbEmailBody);
	}

	private static void EmailBodyShortFinish(StringBuilder sbEmailBody, SPWeb web, int cProcessed, int cFailed, string strMessage)
	{
		EmailBodyHeaderFinish(sbEmailBody, cProcessed, cFailed, web);
		Utility.EmailBodyErrorMsg(sbEmailBody, strMessage);
		Utility.EmailBodyFrameEnd(sbEmailBody);
	}

	private static StringBuilder EmailBodyTableStart()
	{
		StringBuilder stringBuilder = new StringBuilder();
		EmailBodyTableAddRow(stringBuilder, Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_Items), Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_Result), Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_Message), 2);
		return stringBuilder;
	}

	private static void EmailBodyTableAddRow(StringBuilder sbEmailBodyTable, string strItem, string strResult, string strMessage, int styleID)
	{
		string text;
		string text2;
		switch (styleID)
		{
		case 0:
			text = "vb";
			text2 = "digestlabel";
			break;
		case 1:
			text = "altvb";
			text2 = "altdigestlabel";
			break;
		case 2:
			text = "vh";
			text2 = "vh";
			break;
		default:
			text = "vh";
			text2 = "vh";
			break;
		}
		Utility.EmailBodyTableRowStart(sbEmailBodyTable);
		Utility.EmailBodyTableAddCol(sbEmailBodyTable, "class=noheight", "&nbsp;");
		Utility.EmailBodyTableAddCol(sbEmailBodyTable, "class=" + text2 + " colSpan=2", strItem);
		Utility.EmailBodyTableAddCol(sbEmailBodyTable, "class=" + text, strResult);
		Utility.EmailBodyTableAddCol(sbEmailBodyTable, "class=" + text, strMessage);
		Utility.EmailBodyTableAddCol(sbEmailBodyTable, "class=noheight", "&nbsp;");
		Utility.EmailBodyTableRowEnd(sbEmailBodyTable);
	}
}
