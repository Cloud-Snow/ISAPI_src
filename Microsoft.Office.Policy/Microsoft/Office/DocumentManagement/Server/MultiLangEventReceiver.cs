using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.DocumentManagement.Server;

/// <summary>Receives item events for multilanguage document libraries.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MultiLangEventReceiver : SPItemEventReceiver
{
	private const string LANGUAGE = "Language";

	private const string BaseDocumentVersion = "TranslationBaseDocumentVersion";

	private const string TranslationStatus = "Translation Status";

	private const string TaskPlaceholderDocListItemID = "PlaceholderDocListItemID";

	private const string TaskStatus = "TaskStatus";

	private const string TaskStatusCancelled = "Cancelled";

	private const int SYSTEM_ACCOUNT_ID = 1073741823;

	private static readonly Guid WorkflowTemplateBaseID = new Guid("B4154DF4-CC53-4C4F-ADEF-1ECF0B7417F6");

	/// <summary>Registers the multilanguage event receiver for the specified list.</summary>
	/// <param name="list">A list on a SharePoint site.</param>
	public static void Register(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (list.EventReceivers == null)
		{
			throw new ArgumentException("list");
		}
		list.EventReceivers.Add(SPEventReceiverType.ItemFileMoved, Utility.PolicyAssemblyFullyQualifiedName, typeof(MultiLangEventReceiver).FullName);
		list.EventReceivers.Add(SPEventReceiverType.ItemDeleting, Utility.PolicyAssemblyFullyQualifiedName, typeof(MultiLangEventReceiver).FullName);
		list.EventReceivers.Add(SPEventReceiverType.ItemUpdated, Utility.PolicyAssemblyFullyQualifiedName, typeof(MultiLangEventReceiver).FullName);
	}

	/// <summary>Occurs after a file is moved.  </summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPItemEventProperties" /> object that represents properties of the event handler. </param>
	public override void ItemFileMoved(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.ListItem == null)
		{
			throw new ArgumentNullException("properties.ListIem");
		}
		try
		{
			SPWeb web = properties.ListItem.Web;
			string text = FixUrl(web, properties.BeforeUrl);
			string strUrl = FixUrl(web, properties.AfterUrl);
			SPFile file = web.GetFile(text);
			if (!file.Exists)
			{
				SPFile file2 = web.GetFile(strUrl);
				SPListItem item = file2.Item;
				string fileName = Path.GetFileName(text);
				string name = file2.Name;
				if (string.Compare((string)item["TranslationBaseDocument"], fileName, StringComparison.OrdinalIgnoreCase) == 0)
				{
					SPList parentList = properties.ListItem.ParentList;
					UpdateItemsForBaseDoc(fileName, name, web, parentList, file2.ParentFolder);
				}
			}
		}
		catch (Exception)
		{
			throw;
		}
	}

	/// <summary>Occurs before an existing item is completely deleted.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPItemEventProperties" /> object that represents properties of the event handler. </param>
	public override void ItemDeleting(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		try
		{
			EventReceiverUtility.RunItemEventReceiver("MultiLangEventReceiver.ItemDeleting", properties, delegate(SPListItem item)
			{
				SPFile file = item.File;
				if (file.Exists)
				{
					SPListItem baseDocListItem = GetBaseDocListItem(item.Web, file);
					if (baseDocListItem != null)
					{
						SPWorkflow runningTranslationWorkflow = GetRunningTranslationWorkflow(item.Web.Site, baseDocListItem);
						if (runningTranslationWorkflow != null)
						{
							SPWorkflowTaskCollection tasks = runningTranslationWorkflow.Tasks;
							for (int num = tasks.Count - 1; num >= 0; num--)
							{
								SPWorkflowTask task = tasks[num];
								Hashtable extendedPropertiesAsHashtable = SPWorkflowTask.GetExtendedPropertiesAsHashtable(task);
								int num2 = 0;
								try
								{
									num2 = int.Parse((string)extendedPropertiesAsHashtable["PlaceholderDocListItemID"], CultureInfo.InvariantCulture);
								}
								catch (Exception ex3)
								{
									if (!(ex3 is ArgumentNullException) && !(ex3 is FormatException) && !(ex3 is OverflowException))
									{
										throw;
									}
									num2 = 0;
								}
								if (num2 == item.ID)
								{
									SPWorkflowTask.AlterTask(task, new Hashtable { ["TaskStatus"] = "Cancelled" }, fSynchronous: true);
								}
							}
						}
					}
				}
			});
		}
		catch (SPException)
		{
		}
		catch (ArgumentException)
		{
		}
	}

	/// <summary>Occurs after an existing item is changed, for example, when the user changes data in one or more fields.</summary>
	/// <param name="properties">An <see cref="T:Microsoft.SharePoint.SPItemEventProperties" /> object that represents properties of the event handler. </param>
	public override void ItemUpdated(SPItemEventProperties properties)
	{
		bool eventFiringEnabled = base.EventFiringEnabled;
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.CurrentUserId == 1073741823 || (properties.BeforeProperties != null && string.IsNullOrEmpty((string)properties.BeforeProperties["vti_sourcecontrolcheckedoutby"])))
		{
			return;
		}
		if (properties.ListItem == null)
		{
			throw new ArgumentNullException("properties.ListItem");
		}
		try
		{
			SPWeb sPWeb = properties.OpenWeb();
			SPSite site = sPWeb.Site;
			SPFile file = properties.ListItem.File;
			if (!file.Exists)
			{
				return;
			}
			SPListItem baseDocListItem = GetBaseDocListItem(sPWeb, file);
			if (baseDocListItem == null)
			{
				return;
			}
			SPWorkflow sPWorkflow = GetRunningTranslationWorkflow(site, baseDocListItem);
			if (sPWorkflow == null)
			{
				sPWorkflow = GetLastCompletedTranslationWorkflow(site, baseDocListItem);
				if (sPWorkflow != null && file.CheckedOutDate > sPWorkflow.Modified)
				{
					sPWorkflow = null;
				}
			}
			if (sPWorkflow == null || properties.BeforeProperties == null)
			{
				return;
			}
			SPListItem listItem = properties.ListItem;
			if (listItem != null)
			{
				object obj = properties.BeforeProperties["Translation Status"];
				object obj2 = properties.BeforeProperties["TranslationBaseDocumentVersion"];
				if (obj != null)
				{
					listItem["Translation Status"] = obj;
				}
				if (obj2 != null)
				{
					listItem["TranslationBaseDocumentVersion"] = obj2;
				}
				base.EventFiringEnabled = false;
				listItem.SystemUpdate();
			}
		}
		catch (SPException)
		{
		}
		catch (ArgumentException)
		{
		}
		finally
		{
			base.EventFiringEnabled = eventFiringEnabled;
		}
	}

	private static SPListItem GetBaseDocListItem(SPWeb web, SPFile filePlaceholderDoc)
	{
		SPListItem item = filePlaceholderDoc.Item;
		string text = (string)item["TranslationBaseDocument"];
		if (string.IsNullOrEmpty(text) || string.Equals(text, filePlaceholderDoc.Name, StringComparison.OrdinalIgnoreCase))
		{
			return null;
		}
		string url = item.Url;
		string strUrl = url.Substring(0, url.LastIndexOf('/') + 1) + text;
		SPFile file = web.GetFile(strUrl);
		return file.Item;
	}

	private static SPWorkflow GetRunningTranslationWorkflow(SPSite site, SPListItem item)
	{
		SPWorkflow result = null;
		SPWorkflowCollection itemWorkflows = site.WorkflowManager.GetItemWorkflows(item);
		int num = 0;
		while (itemWorkflows != null && num < itemWorkflows.Count)
		{
			SPWorkflow sPWorkflow = itemWorkflows[num];
			if (sPWorkflow.ParentAssociation.BaseId == WorkflowTemplateBaseID && (sPWorkflow.InternalState & SPWorkflowState.Running) == SPWorkflowState.Running)
			{
				result = sPWorkflow;
				break;
			}
			num++;
		}
		return result;
	}

	private static SPWorkflow GetLastCompletedTranslationWorkflow(SPSite site, SPListItem item)
	{
		SPWorkflow result = null;
		DateTime dateTime = DateTime.MinValue;
		SPWorkflowCollection itemWorkflows = site.WorkflowManager.GetItemWorkflows(item);
		int num = 0;
		while (itemWorkflows != null && num < itemWorkflows.Count)
		{
			SPWorkflow sPWorkflow = itemWorkflows[num];
			if (sPWorkflow.ParentAssociation.BaseId == WorkflowTemplateBaseID && sPWorkflow.IsCompleted && sPWorkflow.Modified > dateTime)
			{
				dateTime = sPWorkflow.Modified;
				result = sPWorkflow;
			}
			num++;
		}
		return result;
	}

	private static void UpdateItemsForBaseDoc(string strBaseDocOld, string strBaseDocNew, SPWeb web, SPList list, SPFolder folder)
	{
		string strServerRelativeUrlOfWeb = web.ServerRelativeUrl;
		if (strServerRelativeUrlOfWeb != "/")
		{
			strServerRelativeUrlOfWeb += "/";
		}
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name='TranslationBaseDocument' /><Value Type='Text'>" + strBaseDocOld + "</Value></Eq></Where>";
		sPQuery.Folder = folder;
		sPQuery.ViewAttributes = "ModerationType='Moderator'";
		sPQuery.ViewFields = ContentIterator.ItemCoreViewFields;
		sPQuery.ViewFieldsOnly = true;
		sPQuery.RowLimit = 200u;
		ContentIterator ci = new ContentIterator();
		BatchXmlWriter bxw = new BatchXmlWriter();
		try
		{
			bxw.StartBatch();
			ci.ProcessListItems(list, sPQuery, delegate(SPListItemCollection items)
			{
				ci.ProcessItems(items, delegate(SPListItem item)
				{
					bxw.StartMethod("Update");
					bxw.SetList(list.ID);
					bxw.SetVar("Cmd", "Save");
					bxw.SetVar("ID", item.ID.ToString(CultureInfo.InvariantCulture));
					bxw.SetVar("owsfileref", strServerRelativeUrlOfWeb + item.Url);
					bxw.SetVar("urn:schemas-microsoft-com:office:office#TranslationBaseDocument", strBaseDocNew);
					bxw.EndMethod();
				}, delegate(SPListItem item, Exception e)
				{
					ULS.SendTraceTag(930444654u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "Multilang: item update failed for {0} with Exception {1}: {2}", item.Url, e.Message, e.StackTrace);
					return false;
				});
			}, (SPListItemCollection items, Exception e) => false);
			bxw.EndBatch();
			list.ParentWeb.ProcessBatchData(bxw.ToString());
		}
		finally
		{
			if (bxw != null)
			{
				((IDisposable)bxw).Dispose();
			}
		}
	}

	internal static string FixUrl(SPWeb web, string url)
	{
		if (web.ServerRelativeUrl == "/")
		{
			return url;
		}
		string text = web.ServerRelativeUrl.TrimStart('/');
		if (url.StartsWith(text, StringComparison.OrdinalIgnoreCase) && url.Length > text.Length)
		{
			return url.Substring(text.Length + 1);
		}
		return url;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.DocumentManagement.Server.MultiLangEventReceiver" /> class.</summary>
	public MultiLangEventReceiver()
	{
	}
}
