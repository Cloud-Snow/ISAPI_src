using System.Globalization;
using System.Text;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

internal abstract class SmtEcbMenu : TreeViewEcbMenu
{
	internal const string SourceParam = "SourceParam";

	private const string CancelSourceParam = "CancelSourceParam";

	private const string SourceParamParent = "SourceParamParent";

	private const string NewWindowUrl = "NewWindowUrl";

	private const string SmtLroPostBackScriptKey = "SmtLroPostBackScriptKey";

	private const string SmtObjectDeleteScript = "SmtObjectDeleteScript";

	private const string SmtLroPostBackScriptBlock = "function SmtLroCopyPostBack()\r\n{{\r\n\t {0:S}; \r\n}}\r\n\r\nfunction SmtLroMovePostBack()\r\n{{\r\n\t {1:S}; \r\n}}\r\n\r\n";

	protected const string DocumentOperations = "OLItemCheckIn,OLItemCheckOut,OLItemUndoCheckOut,OLItemApprove,OLItemPublish,OLItemUnPublish,OLItemSubmitApproval,OLItemDeny";

	protected const string DocumentOperationsOnCheckedInFiles = "OLItemCheckOut";

	protected const string DocumentOperationsOnCheckedOutFiles = "OLItemCheckIn,OLItemUndoCheckOut";

	protected const string DocumentSubmitApprovalOperations = "OLItemSubmitApproval";

	protected const string DocumentApproveOperation = "OLItemApprove";

	protected const string DocumentDenyOperation = "OLItemDeny";

	protected const string DocumentPublishOperation = "OLItemPublish";

	protected const string DocumentUnPublishOperation = "OLItemUnPublish";

	protected const string DocumentModeratedOperations = "OLItemSubmitApproval,OLItemApprove,OLItemDeny";

	protected const string DisabledFolderOperations = "OLFolderCheckIn,OLFolderCheckOut,OLFolderUndoCheckOut,OLFolderPublish,OLFolderUnPublish,OLFolderSubmitApproval";

	protected const string FolderOperations = "OLFolderCheckIn,OLFolderCheckOut,OLFolderUndoCheckOut,OLFolderPublish,OLFolderUnPublish,OLFolderSubmitApproval,OLFolderApprove,OLFolderDeny,OLFolderManagePerms,OLFolderVersionHistory";

	protected const string FolderSubmitApprovalOperations = "OLFolderSubmitApproval";

	protected const string FolderApproveOperation = "OLFolderApprove";

	protected const string FolderDenyOperation = "OLFolderDeny";

	protected const string FolderPublishOperation = "OLFolderPublish";

	protected const string FolderUnPublishOperation = "OLFolderUnPublish";

	protected const string FolderModeratedOperations = "OLFolderSubmitApproval,OLFolderApprove,OLFolderDeny";

	protected const string HideItemDelim = ",";

	protected const string OpenWindowScriptFormat = "javascript:window.open('{0}');";

	protected ISmtPageControl smtPageControl;

	protected ObjectSerializer treeViewObjectParent;

	protected string sourceParam;

	protected string sourceAbsoluteParam;

	protected string cancelsourceparam;

	protected ICacheManager menuCM;

	protected ICacheManager MenuCacheManager
	{
		get
		{
			if (menuCM == null)
			{
				menuCM = CacheManagerFactory.GetManagerForContextSite();
			}
			return menuCM;
		}
	}

	protected SmtEcbMenu(Control ownerControl, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject, ObjectSerializer treeViewObjectParent)
		: base(ownerControl, treeViewObject)
	{
		this.treeViewObjectParent = treeViewObjectParent;
		this.smtPageControl = smtPageControl;
	}

	protected SmtEcbMenu(Control namingContainer, ISmtPageControl smtPageControl, ObjectSerializer treeViewObject)
		: base(namingContainer, treeViewObject)
	{
		this.smtPageControl = smtPageControl;
	}

	protected override void setupTypeSpecificMenu()
	{
		SmtContextManager smtContextManager = smtPageControl.GetSmtContextManager();
		ToolTip = SmtUrlGenerator.GetNavLink(treeViewObject);
		if ("OLItemCheckIn,OLItemCheckOut,OLItemUndoCheckOut,OLItemApprove,OLItemPublish,OLItemUnPublish,OLItemSubmitApproval,OLItemDeny".Length <= 0 && "OLItemCheckOut".Length <= 0 && "OLItemDeny".Length <= 0 && "OLItemApprove".Length <= 0 && "OLItemSubmitApproval,OLItemApprove,OLItemDeny".Length <= 0 && "OLItemSubmitApproval".Length <= 0 && "OLItemCheckIn,OLItemUndoCheckOut".Length <= 0 && "OLFolderApprove".Length <= 0 && "OLFolderDeny".Length <= 0 && "OLFolderSubmitApproval,OLFolderApprove,OLFolderDeny".Length <= 0 && "OLFolderPublish".Length <= 0 && "OLFolderPublish".Length <= 0 && "OLFolderSubmitApproval".Length <= 0)
		{
			_ = "OLFolderUnPublish".Length;
			_ = 0;
		}
		if (treeViewObject.ListItem != null)
		{
			sourceParam = smtContextManager.BuildSourceQuery(treeViewObjectParent.Id, smtContextExpanded: true);
			sourceAbsoluteParam = smtContextManager.BuildSourceQuery(treeViewObjectParent.Id, smtContextExpanded: true, useRelativeUrl: false);
			cancelsourceparam = smtContextManager.BuildCancelSourceQuery(treeViewObjectParent.Id, smtContextExpanded: true);
		}
		else
		{
			sourceParam = smtContextManager.BuildSourceQuery(treeViewObject.Id, smtContextExpanded: true);
			sourceAbsoluteParam = smtContextManager.BuildSourceQuery(treeViewObject.Id, smtContextExpanded: true, useRelativeUrl: false);
			cancelsourceparam = smtContextManager.BuildCancelSourceQuery(treeViewObject.Id, smtContextExpanded: true);
		}
		string value = (string.IsNullOrEmpty(treeViewObjectParent.Id) ? sourceParam : smtContextManager.BuildSourceQuery(treeViewObjectParent.Id, smtContextExpanded: true));
		string value2 = ((treeViewObject.Type == "Area" || treeViewObject.Type == "SPWeb") ? smtPageControl.GetDeleteWebScript(treeViewObject.Id) : smtPageControl.GetDeleteScript(treeViewObject.Id));
		base.TokenNamesAndValues.Add("SourceParam", sourceParam);
		base.TokenNamesAndValues.Add("CancelSourceParam", cancelsourceparam);
		base.TokenNamesAndValues.Add("SourceParamParent", value);
		base.TokenNamesAndValues.Add("NewWindowUrl", string.Format(CultureInfo.InvariantCulture, "javascript:window.open('{0}');", new object[1] { ToolTip }));
		base.TokenNamesAndValues.Add("SmtObjectDeleteScript", value2);
	}

	internal static void SetupLroMenuItem(Control control)
	{
		if (control is ISmtPageControl smtPageControl)
		{
			Control postBackHandler = smtPageControl.GetPostBackHandler();
			if (postBackHandler != null)
			{
				string postBackEventReference = control.Page.ClientScript.GetPostBackEventReference(postBackHandler, "CopyEvent");
				string postBackEventReference2 = control.Page.ClientScript.GetPostBackEventReference(postBackHandler, "MoveEvent");
				string script = string.Format(CultureInfo.InvariantCulture, "function SmtLroCopyPostBack()\r\n{{\r\n\t {0:S}; \r\n}}\r\n\r\nfunction SmtLroMovePostBack()\r\n{{\r\n\t {1:S}; \r\n}}\r\n\r\n", new object[2] { postBackEventReference, postBackEventReference2 });
				SPPageContentManager.RegisterClientScriptBlock(control.Page, typeof(TreeViewEcbMenu), "SmtLroPostBackScriptKey", script);
				SPPageContentManager.RegisterHiddenField(control.Page, "LroSource", "");
				SPPageContentManager.RegisterHiddenField(control.Page, "LroDestination", "");
			}
		}
	}

	internal static string TrimEcbMenuDocumentOperations(SPFile file)
	{
		StringBuilder stringBuilder = new StringBuilder();
		try
		{
			if (file == null || file.Item == null || !file.Item.DoesUserHavePermissions(SPBasePermissions.EditListItems) || CommonUtilities.IsLocked(file.Item))
			{
				stringBuilder.Append("OLItemCheckIn,OLItemCheckOut,OLItemUndoCheckOut,OLItemApprove,OLItemPublish,OLItemUnPublish,OLItemSubmitApproval,OLItemDeny,");
			}
			else
			{
				SPListItem item = file.Item;
				if (file.CheckOutType != SPFile.SPCheckOutType.None)
				{
					stringBuilder.Append("OLItemCheckOut,");
					if (item.ParentList.EnableModeration)
					{
						stringBuilder.Append("OLItemSubmitApproval,OLItemApprove,OLItemDeny,");
						stringBuilder.Append("OLItemUnPublish,");
					}
					else
					{
						stringBuilder.Append("OLItemSubmitApproval,OLItemApprove,OLItemDeny,");
						if (item.ParentList.EnableMinorVersions)
						{
							if (item.File.MinorVersion != 0)
							{
								stringBuilder.Append("OLItemUnPublish");
							}
							else
							{
								stringBuilder.Append("OLItemPublish,");
								stringBuilder.Append("OLItemUnPublish");
							}
						}
						else if (item.ParentList.EnableVersioning)
						{
							stringBuilder.Append("OLItemPublish,");
							stringBuilder.Append("OLItemUnPublish");
						}
						else
						{
							stringBuilder.Append("OLItemUnPublish,");
							stringBuilder.Append("OLItemPublish");
						}
					}
				}
				else
				{
					stringBuilder.Append("OLItemCheckIn,OLItemUndoCheckOut,");
					if (item.ParentList.EnableModeration)
					{
						if (item.ModerationInformation != null)
						{
							switch (item.ModerationInformation.Status)
							{
							case SPModerationStatusType.Pending:
								if (!item.DoesUserHavePermissions(SPBasePermissions.ApproveItems))
								{
									stringBuilder.Append("OLItemApprove,");
								}
								stringBuilder.Append("OLItemSubmitApproval,");
								stringBuilder.Append("OLItemUnPublish,");
								stringBuilder.Append("OLItemPublish,");
								break;
							case SPModerationStatusType.Approved:
								stringBuilder.Append("OLItemApprove,");
								stringBuilder.Append("OLItemSubmitApproval,");
								stringBuilder.Append("OLItemDeny,");
								stringBuilder.Append("OLItemPublish,");
								break;
							case SPModerationStatusType.Denied:
								stringBuilder.Append("OLItemApprove,");
								stringBuilder.Append("OLItemSubmitApproval,");
								stringBuilder.Append("OLItemDeny,");
								stringBuilder.Append("OLItemUnPublish,");
								stringBuilder.Append("OLItemPublish,");
								break;
							case SPModerationStatusType.Draft:
								stringBuilder.Append("OLItemApprove,");
								stringBuilder.Append("OLItemDeny,");
								stringBuilder.Append("OLItemUnPublish,");
								break;
							case SPModerationStatusType.Scheduled:
								stringBuilder.Append("OLItemApprove,");
								stringBuilder.Append("OLItemSubmitApproval,");
								stringBuilder.Append("OLItemDeny,");
								stringBuilder.Append("OLItemPublish,");
								break;
							}
						}
					}
					else
					{
						stringBuilder.Append("OLItemSubmitApproval,OLItemApprove,OLItemDeny,");
						if (item.ParentList.EnableMinorVersions)
						{
							if (item.File.MinorVersion != 0)
							{
								stringBuilder.Append("OLItemUnPublish");
							}
							else
							{
								stringBuilder.Append("OLItemPublish");
							}
						}
						else if (item.ParentList.EnableVersioning)
						{
							stringBuilder.Append("OLItemUnPublish");
						}
						else
						{
							stringBuilder.Append("OLItemUnPublish,");
							stringBuilder.Append("OLItemPublish");
						}
					}
				}
			}
		}
		catch (SPException ex)
		{
			object[] data = new object[2] { file.Url, ex.Message };
			ULS.SendTraceTag(947467113u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Verbose, "SmtEcbMenu.TrimEcbMenuDocumentOperations - Trimming doc operations for '{0}' encountered exception:\n'{1}'", data);
			return "OLItemCheckIn,OLItemCheckOut,OLItemUndoCheckOut,OLItemApprove,OLItemPublish,OLItemUnPublish,OLItemSubmitApproval,OLItemDeny,";
		}
		return stringBuilder.ToString();
	}
}
