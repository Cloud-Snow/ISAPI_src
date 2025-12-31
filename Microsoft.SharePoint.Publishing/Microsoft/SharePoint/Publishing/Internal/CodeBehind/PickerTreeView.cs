using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PickerTreeView : UnsecuredLayoutsPageBase
{
	private const char SmtObjectIdsSeparator = ',';

	private const string TitleQstr = "title";

	private const string TextQstr = "text";

	private const string DefaultPick = "selection";

	private const string DefaultPickUrl = "selectionUrl";

	private const string FeatureId = "featureId";

	private const string ErrorMessage = "errorString";

	private const string ReturnSiteRelativeUrlQstr = "returnSiteRelativeUrl";

	private const string ScopeToWebQstr = "scopeToWeb";

	private const string RequireCTQstr = "requireCT";

	private const string Icon = "iconUrl";

	private const string SourceID = "sourceId";

	private const string Filter = "filter";

	private const string WebsOnly = "websOnly";

	private const string WebsLists = "websLists";

	private const string WebListsFolders = "websListsFolders";

	private const string Root = "root";

	private TargetPickerTreeview treeView1;

	protected Literal dialogTitle;

	protected Literal dialogDescription;

	protected Image pickerIcon;

	protected HiddenField smtPickerSelection;

	protected HiddenField smtPickerSelectionWebServerRelativeUrl;

	protected HiddenField smtPickerSelectionListName;

	protected HiddenField smtPickerSelectionUrl;

	protected HiddenField smtPickerError;

	private string defaultPick;

	protected TargetPickerTreeview TreeView1
	{
		get
		{
			return treeView1;
		}
		set
		{
			treeView1 = value;
		}
	}

	internal string SourceObjectId
	{
		get
		{
			return ViewState["Source"] as string;
		}
		set
		{
			ViewState["Source"] = value;
		}
	}

	internal bool AllowValidateType
	{
		get
		{
			return (bool)ViewState["ValidateType"];
		}
		set
		{
			ViewState["ValidateType"] = value;
		}
	}

	internal bool AllowValidateBranch
	{
		get
		{
			return (bool)ViewState["ValidateBranch"];
		}
		set
		{
			ViewState["ValidateBranch"] = value;
		}
	}

	internal bool AllowValidateListContentType
	{
		get
		{
			return (bool)ViewState["ValidateListContentType"];
		}
		set
		{
			ViewState["ValidateListContentType"] = value;
		}
	}

	internal bool AllowValidateMove
	{
		get
		{
			if (ViewState["ValidateMove"] == null)
			{
				ViewState["ValidateMove"] = false;
			}
			return (bool)ViewState["ValidateMove"];
		}
		set
		{
			ViewState["ValidateMove"] = value;
		}
	}

	internal Guid ValidateFeatureId
	{
		get
		{
			string text = ViewState["featureId"] as string;
			if (string.IsNullOrEmpty(text))
			{
				return Guid.Empty;
			}
			try
			{
				return new Guid(text);
			}
			catch (FormatException)
			{
				return Guid.Empty;
			}
		}
		set
		{
			ViewState["featureId"] = value.ToString();
		}
	}

	internal string SmtErrorDialog
	{
		get
		{
			return ViewState["errorString"] as string;
		}
		set
		{
			ViewState["errorString"] = value;
		}
	}

	internal bool ReturnSiteRelativeUrl
	{
		get
		{
			return (bool)ViewState["returnSiteRelativeUrl"];
		}
		set
		{
			ViewState["returnSiteRelativeUrl"] = value;
		}
	}

	private string[] SourceList
	{
		get
		{
			return ViewState["SourceIdList"] as string[];
		}
		set
		{
			ViewState["SourceIdList"] = value;
		}
	}

	private string DefaultContext
	{
		get
		{
			return defaultPick;
		}
		set
		{
			defaultPick = value;
		}
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		TreeView1.SelectedNodeChanged += treeView1_SelectedNodeChanged;
		smtPickerSelection.Value = string.Empty;
		smtPickerSelectionWebServerRelativeUrl.Value = string.Empty;
		smtPickerSelectionListName.Value = string.Empty;
		smtPickerSelectionUrl.Value = string.Empty;
		smtPickerError.Value = string.Empty;
	}

	protected override void OnLoad(EventArgs e)
	{
		DialogMaster dialogMaster = base.Master as DialogMaster;
		if (dialogMaster != null)
		{
			dialogMaster.OkButton.Attributes.Add("onclick", "return HandleOkClicked();");
			dialogMaster.StrictMode = SPUtility.IsCompatibilityLevel15Up;
		}
		if (!base.IsPostBack)
		{
			ConfigureDialog();
			if (!TreeView1.SelectRootNodeOnInitialization)
			{
				dialogMaster?.OkButton.Attributes.Add("disabled", "disabled");
			}
		}
		else if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		base.OnLoad(e);
	}

	private bool smtValidateDestination(ref string error)
	{
		string text = SMPickerValidator.ValidateOperation(SPContext.Current.Site, SourceList, TreeView1.SelectedNode.Value, AllowValidateType, AllowValidateBranch, AllowValidateMove);
		bool flag = string.IsNullOrEmpty(text);
		error = (flag ? null : ("Error: " + text));
		return flag;
	}

	private void smtValidateContentType(ObjectSerializer smtDestObject, ref string error)
	{
		string text = SPHttpUtility.UrlKeyValueDecode(base.Request.QueryString["requireCT"]);
		if (smtDestObject.Type != "SPList" && smtDestObject.Type != "SPFolder")
		{
			error = "Alert: " + Resources.GetFormattedString("SmtIncompatibleTargetForReqdContentType", text);
		}
		else if (smtDestObject.List.ContentTypes[text] == null)
		{
			error = "Alert: " + Resources.GetFormattedString("ErrorCantFindRequiredContentTypeInList", text);
		}
	}

	private static bool smtValidateFeature(Guid id, SPWeb web)
	{
		SPFeature sPFeature = null;
		try
		{
			sPFeature = web.Features[id];
		}
		catch (ArgumentException)
		{
			return false;
		}
		return sPFeature != null;
	}

	private void treeView1_SelectedNodeChanged(object sender, EventArgs e)
	{
		string error = null;
		bool flag = string.IsNullOrEmpty(DefaultContext);
		if (!base.IsPostBack && flag)
		{
			populateReturnValues(TreeView1.SelectedNode.Value);
			smtPickerError.Value = null;
			return;
		}
		if (base.Master is DialogMaster dialogMaster)
		{
			dialogMaster.OkButton.Attributes.Remove("disabled");
		}
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(TreeView1.SelectedNode.Value);
		if (TreeView1.SelectedNode == null || TreeView1.SelectedNode.Value == null)
		{
			ULS.SendTraceTag(895841637u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Medium, "Unexpected null value in Picker Dialog");
			return;
		}
		bool flag2 = !AllowValidateType && !AllowValidateBranch;
		if (AllowValidateType || AllowValidateBranch)
		{
			flag2 = smtValidateDestination(ref error);
		}
		else if (ValidateFeatureId != Guid.Empty && (objectSerializer.Type == "SPWeb" || objectSerializer.Type == "Area"))
		{
			flag2 = smtValidateFeature(ValidateFeatureId, objectSerializer.Web);
			if (!flag2)
			{
				error = SmtErrorDialog;
			}
		}
		if (AllowValidateListContentType)
		{
			smtValidateContentType(objectSerializer, ref error);
		}
		string objectSerializerId = (flag2 ? TreeView1.SelectedNode.Value : error);
		populateReturnValues(objectSerializerId);
		smtPickerError.Value = SPHttpUtility.EcmaScriptStringLiteralEncode(error);
	}

	private void populateReturnValues(string objectSerializerId)
	{
		smtPickerSelection.Value = SPHttpUtility.EcmaScriptStringLiteralEncode(objectSerializerId);
		if (objectSerializerId.IndexOf("Error: ", StringComparison.Ordinal) == 0)
		{
			return;
		}
		ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(objectSerializerId);
		if (objectSerializer == null || string.IsNullOrEmpty(objectSerializer.WebServerRelativeUrl))
		{
			return;
		}
		string scriptLiteralToEncode = ((!ReturnSiteRelativeUrl) ? objectSerializer.WebServerRelativeUrl : CommonUtilities.GetSiteRelativeUrlForWeb(objectSerializer.WebServerRelativeUrl));
		smtPickerSelectionWebServerRelativeUrl.Value = SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode);
		string scriptLiteralToEncode2 = string.Empty;
		if (objectSerializer.Type == "SPList")
		{
			scriptLiteralToEncode2 = objectSerializer.List.Title;
		}
		smtPickerSelectionListName.Value = SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode2);
		string scriptLiteralToEncode3;
		if (TreeView1.RootList != null)
		{
			if (objectSerializer.Type == "SPList")
			{
				scriptLiteralToEncode3 = "/";
			}
			else
			{
				string serverRelativeUrl = objectSerializer.List.RootFolder.ServerRelativeUrl;
				string url = objectSerializer.Url;
				scriptLiteralToEncode3 = url.Substring(serverRelativeUrl.Length);
			}
		}
		else
		{
			scriptLiteralToEncode3 = objectSerializer.Url;
		}
		smtPickerSelectionUrl.Value = SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode3);
	}

	private void ConfigureDialog()
	{
		AllowValidateBranch = false;
		AllowValidateType = false;
		AllowValidateListContentType = false;
		if (base.Request.QueryString == null)
		{
			return;
		}
		if (!string.IsNullOrEmpty(base.Request.QueryString["sourceId"]))
		{
			string text = base.Request.QueryString["sourceId"].ToString();
			SourceList = text.Split(',');
			if (SourceList.Length > 0)
			{
				SourceObjectId = SourceList[0];
				if (ObjectSerializer.IsValidContext(SourceObjectId))
				{
					ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(SourceObjectId);
					if (objectSerializer != null)
					{
						TreeView1.ShowWebLists = SMPickerValidator.AllowLists(objectSerializer.Type);
						TreeView1.ShowListFolders = SMPickerValidator.AllowFolders(objectSerializer.Type);
						AllowValidateBranch = true;
						AllowValidateType = true;
					}
				}
			}
		}
		if (!string.IsNullOrEmpty(base.Request.QueryString["requireCT"]))
		{
			AllowValidateListContentType = true;
		}
		string text2 = base.Request.QueryString["filter"];
		if (!string.IsNullOrEmpty(text2))
		{
			if (string.Compare(text2, "websOnly", StringComparison.OrdinalIgnoreCase) == 0)
			{
				TreeView1.ShowWebLists = false;
				TreeView1.ShowListFolders = false;
			}
			else if (string.Compare(text2, "websListsFolders", StringComparison.OrdinalIgnoreCase) == 0)
			{
				TreeView1.ShowWebLists = true;
				TreeView1.ShowListFolders = true;
			}
			else if (string.Compare(text2, "websLists", StringComparison.OrdinalIgnoreCase) == 0)
			{
				TreeView1.ShowWebLists = true;
				TreeView1.ShowListFolders = false;
			}
		}
		string text3 = base.Request.QueryString["title"];
		if (!string.IsNullOrEmpty(text3))
		{
			dialogTitle.Text = SPHttpUtility.NoEncode(Resources.GetString(text3));
			if (text3.Equals("SmtMoveTitle") && SourceList != null && SourceList.Length > 0)
			{
				AllowValidateMove = true;
			}
		}
		string text4 = base.Request.QueryString["text"];
		if (!string.IsNullOrEmpty(text4))
		{
			dialogDescription.Text = SPHttpUtility.NoEncode(Resources.GetString(text4));
		}
		pickerIcon.ImageUrl = (string.IsNullOrEmpty(base.Request.QueryString["iconUrl"]) ? string.Empty : SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.UrlPathEncode(base.Request.QueryString["iconUrl"], allowHashParameter: false)));
		pickerIcon.Visible = !string.IsNullOrEmpty(pickerIcon.ImageUrl);
		string text5 = base.Request.QueryString["featureId"];
		if (!string.IsNullOrEmpty(text5))
		{
			if (string.Compare(text5, "false", StringComparison.OrdinalIgnoreCase) == 0)
			{
				ValidateFeatureId = Guid.Empty;
			}
			else
			{
				try
				{
					ValidateFeatureId = new Guid(text5);
				}
				catch (FormatException)
				{
					ValidateFeatureId = Guid.Empty;
				}
			}
		}
		string text6 = base.Request.QueryString["root"];
		if (!string.IsNullOrEmpty(text6))
		{
			ObjectSerializer objectSerializer2 = ObjectSerializer.GetObjectSerializer(text6);
			if (objectSerializer2 == null || (objectSerializer2.Type != "Area" && objectSerializer2.Type != "SPWeb"))
			{
				text6 = null;
				if (objectSerializer2 != null && objectSerializer2.Type == "SPList")
				{
					TreeView1.RootList = objectSerializer2.List;
				}
			}
			else
			{
				TreeView1.IsAnchored = true;
				TreeView1.RootWeb = objectSerializer2.Web;
			}
		}
		DefaultContext = base.Request.QueryString["selection"];
		if (!string.IsNullOrEmpty(DefaultContext) && ObjectSerializer.IsValidContext(DefaultContext))
		{
			TreeView1.DefaultSelectionContext = DefaultContext;
			TreeView1.SelectRootNodeOnInitialization = true;
		}
		else
		{
			string text7 = base.Request.QueryString["selectionUrl"];
			if (!string.IsNullOrEmpty(text7))
			{
				DefaultContext = FolderUrlToSmtId(text7);
				if (!string.IsNullOrEmpty(DefaultContext) && ObjectSerializer.IsValidContext(DefaultContext))
				{
					TreeView1.DefaultSelectionContext = DefaultContext;
					TreeView1.SelectRootNodeOnInitialization = true;
				}
			}
		}
		string text8 = base.Request.QueryString["errorString"];
		if (!string.IsNullOrEmpty(text8))
		{
			SmtErrorDialog = "Error: " + Resources.GetString(text8);
		}
		string value = base.Request.QueryString["returnSiteRelativeUrl"];
		ReturnSiteRelativeUrl = !string.IsNullOrEmpty(value);
		string value2 = base.Request.QueryString["scopeToWeb"];
		TreeView1.ScopeToWeb = !string.IsNullOrEmpty(value2);
	}

	private string FolderUrlToSmtId(string folderUrl)
	{
		if (!string.IsNullOrEmpty(folderUrl) && SPFolderHierarchy.TryGetFolderByUrl(base.Web, folderUrl, fCheckIfExists: true, out var folder))
		{
			ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(folder);
			if (objectSerializer != null)
			{
				return objectSerializer.Id;
			}
		}
		return string.Empty;
	}
}
