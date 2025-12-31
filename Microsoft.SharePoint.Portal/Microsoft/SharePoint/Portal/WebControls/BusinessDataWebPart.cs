using System;
using System.Collections;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:BusinessDataWebPart")]
public abstract class BusinessDataWebPart : DataFormWebPart, INamingContainer, IEntityWebPart, IDesignerEventAccessor, IVersioningPersonalizable
{
	private const string LongRunningDisplayArgument = "GetLongRunningUI";

	internal const string O12EntityNamePropertyName = "Entity";

	internal const string O12LobSystemInstanceNamePropertyName = "Application";

	internal const string LobSystemInstanceNamePropertyName = "LobSystemInstanceName";

	internal const string StreamAccessorName = "StreamAccessorName";

	internal const string DownloadExternalDataUrl = "DownloadExternalDataUrl";

	internal const string InvisibleFrame = "InvisibleFrame";

	protected const string WEBPARTPROPERTYCATEGORY = "BusinessDataWebPart";

	public const string ItemConnectionInterfaceName = "BDWP Item";

	private string entityName = string.Empty;

	private string entityNamespace = string.Empty;

	private long entityId;

	private string lobSystemInstanceName = string.Empty;

	private int serializedVersion;

	private bool shouldDisplayAnimation = true;

	private bool shouldDisplayToolBar = true;

	private IMetadataCatalog metadataCatalog;

	private IEntity bdcEntity;

	private ILobSystemInstance lobSystemInstance;

	private bool? shouldDisplayAnimationInRuntime;

	private bool shouldDisplayStreamData = true;

	private string titleField;

	private bool renderingStarted;

	private bool dataFormWebPartCallBackMode;

	private bool entityChanged;

	private StringDictionary properties;

	private bool shouldMarkWebPartDirty;

	private bool? hasTimeBombExpired;

	protected Microsoft.SharePoint.WebControls.BdcDataSource bdcDataControl;

	protected Table messageTable;

	protected Microsoft.SharePoint.WebControls.ToolBar actionBar;

	protected LiteralControl MessageControl = new LiteralControl();

	private string sCallBackFunctionInvocation;

	protected bool renderLongRunningUI = true;

	protected string bddwpDiv;

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string LobSystemInstanceName
	{
		get
		{
			return lobSystemInstanceName;
		}
		set
		{
			if (lobSystemInstanceName != value)
			{
				if (!string.IsNullOrEmpty(lobSystemInstanceName))
				{
					entityChanged = true;
				}
				lobSystemInstanceName = value;
				lobSystemInstance = null;
				bdcEntity = null;
			}
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int SerializedVersion
	{
		get
		{
			return serializedVersion;
		}
		set
		{
			serializedVersion = value;
		}
	}

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string EntityName
	{
		get
		{
			return entityName;
		}
		set
		{
			if (value != entityName)
			{
				if (!string.IsNullOrEmpty(entityName))
				{
					entityChanged = true;
				}
				entityName = value;
				bdcEntity = null;
			}
		}
	}

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string EntityNamespace
	{
		get
		{
			return entityNamespace;
		}
		set
		{
			if (value != entityNamespace)
			{
				if (!string.IsNullOrEmpty(entityNamespace))
				{
					entityChanged = true;
				}
				entityNamespace = value;
				bdcEntity = null;
			}
		}
	}

	[DefaultValue(0)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public long EntityId
	{
		get
		{
			return entityId;
		}
		set
		{
			if (value != entityId)
			{
				if (entityId > 0)
				{
					entityChanged = true;
				}
				entityId = value;
				bdcEntity = null;
			}
		}
	}

	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public StringDictionary Properties
	{
		get
		{
			return properties;
		}
		set
		{
			properties = value;
		}
	}

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public virtual bool ShouldDisplayToolBar
	{
		get
		{
			return shouldDisplayToolBar;
		}
		set
		{
			shouldDisplayToolBar = value;
		}
	}

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShouldDisplayAnimation
	{
		get
		{
			return shouldDisplayAnimation;
		}
		set
		{
			shouldDisplayAnimation = value;
		}
	}

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public bool ShouldDisplayStreamData
	{
		get
		{
			return shouldDisplayStreamData;
		}
		set
		{
			shouldDisplayStreamData = value;
		}
	}

	public override bool AllowXSLTEditing
	{
		get
		{
			if (AllPropertiesSet())
			{
				return base.AllowXSLTEditing;
			}
			return false;
		}
	}

	public IEntity BdcEntity
	{
		get
		{
			if (bdcEntity == null && !string.IsNullOrEmpty(EntityName) && !string.IsNullOrEmpty(EntityNamespace))
			{
				if (entityChanged)
				{
					OnEntityChanged();
				}
				bdcEntity = BdcUtility.GetEntity(MetadataCatalog, this);
				if (bdcEntity != null && EntityId != bdcEntity.Id)
				{
					entityId = bdcEntity.Id;
					if (base.WebPartManager != null)
					{
						SetPersonalizationDirty();
					}
					else
					{
						shouldMarkWebPartDirty = true;
					}
				}
			}
			return bdcEntity;
		}
	}

	public ILobSystemInstance LobSystemInstance
	{
		get
		{
			if (lobSystemInstance == null && !string.IsNullOrEmpty(LobSystemInstanceName) && !string.IsNullOrEmpty(EntityName) && !string.IsNullOrEmpty(EntityNamespace) && BdcEntity != null)
			{
				lobSystemInstance = BdcEntity.GetLobSystem().GetLobSystemInstances()[LobSystemInstanceName];
			}
			return lobSystemInstance;
		}
	}

	public string StyleSheet => Xsl;

	[Browsable(false)]
	public new bool FireInitialRow => false;

	[Browsable(false)]
	public override bool AsyncRefresh
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Browsable(false)]
	public override bool ManualRefresh
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Browsable(false)]
	public override bool AutoRefresh
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Browsable(false)]
	public override bool InitialAsyncDataFetch
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[Browsable(false)]
	public override int AutoRefreshInterval
	{
		get
		{
			return base.AutoRefreshInterval;
		}
		set
		{
			base.AutoRefreshInterval = value;
		}
	}

	protected bool HasTimeBombExpired
	{
		get
		{
			if (!hasTimeBombExpired.HasValue)
			{
				hasTimeBombExpired = BdcUtility.HasTimeBombDetonatedForBdcWebParts();
			}
			return hasTimeBombExpired.Value;
		}
	}

	protected IMetadataCatalog MetadataCatalog
	{
		get
		{
			if (metadataCatalog == null)
			{
				metadataCatalog = BdcUtility.GetMetadataCatalog();
			}
			return metadataCatalog;
		}
	}

	protected string TitleField
	{
		get
		{
			if (titleField == null)
			{
				INamedPropertyDictionary namedPropertyDictionary = BdcEntity.GetProperties();
				if (namedPropertyDictionary.ContainsKey("Title"))
				{
					titleField = (string)namedPropertyDictionary["Title"];
				}
			}
			return titleField;
		}
	}

	protected bool ShouldDisplayAnimationInRuntime
	{
		get
		{
			if (!shouldDisplayAnimationInRuntime.HasValue)
			{
				shouldDisplayAnimationInRuntime = !base.DesignMode && ShouldDisplayAnimation && AllPropertiesSet() && ShouldEnableDataSource() && !HasTimeBombExpired;
			}
			return shouldDisplayAnimationInRuntime.Value;
		}
	}

	protected override bool ShouldToolPartShowParameterBindings => false;

	public BusinessDataWebPart()
	{
		base.DataSourceID = "";
		DataSource = null;
		base.UseDefaultStyles = false;
		NoDefaultStyle = "TRUE";
		properties = new StringDictionary();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool RequiresWebPartClientScript()
	{
		return true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerLoad(EventArgs e)
	{
		OnLoad(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IDesignerEventAccessor.OnDesignerPreRender(EventArgs e)
	{
		OnPreRender(e);
	}

	void IVersioningPersonalizable.Load(IDictionary unknownProperties)
	{
		if (UpgradeOrphanedProperties(unknownProperties))
		{
			ShouldDisplayStreamData = false;
			shouldMarkWebPartDirty = true;
		}
	}

	[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string GetDesignTimeHtml()
	{
		string empty = string.Empty;
		if (base.DesignMode)
		{
			return base.GetDesignTimeHtml();
		}
		if (AllowXSLTEditing)
		{
			return base.GetDesignTimeHtml();
		}
		if (base.Zone == null)
		{
			return GetPreviewHtml();
		}
		return base.GetDesignTimeHtml();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string LoadResource(string strId)
	{
		string stringByStringId = StringResourceManager.GetStringByStringId(strId);
		if (stringByStringId == null)
		{
			return base.LoadResource(strId);
		}
		return stringByStringId;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool ShouldConsumeParameters()
	{
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool ShouldProvideRows()
	{
		return false;
	}

	protected virtual string GetPreviewHtml()
	{
		return WCUtil.Text(LocStringId.BusinessDataWebPart_Preview_Not_Available);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (HasTimeBombExpired)
		{
			OverrideMessage(StringResourceManager.GetString(LocStringId.MultiPage_TrialExpired_Text), isError: true, encode: false);
			return;
		}
		SPPageContentManager.RegisterClientScriptBlock(Page, Page.GetType(), "DownloadExternalDataScripts", GetDownloadExternalDataScripts());
		if (ShouldDisplayAnimationInRuntime && renderLongRunningUI)
		{
			bddwpDiv = "bddwpDiv_" + ClientID;
			sCallBackFunctionInvocation = Page.ClientScript.GetCallbackEventReference(this, "arg", bddwpDiv + "showData", "context", "OnError", useAsync: true);
			SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), bddwpDiv + "GetData", GetScriptForCallBack());
			SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), "OnError", GetScriptForOnError());
			return;
		}
		string text = null;
		try
		{
			renderingStarted = true;
			if (!AllPropertiesSet())
			{
				base.DataSourceID = "";
				DataSource = null;
				OverrideMessage(PropertiesNeededMessageHtml(), isError: false, encode: false);
				base.OnPreRender(e);
				return;
			}
			SetDataSourceProperties();
			try
			{
				bdcDataControl.OpenConnection();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947206241u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
				text = ConstructErrorMessage(ex, execution: true);
			}
			Controls.Clear();
			ForceTransformRerun();
			base.OnPreRender(e);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(913388664u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataWebPart.OnPreRender: " + ex2.ToString());
			text = ConstructErrorMessage(ex2, execution: true);
		}
		if (text != null)
		{
			OverrideMessage(text, isError: true, encode: false);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnUnload(EventArgs e)
	{
		if (bdcDataControl != null)
		{
			bdcDataControl.CloseConnection();
		}
		base.OnUnload(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		bool flag = true;
		try
		{
			if (renderLongRunningUI && ShouldDisplayAnimationInRuntime)
			{
				LiteralControl literalControl = new LiteralControl("<div id=\"" + bddwpDiv + "\">");
				literalControl.RenderControl(output);
				if (actionBar != null && ShouldDisplayToolBar)
				{
					actionBar.RenderControl(output);
				}
				string text = "<img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "CRPERSPC.GIF") + "' alt='" + StringResourceManager.GetString(LocStringId.KpiListWebPart_LongRunningOp_IconAlt_Text) + "' style='border-width:0px;' />";
				LiteralControl literalControl2 = new LiteralControl(text + "</div>");
				literalControl2.RenderControl(output);
				flag = false;
			}
			else if (AllPropertiesSet())
			{
				bdcDataControl.CloseConnection();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(913388665u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataWebPart.RenderWebPart: " + ex.ToString());
			OverrideMessage(ConstructErrorMessage(ex, execution: true), isError: true, encode: false);
		}
		finally
		{
			if (flag)
			{
				base.RenderWebPart(output);
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool HandleRuntimeException(Exception ex)
	{
		ULS.SendTraceTag(926508653u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception handed to HandleRuntimeException.HandleException " + ex.ToString());
		OverrideMessage(ConstructErrorMessage(ex, execution: true), isError: true, encode: false);
		return true;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool HandleXslException(Exception ex)
	{
		ULS.SendTraceTag(926508654u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception handed to HandleXslException.HandleException " + ex.ToString());
		return false;
	}

	protected string ConstructErrorMessage(Exception ex, bool execution)
	{
		string empty = string.Empty;
		if (ex is FormatException)
		{
			empty = WCUtil.Text(LocStringId.BDCDataSourceView_FormatError);
			return BdcUtility.AppendCorrelationIdLine(empty);
		}
		if (ex is MetadataObjectNotFoundException)
		{
			string showToolPaneHtml = GetShowToolPaneHtml();
			empty = WCUtil.Text(LocStringId.BusinessDataWebPart_EntityDeleted_Error) + showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataWebPart_Reconfigure_Error);
			return BdcUtility.AppendCorrelationIdLine(empty);
		}
		return BdcUtility.ConstructErrorMessage(ex, lobSystemInstance, bdcEntity, execution, displayCredentialsLink: true);
	}

	protected void SetMessageWithoutOverriding(string strMessage, bool IsError, bool encode)
	{
		if (string.IsNullOrEmpty(MessageControl.Text))
		{
			OverrideMessage(strMessage, IsError, encode);
		}
	}

	protected void OverrideMessage(string message, bool isError, bool encode)
	{
		if (encode)
		{
			message = SPHttpUtility.HtmlEncode(message);
		}
		if (isError)
		{
			message = "<span id=\"" + ClientID + "BdwpErrorMessageSpan\" class=\"ms-error\">" + message + "</span>";
		}
		MessageControl.Text = message;
	}

	protected void AddMessageControl()
	{
		messageTable = new Table();
		messageTable.EnableViewState = false;
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		tableCell.CssClass = "ms-WPBody";
		tableCell.Controls.Add(MessageControl);
		tableRow.Cells.Add(tableCell);
		messageTable.Rows.Add(tableRow);
		Controls.Add(messageTable);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (!AllPropertiesSet())
		{
			base.DataSourceID = "";
			DataSource = null;
			if (Xsl == null)
			{
				Xsl = "<xsl:stylesheet version=\"1.0\" xmlns:xsl=\"http://www.w3.org/1999/XSL/Transform\"></xsl:stylesheet>";
			}
		}
		_assemblyReferences = new string[1];
		_assemblyReferences[0] = "<%@ Register TagPrefix=\"SharePoint\" Namespace=\"Microsoft.Sharepoint.WebControls\" Assembly=\"Microsoft.SharePoint, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c\" %>";
		base.CreateChildControls();
	}

	protected virtual bool AllPropertiesSet()
	{
		if (!HasTimeBombExpired && !string.IsNullOrEmpty(LobSystemInstanceName) && !string.IsNullOrEmpty(EntityName))
		{
			return !string.IsNullOrEmpty(EntityNamespace);
		}
		return false;
	}

	protected virtual void OnEntityChanged()
	{
		entityChanged = false;
	}

	protected virtual string PropertiesNeededMessageHtml()
	{
		if (base.Zone != null)
		{
			return GetShowToolPaneHtml() + WCUtil.Text(LocStringId.BusinessDataWebPart_ChooseApplicationMessage_Text);
		}
		return WCUtil.Text(LocStringId.BusinessDataWebPart_NotConfiguredMessage);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void SetDataSourceProperties()
	{
		bdcDataControl.LobSystemInstanceName = LobSystemInstanceName;
		bdcDataControl.EntityName = EntityName;
		bdcDataControl.EntityNamespace = EntityNamespace;
		bdcDataControl.EntityId = EntityId;
		bdcDataControl.ID = "BdcDataSource" + ClientID;
		DataSource = bdcDataControl;
		bdcDataControl.Enabled = ShouldEnableDataSource() && (renderingStarted || dataFormWebPartCallBackMode);
	}

	protected abstract bool ShouldEnableDataSource();

	protected string GetConnectionItemsNeededMessage()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(StringResourceManager.GetString(LocStringId.BusinessDataWebPart_Select_Item));
		SPWebPartManager sPWebPartManager = (SPWebPartManager)WebPartManager.GetCurrentWebPartManager(Page);
		foreach (WebPartConnection connection in sPWebPartManager.Connections)
		{
			if (connection.Consumer.Equals(this))
			{
				stringBuilder.Append("<br>&nbsp;&nbsp;");
				stringBuilder.Append(SPHttpUtility.HtmlEncode(connection.Provider.Title));
			}
		}
		return stringBuilder.ToString();
	}

	protected abstract string GetDefaultXsl();

	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		argList.AddParameter("IsRTL", string.Empty, CultureInfo.CurrentCulture.TextInfo.IsRightToLeft ? "true" : string.Empty);
		argList.AddParameter("CurrentLCID", string.Empty, CultureInfo.CurrentCulture.LCID.ToString(CultureInfo.InvariantCulture));
		argList.AddParameter("DownloadStreamText", string.Empty, StringResourceManager.GetString(LocStringId.BusinessDataWebPart_Download_External_Data));
		base.ModifyXsltArgumentList(argList);
	}

	protected virtual bool UpgradeOrphanedProperties(IDictionary unknownProperties)
	{
		bool result = false;
		foreach (DictionaryEntry unknownProperty in unknownProperties)
		{
			string text = (string)unknownProperty.Key;
			if (text == "Entity")
			{
				EntityName = (string)unknownProperty.Value;
				result = true;
			}
			else if (text == "Application")
			{
				LobSystemInstanceName = (string)unknownProperty.Value;
				result = true;
			}
		}
		if (string.IsNullOrEmpty(EntityNamespace) && !string.IsNullOrEmpty(LobSystemInstanceName))
		{
			ILobSystem lobSystemOfInstanceBeforeUpgrade = BdcUtility.GetLobSystemOfInstanceBeforeUpgrade(LobSystemInstanceName);
			if (lobSystemOfInstanceBeforeUpgrade != null)
			{
				EntityNamespace = lobSystemOfInstanceBeforeUpgrade.Name;
				result = true;
			}
		}
		return result;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override bool ConnectToDataSourceControl()
	{
		if (AllPropertiesSet() && bdcDataControl != null && !string.IsNullOrEmpty(bdcDataControl.LobSystemInstanceName) && !string.IsNullOrEmpty(bdcDataControl.EntityName) && !string.IsNullOrEmpty(bdcDataControl.EntityNamespace))
		{
			return base.ConnectToDataSourceControl();
		}
		return false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (base.DataSources.Count == 0 || !(base.DataSources[0] is Microsoft.SharePoint.WebControls.BdcDataSource))
		{
			bdcDataControl = new Microsoft.SharePoint.WebControls.BdcDataSource();
		}
		else
		{
			bdcDataControl = (Microsoft.SharePoint.WebControls.BdcDataSource)base.DataSources[0];
		}
		bdcDataControl.Enabled = false;
		if (shouldMarkWebPartDirty && base.WebPartManager != null)
		{
			SetPersonalizationDirty();
			shouldMarkWebPartDirty = false;
		}
	}

	private static string GetDownloadExternalDataScripts()
	{
		return "\r\n\r\n    function DownloadExternalData(streamAccessorName, itemId, url)\r\n    {\r\n        var iFrameName = streamAccessorName + itemId + 'DownloadFrame'; // magic keyword to find the iframe\r\n        var iFrame = document.getElementById(iFrameName);\r\n        // Navigate to download url in the iFrame\r\n        iFrame.src = url;\r\n    }\r\n\r\n";
	}

	private string GetScriptForCallBack()
	{
		return " \r\nfunction " + bddwpDiv + "doCallback()\r\n{\r\n    if (typeof(EscapeFormAction) == \"function\")\r\n      EscapeFormAction();\r\n    var arg = 'GetLongRunningUI';\r\n    var div = document.getElementById('" + bddwpDiv + "');\r\n    var context = '';\r\n    if(div != null)\r\n    {\r\n        " + sCallBackFunctionInvocation + ";\r\n    }\r\n}\r\n\r\nfunction " + bddwpDiv + "showData(htmlToRender, context) \r\n{\r\n    document.getElementById('" + bddwpDiv + "').innerHTML = htmlToRender;\r\n}\r\n\r\nif(window.addEventListener)\r\n{\r\n    var eventToHook = browseris.nav ? 'DOMContentLoaded' : 'load';\r\n    window.addEventListener(eventToHook, " + bddwpDiv + "doCallback, false);\r\n}\r\nelse if(window.attachEvent)\r\n{\r\n    window.attachEvent('onload', " + bddwpDiv + "doCallback);\r\n}";
	}

	private string GetScriptForOnError()
	{
		return "\r\n                function OnError(message, context) \r\n                {\r\n                    alert('An unhandled exception has occurred:' + message);\r\n                }";
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string GetCallbackResult()
	{
		dataFormWebPartCallBackMode = true;
		string text = base.GetCallbackResult();
		dataFormWebPartCallBackMode = false;
		if (string.IsNullOrEmpty(text))
		{
			text = InvokeCallbackEvent(eventArgument);
		}
		return text;
	}

	protected string InvokeCallbackEvent(string eventArgument)
	{
		string result = string.Empty;
		if (string.Equals(eventArgument, "GetLongRunningUI", StringComparison.Ordinal))
		{
			StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
			HtmlTextWriter writer = new HtmlTextWriter(stringWriter);
			renderLongRunningUI = false;
			EnsureChildControls();
			RecursiveOnPreRender();
			RenderControl(writer);
			result = stringWriter.ToString();
		}
		return result;
	}

	internal virtual bool CanConnect(bool isProvider)
	{
		return AllPropertiesSet();
	}

	internal void ClearXslCache()
	{
		ResetXslCache();
	}

	internal static Control FindControl(ControlCollection controls, string controlId)
	{
		Control control = null;
		foreach (Control control4 in controls)
		{
			if (string.Equals(control4.ID, controlId, StringComparison.Ordinal))
			{
				control = control4;
				break;
			}
		}
		if (control == null)
		{
			foreach (Control control5 in controls)
			{
				control = FindControl(control5.Controls, controlId);
				if (control != null)
				{
					break;
				}
			}
		}
		return control;
	}

	internal abstract IView GetBdcView();

	internal abstract IMethodInstance GetMethodInstanceToExecute();

	internal string GetShowToolPaneHtml()
	{
		string result = string.Empty;
		if (base.Zone != null)
		{
			result = "<a href=\"#\" onclick=\"" + ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode) + "\" id = \"" + ClientID + "_OpenToolPane\">";
			result += WCUtil.Text(LocStringId.BusinessDataWebPart_OpenToolpane_Text);
			result += "</a>";
		}
		return result;
	}

	private void RecursiveOnPreRender()
	{
		MethodInfo method = typeof(Control).GetMethod("OnPreRender", BindingFlags.Instance | BindingFlags.NonPublic, null, new Type[1] { typeof(EventArgs) }, null);
		RecursiveOnPreRender(this, method, new object[1]
		{
			new EventArgs()
		});
	}

	private static void RecursiveOnPreRender(Control control, MethodInfo mi, object[] args)
	{
		mi.Invoke(control, args);
		foreach (Control control2 in control.Controls)
		{
			RecursiveOnPreRender(control2, mi, args);
		}
	}
}
