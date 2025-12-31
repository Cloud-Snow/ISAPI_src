using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:BusinessDataActionsWebPart")]
public sealed class BusinessDataActionsWebPart : Microsoft.SharePoint.WebPartPages.WebPart, IEntityWebPart, IDesignTimeHtmlProvider
{
	private class ActionBarTemplate : ITemplate
	{
		private BusinessDataActionsWebPart webpart;

		private Page page;

		private IList<IAction> actionsToDisplay;

		private string itemId;

		public ActionBarTemplate(BusinessDataActionsWebPart webpart, Page page, IList<IAction> displayActions)
		{
			this.webpart = webpart;
			this.page = page;
			actionsToDisplay = displayActions;
		}

		public void InstantiateIn(Control container)
		{
			if (webpart.HasParameterizedActions)
			{
				itemId = webpart.GetEntityInstanceId();
			}
			foreach (IAction item in actionsToDisplay)
			{
				container.Controls.Add(CreateActionButton(item));
			}
		}

		private Microsoft.SharePoint.WebControls.ToolBarButton CreateActionButton(IAction action)
		{
			Microsoft.SharePoint.WebControls.ToolBarButton toolBarButton = (Microsoft.SharePoint.WebControls.ToolBarButton)page.LoadControl("/" + SPUtility.GetControlTemplatesFolder(SPContext.Current.Site) + "/ToolBarButton.ascx");
			string localizedName = BdcUtility.GetLocalizedName(action);
			toolBarButton.Text = SPHttpUtility.HtmlEncode(localizedName);
			toolBarButton.ToolTip = localizedName;
			toolBarButton.ImageUrl = BdcUtility.GetMappedUrl(action.ImageUrl);
			SetActionButtonUrl(BdcUtility.GetActionRedirectUrl(webpart, action.Name, itemId), action, toolBarButton);
			return toolBarButton;
		}

		private void SetActionButtonUrl(string url, IAction action, Microsoft.SharePoint.WebControls.ToolBarButton actionButton)
		{
			string mappedUrl = BdcUtility.GetMappedUrl(url);
			if (action.IsOpenedInNewWindow)
			{
				actionButton.OnClientClick = "window.open('" + WCUtil.EcmaText(mappedUrl) + "')";
			}
			else
			{
				actionButton.NavigateUrl = mappedUrl;
			}
		}
	}

	private string connectionError;

	private bool isConnected;

	private bool connectedItemReceived;

	private IEntityInstanceProvider provider;

	private string entityInstanceId;

	private List<string> selectedActions;

	private List<string> deselectedActions;

	private string entityName;

	private string entityNamespace;

	private long entityId;

	private IEntity bdcEntity;

	private ILobSystemInstance lobSystemInstance;

	private string lobSystemInstanceName;

	private bool itemIDFromQuery;

	private StyleType displayStyle;

	private string itemID;

	private bool displayNewActions = true;

	private bool hasParameterizedActions;

	private IMetadataCatalog metadataCatalog;

	private bool? hasTimeBombExpired;

	public IEntity BdcEntity
	{
		get
		{
			if (bdcEntity == null && !string.IsNullOrEmpty(EntityName) && !string.IsNullOrEmpty(EntityNamespace))
			{
				bdcEntity = BdcUtility.GetEntity(MetadataCatalog, this);
				if (bdcEntity != null && EntityId != bdcEntity.Id)
				{
					entityId = bdcEntity.Id;
					base.SaveProperties = true;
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

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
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
				lobSystemInstanceName = value;
				lobSystemInstance = null;
			}
		}
	}

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string EntityName
	{
		get
		{
			return entityName;
		}
		set
		{
			entityName = value;
			bdcEntity = null;
		}
	}

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string EntityNamespace
	{
		get
		{
			return entityNamespace;
		}
		set
		{
			entityNamespace = value;
			bdcEntity = null;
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
			entityId = value;
			bdcEntity = null;
		}
	}

	[Browsable(false)]
	public bool ShouldDisplayToolBar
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
	public bool ShouldDisplayAnimation
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	public string StyleSheet => string.Empty;

	[Browsable(false)]
	[DefaultValue(null)]
	[TypeConverter(typeof(ListConverter))]
	[WebPartStorage(Storage.Shared)]
	public List<string> SelectedActions
	{
		get
		{
			return selectedActions;
		}
		set
		{
			selectedActions = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(null)]
	[TypeConverter(typeof(ListConverter))]
	[WebPartStorage(Storage.Shared)]
	public List<string> DeselectedActions
	{
		get
		{
			return deselectedActions;
		}
		set
		{
			deselectedActions = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(StyleType.BulletedList)]
	[WebPartStorage(Storage.Shared)]
	public StyleType DisplayStyle
	{
		get
		{
			return displayStyle;
		}
		set
		{
			displayStyle = value;
		}
	}

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string ItemID
	{
		get
		{
			return itemID;
		}
		set
		{
			itemID = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(false)]
	[WebPartStorage(Storage.Shared)]
	public bool ItemIDFromQuery
	{
		get
		{
			return itemIDFromQuery;
		}
		set
		{
			itemIDFromQuery = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(true)]
	[WebPartStorage(Storage.Shared)]
	public bool DisplayNewActions
	{
		get
		{
			return displayNewActions;
		}
		set
		{
			displayNewActions = value;
		}
	}

	[Browsable(false)]
	[DefaultValue(false)]
	[WebPartStorage(Storage.Shared)]
	public bool HasParameterizedActions
	{
		get
		{
			return hasParameterizedActions;
		}
		set
		{
			hasParameterizedActions = value;
		}
	}

	internal IList<string> DisplayedActions
	{
		get
		{
			IList<string> list = SelectedActions;
			try
			{
				if (BdcEntity != null)
				{
					IList<IAction> actionsToDisplay = GetActionsToDisplay(BdcEntity);
					list = new List<string>();
					foreach (IAction item in actionsToDisplay)
					{
						list.Add(item.Name);
					}
				}
			}
			catch (MetadataException)
			{
				list = SelectedActions;
			}
			return list;
		}
	}

	private string EffectiveItemID
	{
		get
		{
			string text = null;
			if (provider != null)
			{
				text = provider.GetEntityInstanceId();
			}
			if (string.IsNullOrEmpty(text) && ItemIDFromQuery && base.WebPartManager != null && Page != null && !base.DesignMode)
			{
				text = SPRequestParameterUtility.GetValue<string>(Page.Request, "ItemID");
			}
			if (string.IsNullOrEmpty(text) && Page != null && !base.DesignMode)
			{
				string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "Identity");
				if (!string.IsNullOrEmpty(value))
				{
					text = BdcUtility.GetItemIdFromIdentity(value);
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				text = ItemID;
			}
			return text;
		}
	}

	private bool HasTimeBombExpired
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

	private IMetadataCatalog MetadataCatalog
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

	public BusinessDataActionsWebPart()
	{
		selectedActions = new List<string>();
		deselectedActions = new List<string>();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetDesignTimeHtml()
	{
		if (!base.DesignMode && base.Zone == null)
		{
			return WCUtil.Text(LocStringId.BusinessDataWebPart_Preview_Not_Available);
		}
		EnsureChildControls();
		StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		RenderControl(htmlTextWriter);
		htmlTextWriter.Close();
		return stringWriter.ToString();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		List<ToolPart> list = new List<ToolPart>(base.GetToolParts());
		list.Insert(0, new BusinessDataActionsToolPart());
		return list.ToArray();
	}

	public override void AfterDeserialize()
	{
		checked
		{
			if (base.UnknownXmlElements.Count > 0)
			{
				bool flag = false;
				XmlElement xmlElement = null;
				for (int num = base.UnknownXmlElements.Count - 1; num >= 0; num--)
				{
					xmlElement = base.UnknownXmlElements[num];
					if (xmlElement.Name == "Application")
					{
						LobSystemInstanceName = xmlElement.InnerText;
						base.UnknownXmlElements.RemoveAt(num);
						flag = true;
					}
					else if (xmlElement.Name == "Entity")
					{
						EntityName = xmlElement.InnerText;
						base.UnknownXmlElements.RemoveAt(num);
						flag = true;
					}
				}
				if (flag && !string.IsNullOrEmpty(LobSystemInstanceName) && string.IsNullOrEmpty(EntityNamespace))
				{
					ILobSystem lobSystemOfInstanceBeforeUpgrade = BdcUtility.GetLobSystemOfInstanceBeforeUpgrade(LobSystemInstanceName);
					if (lobSystemOfInstanceBeforeUpgrade != null)
					{
						EntityNamespace = lobSystemOfInstanceBeforeUpgrade.Name;
					}
				}
				if (flag)
				{
					base.SaveProperties = true;
				}
			}
			base.AfterDeserialize();
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		ULS.SendTraceTag(930115376u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "BusinessDataActionsWebPart::RenderWebPart key set to " + ItemID);
		string showToolPaneHtml = GetShowToolPaneHtml();
		if (!AllPropertiesSet())
		{
			string text = string.Empty;
			if (HasTimeBombExpired)
			{
				text = WCUtil.Text(LocStringId.MultiPage_TrialExpired_Text);
			}
			else if (string.IsNullOrEmpty(LobSystemInstanceName) || string.IsNullOrEmpty(EntityName) || string.IsNullOrEmpty(EntityNamespace))
			{
				text = ((base.Zone == null) ? WCUtil.Text(LocStringId.BusinessDataWebPart_NotConfiguredMessage) : (showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataActionsWebPart_NoEntitySelected)));
			}
			else if (hasParameterizedActions && string.IsNullOrEmpty(GetEntityInstanceId()))
			{
				if (isConnected)
				{
					text = ((connectionError == null) ? GetConnectionItemsNeededMessage() : connectionError);
				}
				else
				{
					text = WCUtil.Text(LocStringId.BusinessDataActionsWebPart_NoItemSelectedLine1);
					if (base.Zone != null)
					{
						text = text + showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataActionsWebPart_NoItemSelectedLine2);
					}
				}
			}
			if (!string.IsNullOrEmpty(text))
			{
				ShowErrorMessage(output, text);
				return;
			}
		}
		try
		{
			IList<IAction> actionsToDisplay = GetActionsToDisplay(BdcEntity);
			int count = BdcEntity.GetActions().Count;
			if (actionsToDisplay.Count == 0)
			{
				if (count > 0)
				{
					ShowErrorMessage(output, (base.Zone == null) ? WCUtil.Text(LocStringId.BusinessDataActionsWebPart_NoActionsSelected) : (showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataActionsWebPart_ChooseActions)));
				}
				else
				{
					ShowErrorMessage(output, WCUtil.Text(LocStringId.BusinessDataActionsWebPart_No_Actions_Text));
				}
			}
			else if (DisplayStyle == StyleType.ActionBar)
			{
				CreateToolBar(actionsToDisplay, output);
			}
			else
			{
				CreateList(actionsToDisplay, output);
			}
		}
		catch (ObjectNotFoundException ex)
		{
			ShowErrorMessage(output, BdcUtility.AppendCorrelationIdLine(WCUtil.Text(LocStringId.BusinessDataActionsWebPart_No_Item_Text)));
			ULS.SendTraceTag(947206005u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
		}
		catch (MetadataObjectNotFoundException ex2)
		{
			string text2 = WCUtil.Text(LocStringId.BusinessDataWebPart_EntityDeleted_Error);
			if (base.Zone != null)
			{
				text2 = text2 + showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataWebPart_Reconfigure_Error);
			}
			text2 = BdcUtility.AppendCorrelationIdLine(text2);
			ShowErrorMessage(output, text2);
			ULS.SendTraceTag(959543602u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "A metadata object required by the Actions web part could not be found. Error was: " + ex2.ToString());
		}
		catch (AuthenticationException ex3)
		{
			string accessDeniedErrorString = BdcUtility.GetAccessDeniedErrorString(ex3, displayCredentialsLink: true);
			accessDeniedErrorString = BdcUtility.AppendCorrelationIdLine(accessDeniedErrorString);
			ShowErrorMessage(output, accessDeniedErrorString);
			ULS.SendTraceTag(1681011814u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Method execution resulted in an AuthenticationException, probably because user's credentials are expired. Error was:" + ex3.ToString());
		}
		catch (Exception ex4)
		{
			string text3 = WCUtil.Text(LocStringId.BusinessDataActionsWebPart_Invalid_Entity);
			if (base.Zone != null)
			{
				text3 = text3 + showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataActionsWebPart_Type_Error_Text);
			}
			text3 = BdcUtility.AppendCorrelationIdLine(text3);
			ShowErrorMessage(output, text3);
			ULS.SendExceptionTag(930115378u, ULSCat.msoulscat_SPS_BusinessData, ex4);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		Controls.Add(new BusinessDataConnectionInfoBar());
	}

	private string GetEntityInstanceId()
	{
		if (string.IsNullOrEmpty(entityInstanceId))
		{
			if (provider != null)
			{
				try
				{
					entityInstanceId = provider.GetEntityInstanceId();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(964328033u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
					connectionError = ConstructErrorMessage(ex, execution: true);
					entityInstanceId = null;
				}
			}
			else if (!string.IsNullOrEmpty(EffectiveItemID))
			{
				entityInstanceId = EffectiveItemID;
			}
		}
		return entityInstanceId;
	}

	private string ConstructErrorMessage(Exception ex, bool execution)
	{
		if (ex is FormatException)
		{
			return BdcUtility.AppendCorrelationIdLine(StringResourceManager.GetString(LocStringId.BDCDataSourceView_FormatError));
		}
		return BdcUtility.ConstructErrorMessage(ex, lobSystemInstance, bdcEntity, execution, displayCredentialsLink: true);
	}

	private string GetConnectionItemsNeededMessage()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(WCUtil.Text(LocStringId.BusinessDataWebPart_Select_Item));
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

	private string GetShowToolPaneHtml()
	{
		if (base.Zone == null)
		{
			return string.Empty;
		}
		string text = "<a href=\"#\" onclick=\"" + ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode) + "\" id = \"" + ClientID + "_OpenToolPane\">";
		text += WCUtil.Text(LocStringId.BusinessDataWebPart_OpenToolpane_Text);
		return text + "</a>";
	}

	private bool AllPropertiesSet()
	{
		if (!string.IsNullOrEmpty(LobSystemInstanceName) && !string.IsNullOrEmpty(EntityName) && !string.IsNullOrEmpty(EntityNamespace) && SelectedActions.Count > 0)
		{
			if (hasParameterizedActions && !connectedItemReceived)
			{
				if (!string.IsNullOrEmpty(EffectiveItemID))
				{
					return HasTimeBombExpired;
				}
				return false;
			}
			return true;
		}
		return false;
	}

	private void CreateToolBar(IList<IAction> displayActions, HtmlTextWriter output)
	{
		Microsoft.SharePoint.WebControls.ToolBar toolBar = (Microsoft.SharePoint.WebControls.ToolBar)Page.LoadControl("/" + SPUtility.GetControlTemplatesFolder(SPContext.Current.Site) + "/ToolBar.ascx");
		toolBar.ID = "BdwpActionBar";
		toolBar.EnableViewState = false;
		toolBar.Template_Buttons = new ActionBarTemplate(this, Page, displayActions);
		Controls.Add(toolBar);
		RenderChildren(output);
	}

	private void CreateList(IList<IAction> displayActions, HtmlTextWriter output)
	{
		string itemId = null;
		if (HasParameterizedActions)
		{
			try
			{
				itemId = GetEntityInstanceId();
			}
			catch (ObjectNotFoundException ex)
			{
				if (HasParameterizedActions)
				{
					ShowErrorMessage(output, StringResourceManager.GetString(LocStringId.BusinessDataActionsWebPart_No_Item_Text));
					ULS.SendTraceTag(913388655u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception in BusinessDataActionsWebPart::RenderWebPart:" + ex.ToString());
					return;
				}
			}
		}
		Table table = new Table();
		foreach (IAction displayAction in displayActions)
		{
			AddActionRow(table, displayAction, itemId);
		}
		if (DisplayStyle == StyleType.BulletedList)
		{
			Controls.Add(new LiteralControl("<Ul>"));
			Controls.Add(table);
			Controls.Add(new LiteralControl("</Ul>"));
		}
		else
		{
			Controls.Add(table);
		}
		RenderChildren(output);
	}

	private IList<IAction> GetActionsToDisplay(IEntity entity)
	{
		IList<IAction> list = new List<IAction>();
		INamedActionDictionary actions = entity.GetActions();
		if (actions.Count != 0)
		{
			foreach (string selectedAction in SelectedActions)
			{
				if (actions.ContainsKey(selectedAction))
				{
					list.Add(actions[selectedAction]);
				}
			}
			if (DisplayNewActions)
			{
				foreach (IAction value in actions.Values)
				{
					if (!list.Contains(value) && !DeselectedActions.Contains(value.Name))
					{
						list.Add(value);
					}
				}
			}
		}
		return list;
	}

	private void AddActionRow(Table tblActions, IAction action, string itemId)
	{
		TableRow tableRow = new TableRow();
		HyperLink hyperLink = new HyperLink();
		if (action.IsOpenedInNewWindow)
		{
			hyperLink.Target = "_blank";
		}
		string actionRedirectUrl = BdcUtility.GetActionRedirectUrl(this, action.Name, itemId);
		hyperLink.Attributes.Add("href", actionRedirectUrl);
		hyperLink.Text = SPHttpUtility.HtmlEncode(BdcUtility.GetLocalizedName(action));
		TableCell tableCell = new TableCell();
		if (DisplayStyle == StyleType.BulletedList)
		{
			tableCell.Controls.Add(new LiteralControl("<li>"));
			tableCell.Controls.Add(hyperLink);
			tableCell.Controls.Add(new LiteralControl("</li>"));
		}
		else
		{
			tableCell.Controls.Add(hyperLink);
		}
		tableRow.Cells.Add(tableCell);
		tblActions.Rows.Add(tableRow);
	}

	private void ShowErrorMessage(HtmlTextWriter output, params string[] messages)
	{
		Table table = new Table();
		table.EnableViewState = false;
		foreach (string valueToEncode in messages)
		{
			TableRow tableRow = new TableRow();
			TableCell tableCell = new TableCell();
			tableCell.CssClass = "ms-vb";
			tableCell.Text = SPHttpUtility.NoEncode(valueToEncode);
			tableRow.Cells.Add(tableCell);
			table.Rows.Add(tableRow);
		}
		table.RenderControl(output);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void EnsureInterfaces()
	{
	}

	[LocalizableConnectionConsumer("BusinessDataWebPart_ItemConnection_Text", "BDWP Item", typeof(BusinessDataConsumerConnectionPoint))]
	public void SetConnectionInterface(IEntityInstanceProvider provider)
	{
		if (provider == null)
		{
			return;
		}
		isConnected = true;
		try
		{
			provider.SetConsumerSystemInstance(LobSystemInstance);
			Collection<IEntity> collection = new Collection<IEntity>();
			collection.Add(BdcEntity);
			provider.SetConsumerEntities(collection);
			IEntity selectedConsumerEntity = provider.SelectedConsumerEntity;
			if (selectedConsumerEntity != null && selectedConsumerEntity.Id != BdcEntity.Id)
			{
				connectionError = WCUtil.Text(LocStringId.BusinessDataWebPart_EntityMismatchError, BdcUtility.GetLocalizedName(BdcEntity), BdcUtility.GetLocalizedName(selectedConsumerEntity));
				return;
			}
			string value = provider.GetEntityInstanceId();
			if (!string.IsNullOrEmpty(value))
			{
				this.provider = provider;
				connectedItemReceived = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(925989482u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Exception occurred in BusinessDataActionWebPart.SetConnectionInterface " + ex.ToString());
			connectionError = ConstructErrorMessage(ex, execution: true);
		}
	}

	internal bool CanConnect()
	{
		if (!string.IsNullOrEmpty(LobSystemInstanceName) && !string.IsNullOrEmpty(EntityName))
		{
			return !string.IsNullOrEmpty(EntityNamespace);
		}
		return false;
	}
}
