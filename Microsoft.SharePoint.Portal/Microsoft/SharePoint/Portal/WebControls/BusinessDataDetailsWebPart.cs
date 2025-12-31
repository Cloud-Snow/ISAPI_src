using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:BusinessDataDetailsWebPart")]
public sealed class BusinessDataDetailsWebPart : BusinessDataWebPart, IEntityInstanceProvider
{
	private class ActionBarTemplate : ITemplate
	{
		private BusinessDataDetailsWebPart webpart;

		private Page page;

		private IEntity entity;

		private Dictionary<Microsoft.SharePoint.WebControls.ToolBarButton, IAction> buttonsToFixup;

		private bool actionBarVisible;

		public ActionBarTemplate(BusinessDataDetailsWebPart webpart, Page page, IEntity entity)
		{
			this.webpart = webpart;
			this.page = page;
			this.entity = entity;
			buttonsToFixup = new Dictionary<Microsoft.SharePoint.WebControls.ToolBarButton, IAction>();
		}

		public void InstantiateIn(Control container)
		{
			INamedActionDictionary actions = entity.GetActions();
			foreach (string selectedAction in webpart.SelectedActions)
			{
				if (actions.ContainsKey(selectedAction))
				{
					IAction action = actions[selectedAction];
					actionBarVisible = true;
					container.Controls.Add(CreateActionButton(action));
				}
			}
			if (webpart.DisplayNewActions)
			{
				foreach (IAction value in actions.Values)
				{
					if (!webpart.SelectedActions.Contains(value.Name) && !webpart.DeselectedActions.Contains(value.Name))
					{
						actionBarVisible = true;
						container.Controls.Add(CreateActionButton(value));
					}
				}
			}
			webpart.actionBar.Visible = actionBarVisible;
		}

		public void FixupParametrizedActions()
		{
			if (!webpart.actionBar.Visible || buttonsToFixup.Count <= 0)
			{
				return;
			}
			string text = null;
			try
			{
				text = ((IEntityInstanceProvider)webpart).GetEntityInstanceId();
			}
			catch (Exception ex)
			{
				webpart.actionBar.Visible = false;
				ULS.SendTraceTag(947206194u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
				webpart.OverrideMessage(webpart.ConstructErrorMessage(ex, execution: true), isError: true, encode: false);
			}
			if (string.IsNullOrEmpty(text))
			{
				return;
			}
			foreach (KeyValuePair<Microsoft.SharePoint.WebControls.ToolBarButton, IAction> item in buttonsToFixup)
			{
				SetActionButtonUrl(BdcUtility.GetActionRedirectUrl(webpart, item.Value.Name, text), item.Value, item.Key);
			}
		}

		private Microsoft.SharePoint.WebControls.ToolBarButton CreateActionButton(IAction action)
		{
			Microsoft.SharePoint.WebControls.ToolBarButton toolBarButton = (Microsoft.SharePoint.WebControls.ToolBarButton)page.LoadControl("/" + SPUtility.GetControlTemplatesFolder(SPContext.Current.Site) + "/ToolBarButton.ascx");
			string toolTip = (toolBarButton.Text = BdcUtility.GetLocalizedName(action));
			toolBarButton.ToolTip = toolTip;
			toolBarButton.ImageUrl = BdcUtility.GetMappedUrl(action.ImageUrl);
			buttonsToFixup.Add(toolBarButton, action);
			return toolBarButton;
		}

		private void SetActionButtonUrl(string url, IAction action, Microsoft.SharePoint.WebControls.ToolBarButton actionButton)
		{
			if (action.IsOpenedInNewWindow)
			{
				actionButton.OnClientClick = "window.open('" + WCUtil.EcmaText(url) + "'); return false;";
				actionButton.NavigateUrl = "#";
			}
			else
			{
				actionButton.NavigateUrl = url;
			}
		}
	}

	public const string HideByDefaultProperty = "HideInItemWebPartByDefault";

	private const string O12SpecificFinderName = "ViewName";

	private bool isConnected;

	private bool connectedItemReceived;

	private string connectionError;

	private IEntityInstanceProvider provider;

	private IEntityInstance entityInstance;

	private string itemID = "";

	private string specificFinderName = "";

	private bool itemIDFromQuery;

	private List<string> fields;

	private List<string> deselectedFields;

	private List<string> deselectedActions;

	private List<string> selectedActions;

	private bool displayNewActions = true;

	public override bool ShouldDisplayToolBar
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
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

	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string SpecificFinderName
	{
		get
		{
			return specificFinderName;
		}
		set
		{
			specificFinderName = value;
		}
	}

	[DefaultValue(false)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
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

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[TypeConverter(typeof(ListConverter))]
	[WebBrowsable(false)]
	public List<string> Fields
	{
		get
		{
			return fields;
		}
		set
		{
			fields = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[TypeConverter(typeof(ListConverter))]
	[WebBrowsable(false)]
	public List<string> DeselectedFields
	{
		get
		{
			return deselectedFields;
		}
		set
		{
			deselectedFields = value;
		}
	}

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[TypeConverter(typeof(ListConverter))]
	[WebBrowsable(false)]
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

	[DefaultValue(null)]
	[Personalizable(PersonalizationScope.Shared)]
	[TypeConverter(typeof(ListConverter))]
	[WebBrowsable(false)]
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

	[DefaultValue(true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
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

	IEntity IEntityInstanceProvider.SelectedConsumerEntity
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.BdcEntity;
		}
	}

	public override bool AllowXSLTEditing => base.AllPropertiesSet();

	private string EffectiveItemID
	{
		get
		{
			string text = null;
			if (provider != null)
			{
				text = provider.GetEntityInstanceId();
			}
			if (string.IsNullOrEmpty(text) && ItemIDFromQuery && base.WebPartManager != null && Page != null)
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

	public BusinessDataDetailsWebPart()
	{
		fields = new List<string>();
		deselectedFields = new List<string>();
		selectedActions = new List<string>();
		deselectedActions = new List<string>();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEntityInstance IEntityInstanceProvider.GetEntityInstance(IView desiredView)
	{
		if (desiredView != null && !string.Equals(desiredView.Name, base.BdcEntity.GetDefaultSpecificFinderView().Name, StringComparison.Ordinal))
		{
			throw new NotSupportedException();
		}
		return GetEntityInstance();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	string IEntityInstanceProvider.GetEntityInstanceId()
	{
		return EffectiveItemID;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IEntityInstanceProvider.SetConsumerEntities(IList<IEntity> entities)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	void IEntityInstanceProvider.SetConsumerSystemInstance(ILobSystemInstance instance)
	{
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		List<ToolPart> list = new List<ToolPart>(base.GetToolParts());
		list.Insert(0, new BusinessDataDetailsToolPart());
		return list.ToArray();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void SetDataSourceProperties()
	{
		base.SetDataSourceProperties();
		bool flag = false;
		if (bdcDataControl.Enabled)
		{
			if (provider != null || entityInstance != null)
			{
				if (bdcDataControl.ParentEntityInstances.Count == 0)
				{
					IEntityInstance item = null;
					try
					{
						item = GetEntityInstance();
						flag = true;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(964328035u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
						OverrideMessage(ConstructErrorMessage(ex, execution: true), isError: true, encode: false);
						bdcDataControl.Enabled = false;
					}
					if (flag)
					{
						bdcDataControl.ParentEntityInstances.Add(item);
					}
				}
			}
			else if (!string.IsNullOrEmpty(EffectiveItemID))
			{
				bdcDataControl.ItemIDs = EntityInstanceIdEncoder.DecodeEntityInstanceId(EffectiveItemID);
			}
		}
		bdcDataControl.Mode = Microsoft.SharePoint.WebControls.BdcDataSourceMode.Item;
		IView bdcView = GetBdcView();
		if (bdcView != null)
		{
			bdcDataControl.SpecificFinderName = bdcView.Name;
		}
	}

	protected override bool AllPropertiesSet()
	{
		if (base.AllPropertiesSet())
		{
			if (!connectedItemReceived)
			{
				return !string.IsNullOrEmpty(EffectiveItemID);
			}
			return true;
		}
		return false;
	}

	internal override bool CanConnect(bool isProvider)
	{
		return base.AllPropertiesSet();
	}

	internal override IView GetBdcView()
	{
		IView result = null;
		if (base.BdcEntity != null)
		{
			result = ((!string.IsNullOrEmpty(SpecificFinderName)) ? base.BdcEntity.GetSpecificFinderView(SpecificFinderName) : base.BdcEntity.GetDefaultSpecificFinderView());
		}
		return result;
	}

	internal override IMethodInstance GetMethodInstanceToExecute()
	{
		IMethodInstance methodInstance = null;
		try
		{
			methodInstance = ((!string.IsNullOrEmpty(SpecificFinderName)) ? base.BdcEntity.GetMethodInstance(SpecificFinderName, MethodInstanceType.SpecificFinder) : base.BdcEntity.GetMethodInstance(base.BdcEntity.GetDefaultSpecificFinderView().Name, MethodInstanceType.SpecificFinder));
		}
		catch (Exception ex)
		{
			methodInstance = null;
			ULS.SendTraceTag(947206192u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
			OverrideMessage(ConstructErrorMessage(ex, execution: false), isError: true, encode: false);
		}
		return methodInstance;
	}

	protected override string PropertiesNeededMessageHtml()
	{
		if (!base.AllPropertiesSet())
		{
			return base.PropertiesNeededMessageHtml();
		}
		if (!isConnected)
		{
			string showToolPaneHtml = GetShowToolPaneHtml();
			return showToolPaneHtml + WCUtil.Text(LocStringId.BusinessDataWebPart_SelectItem_Text, BdcUtility.GetLocalizedName(base.BdcEntity));
		}
		if (connectionError != null)
		{
			return "<span class=\"ms-error\">" + connectionError + "</span>";
		}
		return GetConnectionItemsNeededMessage();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		checked
		{
			try
			{
				if (!AllPropertiesSet())
				{
					base.CreateChildControls();
					ClearPreviewHtml();
					return;
				}
				if (string.IsNullOrEmpty(Xsl))
				{
					Xsl = GetDefaultXsl();
					if (base.WebPartManager != null)
					{
						SetPersonalizationDirty();
					}
				}
				if (string.IsNullOrEmpty(Xsl))
				{
					Fields = null;
				}
				Hashtable hashtable = new Hashtable();
				Controls.Add(new BusinessDataConnectionInfoBar());
				IFieldCollection viewFields = GetViewFields();
				foreach (IField item in viewFields)
				{
					hashtable[item.Name] = item;
					if (item.TypeDescriptor.ContainsIdentifier)
					{
						base.ParameterValues.Collection["ColumnKey"] = "BdcIdentity";
					}
				}
				int i = 0;
				if (Fields != null)
				{
					for (i = 0; i < Fields.Count; i++)
					{
						IField field = (IField)hashtable[Fields[i]];
						if (field != null)
						{
							base.ParameterValues.Collection["ColName_" + i.ToString(CultureInfo.CurrentCulture)] = BdcUtility.GetLocalizedName(field);
							hashtable.Remove(Fields[i]);
						}
					}
				}
				if (base.ShouldDisplayStreamData)
				{
					bool flag = false;
					foreach (IMethodInstance value in base.BdcEntity.GetMethodInstances(MethodInstanceType.StreamAccessor).Values)
					{
						flag = true;
						base.ParameterValues.Collection["ColName_" + i.ToString(CultureInfo.CurrentCulture)] = BdcUtility.GetLocalizedName(value);
						i++;
					}
					if (flag)
					{
						string url = string.Format(CultureInfo.InvariantCulture, SPUtility.GetWebLayoutsFolder(SPContext.Current.Web) + "DownloadExternalData.aspx?{0}={1}&{2}={3}&{4}={5}&{6}=", "EntityNamespace", HttpUtility.UrlEncode(base.BdcEntity.Namespace), "EntityName", HttpUtility.UrlEncode(base.BdcEntity.Name), "LobSystemInstanceName", HttpUtility.UrlEncode(base.LobSystemInstanceName), "StreamAccessorName");
						base.ParameterValues.Collection["DownloadExternalDataUrl"] = BdcUtility.GetMappedUrl(url);
					}
				}
				base.CreateChildControls();
				ClearPreviewHtml();
				actionBar = (Microsoft.SharePoint.WebControls.ToolBar)Page.LoadControl("/" + SPUtility.GetControlTemplatesFolder(SPContext.Current.Site) + "/ToolBar.ascx");
				actionBar.ID = "BdwpActionBar";
				actionBar.EnableViewState = false;
				actionBar.Template_Buttons = new ActionBarTemplate(this, Page, base.BdcEntity);
				Controls.AddAt(0, actionBar);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(947206193u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
				OverrideMessage(ConstructErrorMessage(ex, execution: true), isError: true, encode: false);
			}
			finally
			{
				AddMessageControl();
			}
		}
	}

	protected override string GetDefaultXsl()
	{
		string result = null;
		if (AllPropertiesSet())
		{
			return BusinessDataWebPartXsl.GetDetailsXsl(null, this, Fields);
		}
		return result;
	}

	protected override bool ShouldEnableDataSource()
	{
		if (base.DesignMode)
		{
			return base.BdcEntity != null;
		}
		if (!connectedItemReceived)
		{
			return !string.IsNullOrEmpty(EffectiveItemID);
		}
		return true;
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (AllPropertiesSet() && actionBar != null && actionBar.Template_Buttons != null)
		{
			((ActionBarTemplate)actionBar.Template_Buttons).FixupParametrizedActions();
		}
	}

	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		if (base.BdcEntity != null)
		{
			argList.AddParameter("DataTableSummary", string.Empty, string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.BusinessDataDetailsWebPart_Data_Table_Summary), new object[2]
			{
				base.BdcEntity.Namespace,
				base.BdcEntity.Name
			}));
		}
		base.ModifyXsltArgumentList(argList);
	}

	protected override bool UpgradeOrphanedProperties(IDictionary unknownProperties)
	{
		bool flag = false;
		bool flag2 = false;
		foreach (DictionaryEntry unknownProperty in unknownProperties)
		{
			if ((string)unknownProperty.Key == "ViewName")
			{
				SpecificFinderName = (string)unknownProperty.Value;
				flag = true;
			}
		}
		flag2 = base.UpgradeOrphanedProperties(unknownProperties);
		if (!flag)
		{
			return flag2;
		}
		return true;
	}

	private void ClearPreviewHtml()
	{
		if (!base.DesignMode)
		{
			Control control = BusinessDataWebPart.FindControl(Controls, "ActionBarTable");
			if (control != null)
			{
				control.Controls.Clear();
				control.Visible = false;
			}
		}
	}

	private IFieldCollection GetViewFields()
	{
		IFieldCollection result = null;
		IView bdcView = GetBdcView();
		if (bdcView != null)
		{
			result = bdcView.Fields;
		}
		return result;
	}

	private IEntityInstance GetEntityInstance()
	{
		if (entityInstance == null)
		{
			if (provider != null)
			{
				try
				{
					entityInstance = provider.GetEntityInstance(null);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(964328036u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
					OverrideMessage(ConstructErrorMessage(ex, execution: true), isError: true, encode: false);
					entityInstance = null;
				}
			}
			else if (!string.IsNullOrEmpty(EffectiveItemID))
			{
				object[] userValues = EntityInstanceIdEncoder.DecodeEntityInstanceId(EffectiveItemID);
				entityInstance = BdcUtility.FindEntity(base.BdcEntity, GetBdcView().Name, userValues, base.LobSystemInstance);
			}
		}
		return entityInstance;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void EnsureInterfaces()
	{
	}

	[LocalizableConnectionProvider("BusinessDataWebPart_SelectedItemConnection_Text", "BDWP Item Provider", typeof(BusinessDataProviderConnectionPoint), AllowsMultipleConnections = true)]
	public IEntityInstanceProvider GetEntityInstanceProvider()
	{
		return this;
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
			provider.SetConsumerSystemInstance(base.LobSystemInstance);
			Collection<IEntity> collection = new Collection<IEntity>();
			collection.Add(base.BdcEntity);
			provider.SetConsumerEntities(collection);
			IEntity selectedConsumerEntity = provider.SelectedConsumerEntity;
			if (selectedConsumerEntity != null && selectedConsumerEntity.Id != base.BdcEntity.Id)
			{
				connectionError = WCUtil.Text(LocStringId.BusinessDataWebPart_EntityMismatchError, BdcUtility.GetLocalizedName(base.BdcEntity), BdcUtility.GetLocalizedName(selectedConsumerEntity));
				return;
			}
			string entityInstanceId = provider.GetEntityInstanceId();
			if (!string.IsNullOrEmpty(entityInstanceId))
			{
				this.provider = provider;
				connectedItemReceived = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(947206195u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, ex.ToString());
			connectionError = ConstructErrorMessage(ex, execution: true);
		}
	}
}
