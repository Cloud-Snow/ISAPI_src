using System;
using System.Collections;
using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents a tool part that can be used to show and modify Web Part base class properties</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class WebPartToolPart : ToolPart, IPropertySheetPropertiesFilter
{
	internal abstract class WebPartToolPartCategory : PropertyGridTable
	{
		private bool _inCustomToolPaneChecked;

		private bool _inCustomToolPane;

		private HashSet _hiddenItems;

		private Hashtable _rowToPropEnumHash = new Hashtable();

		private WebPartToolPart m_WebPartToolPart;

		protected bool InCustomToolPane
		{
			get
			{
				if (!_inCustomToolPaneChecked)
				{
					_inCustomToolPane = Utility.CheckForCustomToolpane(WebPartToolPart.WebPartManager.Page);
					_inCustomToolPaneChecked = true;
				}
				return _inCustomToolPane;
			}
		}

		protected WebPartToolPart WebPartToolPart => m_WebPartToolPart;

		public HashSet HiddenItems
		{
			get
			{
				return _hiddenItems;
			}
			set
			{
				_hiddenItems = value;
			}
		}

		protected bool BasicallyHidden(Properties prop, string propName)
		{
			if (!HiddenItems.Contains(prop))
			{
				return !WebPartToolPart.PersonalizablePropertyInfo.ContainsKey(propName);
			}
			return true;
		}

		protected virtual bool ShouldHideRow(Properties prop, string propName)
		{
			return BasicallyHidden(prop, propName);
		}

		protected PropertySheetRow CreateAddRow(Properties prop, string propName, string labelText, string tooltipText)
		{
			PropertySheetRow result = null;
			if (WebPartToolPart.PersonalizablePropertyInfo.TryGetValue(propName, out var value))
			{
				SPEditorPartProperty sPEditorPartProperty = PropertySheetProperty.CreatePropertySheetProperty(_targetWebPart, value, useDefaultUI: false, labelText, null);
				if (sPEditorPartProperty != null)
				{
					sPEditorPartProperty.Description = tooltipText;
					if (!BasicallyHidden(prop, propName))
					{
						result = AddRow(sPEditorPartProperty, value, prop);
					}
				}
			}
			return result;
		}

		protected PropertySheetRow CreateAddUrlLinkRow(Properties prop, string propName, string labelText, string tooltipText)
		{
			PropertySheetRow propertySheetRow = null;
			propertySheetRow = CreateAddRow(prop, propName, labelText, tooltipText);
			if (propertySheetRow != null)
			{
				propertySheetRow.SetUrlLink = true;
			}
			return propertySheetRow;
		}

		protected PropertySheetRow AddRow(SPEditorPartProperty partProperty, ExtendedPropertyInfo propInfo, Properties prop)
		{
			PropertySheetRow propertySheetRow = base.AddRow(partProperty);
			_rowToPropEnumHash[propertySheetRow] = prop;
			WebPartToolPart.OnPostAddRow(_targetWebPart, partProperty, propInfo, propertySheetRow);
			return propertySheetRow;
		}

		internal void AddRow(SPEditorPartProperty partProperty, ExtendedPropertyInfo propInfo, PropertySheetRow row, Properties prop)
		{
			base.AddRow(row);
			_rowToPropEnumHash[row] = prop;
			WebPartToolPart.OnPostAddRow(_targetWebPart, partProperty, propInfo, row);
		}

		internal new PropertySheetRow AddRow(SPEditorPartProperty partProperty)
		{
			return null;
		}

		internal new void AddRow(PropertySheetRow row)
		{
		}

		public WebPartToolPartCategory(WebPartToolPart webPartToolPart, System.Web.UI.WebControls.WebParts.WebPart targetWebPart, string id)
			: base(targetWebPart, id)
		{
			m_WebPartToolPart = webPartToolPart;
		}

		public void SyncUI()
		{
			ShowHideRows();
		}

		protected void ShowHideRows()
		{
			foreach (TableRow row in base.Rows)
			{
				if (row is PropertySheetRow)
				{
					PropertySheetRow propertySheetRow = (PropertySheetRow)row;
					propertySheetRow.Visible = !ShouldHideRow((Properties)_rowToPropEnumHash[row], propertySheetRow.Property.Name);
				}
			}
		}
	}

	/// <summary>Represents the base properties of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> class.</summary>
	public enum Properties
	{
		/// <summary>The initial state of the Web Part frame.</summary>
		FrameState,
		/// <summary>The height of the Web Part.</summary>
		Height,
		/// <summary>The width of the Web Part</summary>
		Width,
		/// <summary>The style of the Web Part frame.</summary>
		FrameType,
		/// <summary>A value that sets the text direction of the Web Part.</summary>
		Direction,
		/// <summary>The string identifier for the zone in which the Web Part is located.</summary>
		ZoneID,
		/// <summary>An integer value that specifies the order in which the Web Part appears within a zone.</summary>
		PartOrder,
		/// <summary>A value that specifies whether the Web Part is displayed or hidden on the page.</summary>
		IsVisible,
		/// <summary>A value that specifies whether the Web Part can be minimized.</summary>
		AllowMinimize,
		/// <summary>A value that specifies whether the Web Part can be removed from a Web Part Page</summary>
		AllowRemove,
		/// <summary>A value that specifies whether the Web Part can be moved to a different zone.</summary>
		AllowZoneChange,
		/// <summary>The Web address or file system path to an HTML file that holds optional information about the Web Part.</summary>
		DetailLink,
		/// <summary>Text that appears when a user rests the mouse pointer on the title or icons of the Web Part.</summary>
		Description,
		/// <summary>The Web address or file system path to a help file in HTML format.</summary>
		HelpLink,
		/// <summary>The URL to an image file containing a 16 x 16 pixel image.</summary>
		PartImageLarge,
		/// <summary>This value is not currently used by the Web Part infrastructure, and is reserved for future use by Microsoft.</summary>
		PartImageSmall,
		/// <summary>The message used to indicate that the Web Part assembly file is missing.</summary>
		MissingAssembly,
		/// <summary>The text heading at the top of the Web Part.</summary>
		Title,
		/// <summary>A value that specifies whether the Web Part is rendered in the page.</summary>
		IsIncluded,
		/// <summary>A string that specifies the criteria for displaying the Web Part.</summary>
		IsIncludedFilter,
		/// <summary>A value that controls whether the values of sensitive properties in personal view can be exported to a Web Part description file (.dwp).</summary>
		ExportControlledProperties,
		ID,
		AllowConnect,
		AllowEdit,
		AllowHide,
		HelpMode,
		DirectionAspNet,
		Zone,
		Hidden,
		IsClosed,
		AllowClose,
		ChromeType,
		ChromeState,
		ZoneIndex,
		ExportMode,
		TitleUrl,
		HelpUrl,
		CatalogIconImageUrl,
		TitleIconImageUrl,
		ImportErrorMessage,
		AuthorizationFilter
	}

	/// <summary>Represents the categories of base properties that are available for an instance of the WebPartToolPart tool part.</summary>
	public enum Categories
	{
		/// <summary>The Appearance category of properties.</summary>
		Appearance,
		/// <summary>The Layout category of properties.</summary>
		Layout,
		/// <summary>The Advanced category of properties.</summary>
		Advanced
	}

	internal static Hashtable EquivalentAspNetProperties = BuildEquivalentProperties();

	private System.Web.UI.WebControls.WebParts.WebPart _targetWebPart;

	private HashSet _hiddenItems;

	private PropertyToolPartHelper _helper;

	private WebPartToolPartCategory _layoutCategory;

	private WebPartToolPartCategory _advancedCategory;

	private WebPartToolPartCategory _appearanceCategory;

	private Dictionary<string, ExtendedPropertyInfo> m_personalizablePropertyInfo;

	private System.Web.UI.WebControls.WebParts.WebPart TargetWebPart
	{
		get
		{
			if (_targetWebPart == null)
			{
				if (base.ParentToolPane == null || base.ParentToolPane.SelectedAspWebPart == null)
				{
					throw new InvalidOperationException();
				}
				_targetWebPart = base.ParentToolPane.SelectedAspWebPart;
			}
			return _targetWebPart;
		}
	}

	internal Dictionary<string, ExtendedPropertyInfo> PersonalizablePropertyInfo => m_personalizablePropertyInfo;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartToolPart" /> class.</summary>
	public WebPartToolPart()
	{
		_helper = new PropertyToolPartHelper(this);
		base.PreRender += WebPartToolPartPreRender;
		ChromeType = PartChromeType.None;
		_hiddenItems = new HashSet();
	}

	internal static Hashtable BuildEquivalentProperties()
	{
		Hashtable hashtable = new Hashtable();
		hashtable.Add(Properties.FrameState, Properties.ChromeState);
		hashtable.Add(Properties.FrameType, Properties.ChromeType);
		hashtable.Add(Properties.Direction, Properties.DirectionAspNet);
		hashtable.Add(Properties.ZoneID, Properties.Zone);
		hashtable.Add(Properties.PartOrder, Properties.ZoneIndex);
		hashtable.Add(Properties.DetailLink, Properties.TitleUrl);
		hashtable.Add(Properties.PartImageSmall, Properties.TitleIconImageUrl);
		hashtable.Add(Properties.PartImageLarge, Properties.CatalogIconImageUrl);
		hashtable.Add(Properties.IsIncluded, Properties.IsClosed);
		hashtable.Add(Properties.AllowRemove, Properties.AllowClose);
		hashtable.Add(Properties.IsIncludedFilter, Properties.AuthorizationFilter);
		hashtable.Add(Properties.ExportControlledProperties, Properties.ExportMode);
		hashtable.Add(Properties.MissingAssembly, Properties.ImportErrorMessage);
		hashtable.Add(Properties.HelpLink, Properties.HelpUrl);
		hashtable.Add(Properties.IsVisible, Properties.Hidden);
		return hashtable;
	}

	/// <summary>Hides the specified base property of the tool part. </summary>
	/// <param name="property">One of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartToolPart.Properties" /> values.</param>
	public void Hide(Properties property)
	{
		_hiddenItems.Add(property);
		if (EquivalentAspNetProperties.Contains(property))
		{
			Properties properties = (Properties)EquivalentAspNetProperties[property];
			if (!_hiddenItems.Contains(properties))
			{
				_hiddenItems.Add(properties);
			}
		}
	}

	/// <summary>Expands the specified tool part category. </summary>
	/// <param name="category">One of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartToolPart.Categories" /> values.</param>
	public void Expand(Categories category)
	{
		_helper.Expand((int)category);
	}

	/// <summary>Specifies whether a property should be created for the specified PropertyInfo object.</summary>
	/// <returns>true if the object specified by the <paramref name="pi" /> parameter is added to the property; otherwise, false.</returns>
	/// <param name="pi">The PropertyInfo object.</param>
	public bool ShouldAddProperty(PropertyInfo pi)
	{
		if (pi != null)
		{
			return PropertySheetProperty.DirectlyAccessibleProps.ContainsKey(pi.Name);
		}
		return false;
	}

	public bool ShouldMakeExtraChecks()
	{
		return false;
	}

	/// <summary>Applies all property changes to the Web Part on the server. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ApplyChanges()
	{
		_helper.ApplyChanges();
	}

	/// <summary>Refreshes the tool parts displayed in the tool pane after the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPartToolPart.ApplyChanges" /> method has successfully applied all property changes to the instantiated Web Part on the server.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void SyncChanges()
	{
		_helper.SyncChanges();
		if (_layoutCategory != null && _advancedCategory != null && _appearanceCategory != null)
		{
			_layoutCategory.SyncUI();
			_advancedCategory.SyncUI();
			_appearanceCategory.SyncUI();
		}
	}

	internal void OnPostAddRow(System.Web.UI.WebControls.WebParts.WebPart targetWebPart, SPEditorPartProperty partProperty, ExtendedPropertyInfo propInfo, PropertySheetRow propertySheetRow)
	{
		partProperty.SyncChanges += OnSyncChanges;
		partProperty.ApplyChanges += OnApply;
		propertySheetRow.SetBuilderData(targetWebPart, propInfo);
	}

	private void OnSyncChanges(SPEditorPartProperty partProperty, SPEditorPartPropertySyncChangesEventArgs syncData)
	{
		ExtendedPropertyInfo extendedPropertyInfo = (ExtendedPropertyInfo)PropertySheetProperty.DirectlyAccessibleProps[partProperty.Name];
		SPWebPartManager sPWebPartManager = base.WebPartManager as SPWebPartManager;
		if (extendedPropertyInfo != null && sPWebPartManager != null)
		{
			object propertyValue = PropertySheetProperty.GetPropertyValue(partProperty, sPWebPartManager, TargetWebPart, extendedPropertyInfo);
			syncData.Value = propertyValue;
			syncData.Enabled = IsDirectlyAccessiblePropertyEnabled(sPWebPartManager, extendedPropertyInfo);
		}
	}

	private bool OnApply(SPEditorPartProperty partProperty, SPEditorPartPropertyApplyChangesEventArgs eventArgs)
	{
		ExtendedPropertyInfo extendedPropertyInfo = (ExtendedPropertyInfo)PropertySheetProperty.DirectlyAccessibleProps[partProperty.Name];
		SPWebPartManager sPWebPartManager = base.WebPartManager as SPWebPartManager;
		if (extendedPropertyInfo != null && sPWebPartManager != null && IsDirectlyAccessiblePropertyEnabled(sPWebPartManager, extendedPropertyInfo))
		{
			object value = eventArgs.Value;
			PropertySheetProperty.SetPropertyValue(partProperty, sPWebPartManager, TargetWebPart, extendedPropertyInfo, value);
		}
		return true;
	}

	private bool IsDirectlyAccessiblePropertyEnabled(SPWebPartManager manager, ExtendedPropertyInfo propInfo)
	{
		bool flag = true;
		switch (propInfo.Name)
		{
		case "ChromeState":
		{
			bool flag4 = !_targetWebPart.AllowMinimize && manager != null && manager.GetPermissions(_targetWebPart) == Permissions.AllProperties;
			flag = !flag4;
			break;
		}
		case "AllowEdit":
		{
			bool flag3 = manager.GetPermissions(_targetWebPart) == Permissions.AllProperties && !SPWebPartManager.GetAllowEditingInPersonalView(_targetWebPart);
			flag = !flag3;
			break;
		}
		case "AllowHide":
		case "AllowZoneChange":
		case "Hidden":
		case "Height":
		case "IsClosed":
		case "Width":
		case "Zone":
		case "ZoneIndex":
		case "AllowClose":
		{
			bool flag2 = manager.GetPermissions(_targetWebPart) == Permissions.AllProperties && !SPWebPartManager.GetAllowLayoutChange(_targetWebPart);
			flag = !flag2;
			if (flag)
			{
				switch (propInfo.Name)
				{
				case "AllowClose":
					flag = manager.GetZoneID(_targetWebPart) != "wpz";
					break;
				case "Zone":
					flag = _targetWebPart.AllowZoneChange || manager.GetPermissions(_targetWebPart) != Permissions.AllProperties;
					break;
				}
			}
			else
			{
				switch (propInfo.Name)
				{
				case "Width":
				case "Height":
					flag = manager.GetZoneID(_targetWebPart) == "wpz";
					break;
				}
			}
			break;
		}
		}
		return flag;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		_helper.CreateChildControls();
		SPWebPartManager sPWebPartManager = base.WebPartManager as SPWebPartManager;
		m_personalizablePropertyInfo = PropertySheetProperty.GetProperties(TargetWebPart, sPWebPartManager?.PersonalizationMode ?? false, this);
		_appearanceCategory = new WebPartToolPartAppearance(this, TargetWebPart, base.Qualifier + "_AppearanceCategory");
		_helper.AddTable(_appearanceCategory);
		_appearanceCategory.HiddenItems = _hiddenItems;
		bool expandedByDefault = _helper.ShouldExpand(0);
		if (!_appearanceCategory.Empty)
		{
			Controls.Add(new TPPanel(WebPartPageResource.GetString("Appearance"), _appearanceCategory, expandedByDefault));
		}
		_layoutCategory = new WebPartToolPartLayout(this, TargetWebPart, base.Qualifier + "_LayoutCategory");
		_helper.AddTable(_layoutCategory);
		_layoutCategory.HiddenItems = _hiddenItems;
		bool expandedByDefault2 = _helper.ShouldExpand(1);
		if (!_layoutCategory.Empty)
		{
			Controls.Add(new TPPanel(WebPartPageResource.GetString("Layout"), _layoutCategory, expandedByDefault2));
		}
		_advancedCategory = new WebPartToolPartAdvanced(this, TargetWebPart, base.Qualifier + "_AdvancedCategory");
		_helper.AddTable(_advancedCategory);
		_advancedCategory.HiddenItems = _hiddenItems;
		bool expandedByDefault3 = _helper.ShouldExpand(2);
		if (!_advancedCategory.Empty)
		{
			Controls.Add(new TPPanel(WebPartPageResource.GetString("Advanced"), _advancedCategory, expandedByDefault3));
		}
		base.ChildControlsCreated = true;
	}

	private void WebPartToolPartPreRender(object sender, EventArgs eventArgs)
	{
		bool inCustomizationMode;
		bool inPersonalizationMode;
		if (base.WebPartManager is SPWebPartManager sPWebPartManager)
		{
			inCustomizationMode = sPWebPartManager.CustomizationMode;
			inPersonalizationMode = sPWebPartManager.PersonalizationMode;
		}
		else
		{
			inCustomizationMode = false;
			inPersonalizationMode = false;
		}
		_helper.PreRender(inCustomizationMode, inPersonalizationMode);
	}
}
