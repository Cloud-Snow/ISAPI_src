using System;
using System.Collections.Generic;
using System.Reflection;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Represents the default tool part that is displayed in the tool pane for a Web Part that implements one or more custom properties (properties other than those provided by the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> base class).</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class CustomPropertyToolPart : ToolPart, IPropertySheetPropertiesFilter
{
	private System.Web.UI.WebControls.WebParts.WebPart _targetWebPart;

	private bool? _showAllProperties;

	private PropertyToolPartHelper _helper;

	private Dictionary<string, ExtendedPropertyInfo> m_propsCol;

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

	private bool ShowAllPropeties
	{
		get
		{
			if (!_showAllProperties.HasValue)
			{
				if (base.WebPartManager is SPWebPartManager sPWebPartManager)
				{
					_showAllProperties = sPWebPartManager.IsAllowedToScript(TargetWebPart);
				}
				else
				{
					_showAllProperties = true;
				}
			}
			return _showAllProperties.Value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" /> class.</summary>
	public CustomPropertyToolPart()
	{
		_helper = new PropertyToolPartHelper(this);
		base.PreRender += PropertySheetPreRender;
		base.Title = WebPartPageResource.GetString("Properties");
		ChromeType = PartChromeType.None;
	}

	/// <summary>Expands the specified category in the tool part. </summary>
	/// <param name="categoryIndex">The index of the category to expand.</param>
	public void Expand(int categoryIndex)
	{
		_helper.Expand(categoryIndex);
	}

	/// <summary>Expands the specified category in the tool part. </summary>
	/// <param name="categoryName">The name of the category to expand.</param>
	public void Expand(string categoryName)
	{
		_helper.Expand(categoryName);
	}

	/// <summary>Specifies whether a property should be created for the specified PropertyInfo object.</summary>
	/// <returns>true if the object specified by the <paramref name="pi" /> parameter is added to the property; otherwise, false.</returns>
	/// <param name="pi">The PropertyInfo object.</param>
	public bool ShouldAddProperty(PropertyInfo pi)
	{
		if (pi != null)
		{
			return ExtendedPropertyInfo.GetIsCustom(pi, _targetWebPart.GetType());
		}
		return false;
	}

	public bool ShouldMakeExtraChecks()
	{
		return true;
	}

	protected override void OnInit(EventArgs e)
	{
		EnsureChildControls();
		base.OnInit(e);
	}

	/// <summary>Called when the user clicks the OK or the Apply button in the tool pane to apply all property changes to the Web Part on the server. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void ApplyChanges()
	{
		_helper.ApplyChanges();
	}

	/// <summary>Called after the <see cref="M:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart.ApplyChanges" /> method has successfully applied all property changes to the instantiated Web Part on the server to allow a refresh of the tool parts displayed in the tool pane.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void SyncChanges()
	{
		_helper.SyncChanges();
	}

	private void PropertySheetPreRender(object sender, EventArgs eventArgs)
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

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		_helper.CreateChildControls();
		bool flag = base.WebPartManager is SPWebPartManager sPWebPartManager && sPWebPartManager.PersonalizationMode;
		m_propsCol = PropertySheetProperty.GetProperties(TargetWebPart, flag, this);
		if (ShowAllPropeties)
		{
			List<SPEditorPartProperty> list = new List<SPEditorPartProperty>();
			if (m_propsCol.Count != 0)
			{
				foreach (ExtendedPropertyInfo value in m_propsCol.Values)
				{
					SPEditorPartProperty sPEditorPartProperty = PropertySheetProperty.CreatePropertySheetProperty(TargetWebPart, value, useDefaultUI: true, null, null);
					sPEditorPartProperty.SyncChanges += OnSyncChanges;
					sPEditorPartProperty.ApplyChanges += OnApply;
					if (SPWebPartManager.CanUserScript(base.Web) || !sPEditorPartProperty.RequiresDesignerPermission)
					{
						list.Add(sPEditorPartProperty);
					}
				}
			}
			if (TargetWebPart is IWebPartToolPaneCustomProperties webPartToolPaneCustomProperties)
			{
				List<SPEditorPartProperty> toolPaneCustomProperties = webPartToolPaneCustomProperties.GetToolPaneCustomProperties(flag && TargetWebPart.IsShared);
				if (toolPaneCustomProperties != null)
				{
					foreach (SPEditorPartProperty item in toolPaneCustomProperties)
					{
						if (SPWebPartManager.CanUserScript(base.Web) || !item.RequiresDesignerPermission)
						{
							list.Add(item);
						}
					}
				}
			}
			if (list.Count != 0)
			{
				_helper.CreatePropertyGrid(list.ToArray(), Controls, TargetWebPart, base.Qualifier, m_propsCol);
			}
		}
		base.ChildControlsCreated = true;
	}

	private void OnSyncChanges(SPEditorPartProperty psp, SPEditorPartPropertySyncChangesEventArgs syncData)
	{
		if (base.WebPartManager is SPWebPartManager manager && m_propsCol.TryGetValue(psp.Name, out var value))
		{
			object propertyValue = PropertySheetProperty.GetPropertyValue(psp, manager, TargetWebPart, value);
			syncData.Value = propertyValue;
			syncData.Enabled = value.CanWrite;
		}
	}

	private bool OnApply(SPEditorPartProperty psp, SPEditorPartPropertyApplyChangesEventArgs eventArgs)
	{
		if (base.WebPartManager is SPWebPartManager manager && m_propsCol.TryGetValue(psp.Name, out var value))
		{
			object value2 = eventArgs.Value;
			if (TargetWebPart is XsltListViewWebPart && value.Name == "XmlDefinition" && value2 is string text && text != ((XsltListViewWebPart)TargetWebPart).XmlDefinition)
			{
				((XsltListViewWebPart)TargetWebPart).xmlDefinitionUpdated = true;
			}
			PropertySheetProperty.SetPropertyValue(psp, manager, TargetWebPart, value, value2);
		}
		return true;
	}
}
