using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Provides the common behaviors of mobile rendering controls in Windows SharePoint Services. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileComponent : MobileControl
{
	private SPMobileComponent m_parentMobileComponent;

	private SPContext m_SPContext;

	private Guid m_ListId = Guid.Empty;

	private SPList m_List;

	private Guid m_ViewId = Guid.Empty;

	private SPView m_View;

	private string m_MobileDefaultViewUrl;

	private int m_ItemId;

	private SPItem m_Item;

	private SPMobileFileItemNavigation m_fileItemNavigation;

	private SPField m_Field;

	private string m_TemplateName;

	private ITemplate m_Template;

	private SPMobileTemplateContainer m_Container;

	private bool m_WeightLess;

	private bool m_EllipsisEnabled = true;

	private bool m_Linkable;

	internal SPMobileComponent ParentMobileComponent
	{
		get
		{
			if (m_parentMobileComponent == null)
			{
				m_parentMobileComponent = GetParentMobileComponent(this);
			}
			return m_parentMobileComponent;
		}
	}

	protected virtual SPContext SharePointContext
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_SPContext == null && parentMobileComponent != null)
			{
				m_SPContext = parentMobileComponent.SharePointContext;
			}
			if (m_SPContext == null)
			{
				m_SPContext = SPContext.GetContext(Context);
				m_SPContext.FormContext.FormMode = ControlMode;
			}
			return m_SPContext;
		}
	}

	/// <summary>Gets an object holding information about the cultural context. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPRegionalSettings" /> object holding cultural context information.</returns>
	protected virtual SPRegionalSettings RegionalSettings
	{
		get
		{
			if (SharePointContext != null)
			{
				return SharePointContext.RegionalSettings;
			}
			return null;
		}
	}

	/// <summary>Gets an object holding information about the context that is especially relevant to mobile computing, such as the markup language of the mobile device. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPMobileContext" /> object holding mobile context information.</returns>
	protected virtual SPMobileContext MobileContext => SharePointContext.MobileContext;

	/// <summary>Gets the current SharePoint site. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> that represents the current SharePoint site. </returns>
	public virtual SPWeb Web
	{
		get
		{
			SPWeb web = SharePointContext.Web;
			if (web == null)
			{
				ULS.SendTraceTag(963016549u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPMobileComponent.Web: {0} is null.", web);
				throw new SPException(SPResource.GetString("NoWebException"));
			}
			return web;
		}
	}

	/// <summary>Gets or sets the ID of the object in the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.List" /> property. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the ID of the <see cref="T:Microsoft.SharePoint.SPList" /> object in the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.List" /> property.</returns>
	public virtual Guid ListId
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_ListId == Guid.Empty && parentMobileComponent != null)
			{
				m_ListId = parentMobileComponent.ListId;
			}
			if (m_ListId == Guid.Empty && MobileContext != null)
			{
				m_ListId = SharePointContext.ListId;
			}
			return m_ListId;
		}
		set
		{
			m_ListId = value;
		}
	}

	/// <summary>Gets or sets the list that is rendered when <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> represents a list. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list. </returns>
	public virtual SPList List
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_List == null && parentMobileComponent != null)
			{
				m_List = parentMobileComponent.List;
			}
			if (m_List == null && SharePointContext != null)
			{
				m_List = SharePointContext.List;
			}
			return m_List;
		}
		set
		{
			m_List = value;
			if (m_List != null)
			{
				ListId = m_List.ID;
			}
		}
	}

	/// <summary>Gets or sets the GUID of the current view. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that serves as the ID of the current view. </returns>
	public virtual Guid ViewId
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_ViewId == Guid.Empty && parentMobileComponent != null)
			{
				m_ViewId = parentMobileComponent.ViewId;
			}
			if (m_ViewId == Guid.Empty && MobileContext != null)
			{
				m_ViewId = MobileContext.ViewId;
			}
			return m_ViewId;
		}
		set
		{
			m_ViewId = value;
		}
	}

	/// <summary>Gets or sets the current view for the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> when it represents a list. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> that represents the current view of the list represented by the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" />. </returns>
	public virtual SPView View
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_View == null && parentMobileComponent != null)
			{
				m_View = parentMobileComponent.View;
			}
			if (m_View == null && MobileContext != null)
			{
				m_View = MobileContext.View;
			}
			return m_View;
		}
		set
		{
			m_View = value;
			if (m_View != null)
			{
				ViewId = m_View.ID;
			}
		}
	}

	public string MobileDefaultViewUrl
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_MobileDefaultViewUrl == null && parentMobileComponent != null)
			{
				m_MobileDefaultViewUrl = parentMobileComponent.MobileDefaultViewUrl;
			}
			if (m_MobileDefaultViewUrl == null)
			{
				m_MobileDefaultViewUrl = List.MobileDefaultViewUrl;
			}
			return m_MobileDefaultViewUrl;
		}
		set
		{
			m_MobileDefaultViewUrl = value;
		}
	}

	/// <summary>Gets or sets the ID of object in the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.Item" /> property. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the ID of the <see cref="T:Microsoft.SharePoint.SPItem" /> object in the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.Item" /> property</returns>
	public virtual int ItemId
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_ItemId == 0 && parentMobileComponent != null)
			{
				m_ItemId = parentMobileComponent.ItemId;
			}
			if (m_ItemId == 0 && MobileContext != null)
			{
				m_ItemId = SharePointContext.ItemId;
			}
			return m_ItemId;
		}
		set
		{
			m_ItemId = value;
		}
	}

	/// <summary>Gets or sets the current list item (which is the item that is rendered when <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> represents a list item). </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPItem" /> object that represents the list item. </returns>
	public virtual SPItem Item
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_Item == null && parentMobileComponent != null)
			{
				m_Item = parentMobileComponent.Item;
			}
			if (m_Item == null && MobileContext != null)
			{
				m_Item = SharePointContext.Item;
			}
			if (m_Item != null)
			{
				ItemId = m_Item.ID;
			}
			return m_Item;
		}
		set
		{
			m_Item = value;
			if (m_Item != null)
			{
				ItemId = m_Item.ID;
			}
		}
	}

	/// <summary>Gets or sets the current list item (which is the item that is rendered when <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> represents a list item). </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item. </returns>
	public virtual SPListItem ListItem
	{
		get
		{
			return Item as SPListItem;
		}
		set
		{
			Item = value;
		}
	}

	internal Link FileItemNavigation
	{
		get
		{
			if (m_fileItemNavigation == null && IsFileItem())
			{
				m_fileItemNavigation = new SPMobileFileItemNavigation(ListItem.File);
			}
			return m_fileItemNavigation;
		}
	}

	internal Link FolderItemNavigation
	{
		get
		{
			if (!IsFolderItem())
			{
				return null;
			}
			string name = ListItem.Folder.Name;
			SPFolder currentFolder = MobileContext.CurrentFolder ?? List.RootFolder;
			Link link = SPMobileUtility.CreateFolderNavigation(name, List, View, currentFolder);
			if (link == null)
			{
				ULS.SendTraceTag(942893682u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPMobileComputedField.FolderNavigation: {0} is null.", link);
			}
			return link;
		}
	}

	public string FieldName { get; set; }

	/// <summary>Gets or sets the field that is rendered when the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> is a field-rendering control. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPField" /> that specifies the field that is rendered when the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> is a field-rendering control. </returns>
	public virtual SPField Field
	{
		get
		{
			SPMobileComponent parentMobileComponent = ParentMobileComponent;
			if (m_Field == null && parentMobileComponent != null)
			{
				m_Field = parentMobileComponent.Field;
			}
			if (m_Field == null && !string.IsNullOrEmpty(FieldName) && List != null)
			{
				m_Field = List.Fields.GetFieldByInternalName(FieldName, bThrowException: false);
				if (m_Field == null)
				{
					ULS.SendTraceTag(1668036971u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPMobileComponent.Field: Column '{0}' does not exist.", FieldName);
				}
			}
			return m_Field;
		}
		set
		{
			m_Field = value;
		}
	}

	/// <summary>Gets the collection of fields for the list when <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> represents a list item. </summary>
	/// <returns>An <see cref="T:System.Collections.ArrayList" /> of all the list's field controls when <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> represents a list item.</returns>
	public virtual ArrayList FieldControlCollection => SharePointContext.FormContext.FieldControlCollection;

	/// <summary>Gets the type of current page. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.PAGETYPE" /> value that indicates the type of the current page.</returns>
	public virtual PAGETYPE PageType => MobileContext.PageType;

	/// <summary>Gets an object that specifies whether the control's mode is for the New form, the Display form, or the Edit form. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.WebControls.SPControlMode" /> object that specifies whether the control's mode is for the New form, the Display form, or the Edit form. The default is <see cref="F:Microsoft.SharePoint.WebControls.SPControlMode.Display" />.</returns>
	public virtual SPControlMode ControlMode => MobileContext.ControlMode;

	/// <summary>Gets a value that indicates whether the page is a form, rather than a list view page or home page. </summary>
	/// <returns>true if the page is a form; otherwise, false. </returns>
	public virtual bool IsForm => MobileContext.IsForm;

	/// <summary>Gets a value that indicates whether the page is a list view, rather than a form or home page. </summary>
	/// <returns>true if the page is a list view; otherwise, false. </returns>
	public virtual bool IsView => MobileContext.IsView;

	/// <summary>Gets a value that indicates whether the current application allows deleted items to be put into the Recycle Bin instead of deleted entirely. </summary>
	/// <returns>true if the current web site is associated with an <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object and that object enables use of the Recycle Bin; otherwise, false. The default is false.</returns>
	public bool RecycleBinEnabled
	{
		get
		{
			SPWebApplication sPWebApplication = null;
			if (SharePointContext != null && SharePointContext.Site != null)
			{
				sPWebApplication = SharePointContext.Site.WebApplication;
				if (sPWebApplication != null)
				{
					return sPWebApplication.RecycleBinEnabled;
				}
			}
			return false;
		}
	}

	/// <summary>Gets the value of the ID attribute of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; element that defines the rendering of the component. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of the default template for the component.</returns>
	public virtual string DefaultTemplateName => null;

	/// <summary>Gets or sets the ID attribute of a &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; element that controls the rendering of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of a <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> object. The default is the same value as <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.DefaultTemplateName" /> (which is null if not overridden). Hence, if your <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" />-derived component must have a <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />, you must either override <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.DefaultTemplateName" />, or <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.TemplateName" />, or ensure that your code always sets <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.TemplateName" />. </returns>
	public virtual string TemplateName
	{
		get
		{
			if (string.IsNullOrEmpty(m_TemplateName))
			{
				m_TemplateName = DefaultTemplateName;
			}
			return m_TemplateName;
		}
		set
		{
			Template = null;
			m_TemplateName = value;
		}
	}

	/// <summary>Gets or sets the template that controls rendering of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object. </summary>
	/// <returns>An <see cref="T:System.Web.UI.ITemplate" /> that controls the rendering of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object. The default is the <see cref="T:System.Web.UI.ITemplate" /> object that is named by <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.TemplateName" />.</returns>
	public virtual ITemplate Template
	{
		get
		{
			if (m_Template == null && !string.IsNullOrEmpty(TemplateName))
			{
				m_Template = SPControlTemplateManager.GetTemplateByName(TemplateName);
			}
			return m_Template;
		}
		set
		{
			m_Template = value;
		}
	}

	internal virtual SPMobileTemplateContainer Container
	{
		get
		{
			if (m_Container == null)
			{
				m_Container = new SPMobileTemplateContainer();
			}
			return m_Container;
		}
	}

	/// <summary>Gets the approximate weight of the control in characters. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the weight of the control measured in characters.</returns>
	public override int VisibleWeight
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (Weightless)
			{
				return 0;
			}
			return base.VisibleWeight;
		}
	}

	/// <summary>Gets or sets a value indicating whether the control is considered weightless (having zero characters) for purposes of pagination. </summary>
	/// <returns>true if the control is considered weightless; otherwise, false. The default is false.</returns>
	public virtual bool Weightless
	{
		get
		{
			return m_WeightLess;
		}
		set
		{
			m_WeightLess = value;
		}
	}

	/// <summary>Specifies the constant defined in the mobile web.config file that is assigned the default rendering limit (the maximum number of characters that can be rendered) for the mobile component. </summary>
	/// <returns>An <see cref="T:System.String" /> representing the lookup key for the maximum rendering length of text on the mobile site. </returns>
	protected virtual string TextLengthLimitKey => "mobile_basetextlengthlimit";

	/// <summary>Specifies the maximum number of characters that can be rendered, for a given text-rendering control, on the mobile site. </summary>
	/// <returns>An <see cref="T:System.Int32" /> representing the maximum length of generic text rendering controls on the mobile site.</returns>
	public virtual int TextLengthLimit => SPMobileUtility.GetMobileConfigValueAsInt(Web, TextLengthLimitKey);

	/// <summary>Gets a key that can be used to look up a mobile rendering limit value for the component.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents a lookup key that is used to find the mobile rendering limit of the component. </returns>
	protected virtual string SubControlNumberLimitKey => null;

	/// <summary>Gets the rendering limit for the component. </summary>
	/// <returns>An <see cref="T:System.Int32" /> that represents the rendering limit for the component. </returns>
	public virtual int SubControlNumberLimit => SPMobileUtility.GetMobileConfigValueAsInt(Web, SubControlNumberLimitKey);

	/// <summary>Gets or sets a value indicating whether the control is capable of adding an ellipsis at the end of its rendered data when the data exceeds the mobile rendering limit. </summary>
	/// <returns>true if the control is capable of adding an ellipsis; otherwise, false. The default is true.</returns>
	public virtual bool EllipsisEnabled
	{
		get
		{
			return m_EllipsisEnabled;
		}
		set
		{
			m_EllipsisEnabled = value;
		}
	}

	/// <summary>Gets a value indicating whether the rendering of the component is truncated when the size of the component's text or child components or controls exceeds the rendering limit of the mobile site. </summary>
	/// <returns>true if truncation occurs; otherwise, false. </returns>
	protected virtual bool NeedEllipsisRendering
	{
		get
		{
			if (EllipsisEnabled && IsEllipsisRenderingText)
			{
				return IsEllipsisRenderingPageType;
			}
			return false;
		}
	}

	/// <summary>Gets a value that specifies whether the text has exceeded the rendering limits for the mobile site. </summary>
	/// <returns>true if the limit has been exceeded; otherwise, false. </returns>
	protected virtual bool IsEllipsisRenderingText => false;

	/// <summary>Gets a value indicating whether the page type is capable of rendering an ellipsis when data is truncated because it exceeds the mobile rendering limit. </summary>
	/// <returns>true if the page type is capable of rendering an ellipsis; otherwise, false. The default is true for all page types except the Display form.</returns>
	protected virtual bool IsEllipsisRenderingPageType
	{
		get
		{
			string mobileConfigValue = SPMobileUtility.GetMobileConfigValue(Web, "mobile_enablelimitationondispform");
			if (string.IsNullOrEmpty(mobileConfigValue))
			{
				return false;
			}
			bool flag = mobileConfigValue.ToUpperInvariant() == "TRUE";
			return (PageType == PAGETYPE.PAGE_DISPLAYFORM && flag) || PageType != PAGETYPE.PAGE_DISPLAYFORM;
		}
	}

	/// <summary>Gets or sets a value that indicates whether <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> can be a link to another page or form.</summary>
	/// <returns>true if <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> can be a link to another page or form; otherwise, false. The default is false.</returns>
	public virtual bool Linkable
	{
		get
		{
			return m_Linkable;
		}
		set
		{
			m_Linkable = value;
		}
	}

	/// <summary>Represents the method that handles the <see cref="E:System.Web.UI.Control.Load" /> event of a <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" />. </summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
	}

	/// <summary>Gets a value that indicates whether the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object is a recurring event on an list of events. </summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object is a recurring event; otherwise, false. </returns>
	protected virtual bool IsRecurrenceItem()
	{
		if ((List != null || ListItem != null) && List.BaseTemplate == SPListTemplateType.Events)
		{
			object obj = ListItem["fRecurrence"];
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string value = Convert.ToString(obj, invariantCulture);
			bool result = false;
			if (bool.TryParse(value, out result))
			{
				return result;
			}
		}
		return false;
	}

	/// <summary>Gets a value indicating whether the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object is a folder. </summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object is a folder; otherwise, false. </returns>
	protected virtual bool IsFolderItem()
	{
		bool result = false;
		if (ListItem != null)
		{
			try
			{
				result = ListItem.Folder != null;
			}
			catch (NullReferenceException)
			{
			}
		}
		return result;
	}

	/// <summary>Gets a value indicating whether the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object is a file in a document library. </summary>
	/// <returns>true if the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object is a file in a library; otherwise, false. </returns>
	protected virtual bool IsFileItem()
	{
		if (ListItem != null)
		{
			return ListItem.File != null;
		}
		return false;
	}

	/// <summary>Gets a value indicating whether the current user has permission to create new items for the specified list. </summary>
	/// <returns>true if the user has permission to add new items; otherwise, false. </returns>
	/// <param name="list">The <see cref="T:Microsoft.SharePoint.SPList" /> object for which the user needs permission to add new items.</param>
	protected virtual bool AllowNew(SPList list)
	{
		return list?.DoesUserHavePermissionsForUI(SPBasePermissions.AddListItems) ?? false;
	}

	/// <summary>Gets a value indicating whether the current user has permission to edit the specified list item. </summary>
	/// <returns>true if the user has permission to edit the item; otherwise, false. </returns>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object that the user needs permission to edit.</param>
	protected virtual bool AllowEdit(SPListItem item)
	{
		if (item != null)
		{
			SPBasePermissions permissionMask = SPBasePermissions.EditListItems;
			return item.DoesUserHavePermissionsForUI(permissionMask);
		}
		return false;
	}

	/// <summary>Gets a value indicating whether the current user has permission to delete the specified list item. </summary>
	/// <returns>true if the user has permission to delete the item; otherwise, false. </returns>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object that the user needs permission to delete.</param>
	protected virtual bool AllowDelete(SPListItem item)
	{
		return item?.DoesUserHavePermissionsForUI(SPBasePermissions.DeleteListItems) ?? false;
	}

	/// <summary>Gets a value indicating whether the current user has permission to view the specified list item. </summary>
	/// <returns>true if the user has permission to view the item; otherwise, false. </returns>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPListItem" /> object that the user needs permission to view.</param>
	protected virtual bool AllowView(SPListItem item)
	{
		return item?.DoesUserHavePermissionsForUI(SPBasePermissions.ViewListItems) ?? false;
	}

	/// <summary>Gets a value indicating whether the current user has permission to approve items submitted to the specified list. </summary>
	/// <returns>true if the user has permission to approve items; otherwise, false. </returns>
	/// <param name="item">The <see cref="T:Microsoft.SharePoint.SPList" /> object for which the user needs approval permission.</param>
	protected virtual bool AllowApprove(SPList item)
	{
		if (item != null)
		{
			if (item.EnableModeration)
			{
				return item.DoesUserHavePermissionsForUI(SPBasePermissions.ApproveItems);
			}
			return false;
		}
		return false;
	}

	/// <summary>Creates the child controls, if any, of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (Template != null)
		{
			Controls.Clear();
			Template.InstantiateIn(Container);
			Controls.Add(Container);
		}
	}

	/// <summary>Gets the parent <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object of the specified <see cref="T:System.Web.UI.Control" /> object. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> object that is the parent, or a higher ancestor, of <paramref name="control" />.</returns>
	/// <param name="control">The <see cref="T:System.Web.UI.Control" /> whose parent is sought.</param>
	protected virtual SPMobileComponent GetParentMobileComponent(Control control)
	{
		Control parent = control.Parent;
		while (parent != null && !(parent is Form))
		{
			if (parent is SPMobileComponent result)
			{
				return result;
			}
			parent = parent.Parent;
		}
		return null;
	}

	/// <summary>Gets a possibly truncated version of the specified <see cref="T:System.String" /> that is no longer than <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileComponent.TextLengthLimit" /> (the mobile rendering limit) and that has an ellipsis appended to the end if any characters have been trimmed from it. </summary>
	/// <returns>A <see cref="T:System.String" /> that may be truncated and, if truncated, includes an appended ellipsis.</returns>
	/// <param name="source">The original, untruncated, <see cref="T:System.String" />.</param>
	protected virtual string GetEllipsisString(string source)
	{
		return SPMobileUtility.GetEllipsisString(source, TextLengthLimit);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileComponent" /> class. </summary>
	public SPMobileComponent()
	{
	}
}
