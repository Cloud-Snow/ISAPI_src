using System;
using System.Collections;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.WebControls;

/// <summary>FormComponent is a top-level control that supports all basic methods and properties for all form-rendering and field-rendering controls, such as ControlMode, templates, and logic for conditional rendering.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(true)]
[PersistChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FormComponent : TemplateBasedControl
{
	private FormControlHelper m_helper;

	private string m_contextualGroupCommand;

	private string m_tabCommand;

	private string m_groupCommand;

	private string m_command;

	private ListFormWebPart m_lfwp;

	private ClientFormManager m_clientFormManager;

	private bool m_requiredPostback = true;

	/// <summary>Gets or sets the rendering mode for the form (display, edit, or new)</summary>
	[DefaultValue(SPControlMode.Invalid)]
	public SPControlMode ControlMode
	{
		get
		{
			return Helper.ControlMode;
		}
		set
		{
			Helper.ControlMode = value;
		}
	}

	/// <summary>Gets or sets the context of the item.</summary>
	public SPContext ItemContext
	{
		get
		{
			return Helper.ItemContext;
		}
		set
		{
			Helper.ItemContext = value;
		}
	}

	protected virtual bool IsEditMode
	{
		get
		{
			if (ItemContext != null && ItemContext.FormContext != null)
			{
				return ControlMode != SPControlMode.Display;
			}
			return false;
		}
	}

	protected virtual bool EnableInputFieldLabels => ItemContext.FormContext.EnableInputFieldLabels;

	/// <summary>Gets or sets the ID of the list.</summary>
	public Guid ListId
	{
		get
		{
			return Helper.ListId;
		}
		set
		{
			Helper.ListId = value;
		}
	}

	/// <summary>Gets or sets the ID for the list item.</summary>
	public int ItemId
	{
		get
		{
			return Helper.ItemId;
		}
		set
		{
			Helper.ItemId = value;
		}
	}

	public string ItemIdAsString
	{
		get
		{
			return Helper.ItemIdAsString;
		}
		set
		{
			Helper.ItemIdAsString = value;
		}
	}

	/// <summary>Gets or sets the string value that represents the recurrence ID.</summary>
	public string RecurrenceID
	{
		get
		{
			return Helper.RecurrenceID;
		}
		set
		{
			Helper.RecurrenceID = value;
		}
	}

	private FormControlHelper Helper
	{
		get
		{
			if (m_helper == null)
			{
				m_helper = new FormControlHelper(this, Context);
			}
			return m_helper;
		}
	}

	/// <summary>Gets the value that represents the list of form components.</summary>
	public SPList List => ItemContext.List;

	/// <summary>Gets the value that represents the item.</summary>
	public SPItem Item => ItemContext.Item;

	/// <summary>Gets the value that represents the list item, based on the ListItemID property.</summary>
	public virtual SPListItem ListItem => ItemContext.ListItem;

	internal string ListIdForUrlKeyValue => ItemContext.ListIdForUrlKeyValue;

	/// <summary>Gets or sets the string value that represents the redirect URL.</summary>
	public string RedirectUrl
	{
		get
		{
			return ItemContext.FormContext.RedirectUrl;
		}
		set
		{
			ItemContext.FormContext.RedirectUrl = value;
		}
	}

	/// <summary>Gets the collection of fields.</summary>
	public SPFieldCollection Fields => ItemContext.Fields;

	internal ArrayList FieldControlCollection => ItemContext.FormContext.FieldControlCollection;

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonContextualGroupCommand
	{
		get
		{
			return m_contextualGroupCommand;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_contextualGroupCommand = value;
			ViewState["RibbonContextualGroupCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonTabCommand
	{
		get
		{
			return m_tabCommand;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_tabCommand = value;
			ViewState["RibbonTabCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public string RibbonGroupCommand
	{
		get
		{
			return m_groupCommand;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_groupCommand = value;
			ViewState["RibbonGroupCommand"] = value;
		}
	}

	[Category("Behavior")]
	[DefaultValue("")]
	public virtual string RibbonCommand
	{
		get
		{
			return m_command;
		}
		set
		{
			if (value == null)
			{
				value = string.Empty;
			}
			m_command = value;
			ViewState["RibbonCommand"] = value;
		}
	}

	internal bool ShouldDisableFormButton
	{
		get
		{
			if (WebPartManager.GetCurrentWebPartManager(Page) is SPWebPartManager sPWebPartManager && sPWebPartManager.DisplayMode != WebPartManager.BrowseDisplayMode && (ControlMode == SPControlMode.Edit || ControlMode == SPControlMode.New || ControlMode == SPControlMode.Display) && ItemContext.ItemId == 0)
			{
				return true;
			}
			return false;
		}
	}

	protected ListFormWebPart ListFormWP
	{
		get
		{
			if (m_lfwp == null && ItemContext != null && ItemContext.FormContext != null)
			{
				m_lfwp = ItemContext.FormContext.ListFormWP;
			}
			return m_lfwp;
		}
	}

	internal ClientFormManager ClientFormManager
	{
		get
		{
			if (m_clientFormManager == null && ItemContext != null && ItemContext.FormContext != null)
			{
				m_clientFormManager = ItemContext.FormContext.ClientFormManager;
			}
			return m_clientFormManager;
		}
	}

	protected bool IsClientRenderedForm
	{
		get
		{
			if (ItemContext != null && ItemContext.FormContext != null)
			{
				return ItemContext.FormContext.IsClientRenderedForm;
			}
			return false;
		}
	}

	public virtual bool ComponentRequiresPostback
	{
		get
		{
			return m_requiredPostback;
		}
		set
		{
			m_requiredPostback = value;
		}
	}

	/// <param name="e">Event args </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (ControlMode != SPControlMode.Display)
		{
			ScriptLink.Register(this, Page, "form.js", SPUtility.ContextCompatibilityLevel < 15);
		}
		if ((ControlMode == SPControlMode.Edit || ControlMode == SPControlMode.New) && ComponentRequiresPostback && ClientFormManager != null)
		{
			ClientFormManager.FormControlRequiringPostback = true;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FormComponent" /> class.</summary>
	public FormComponent()
	{
	}
}
