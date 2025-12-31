using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Enables a user to pick one or more areas graphically.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This control is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CategoryPicker : Control, INamingContainer
{
	private const int EncodeType_Script = 1;

	private const int EncodeType_None = 2;

	/// <summary>Specifies that the Web Part parses the URL to determine the preselected area. The default value is true.</summary>
	public bool ParseUrlForID = true;

	/// <summary>Specifies a value indicating whether the control should ignore the value of Page.IsPostBack property and assume Page.IsPostBack is false for the rest of the correct post. The property defaults to false.</summary>
	public bool OverrideIsPostBackValue;

	/// <summary>Specifies a value indicating whether no selection is allowed.</summary>
	public bool AllowEmpty;

	/// <summary>Specifies a value indicating whether the purpose of this area picker is for moving areas. If it is, it will prevent users from picking a child area as the parent of the correct area. The default value is false.</summary>
	public bool PurposeMoveCat;

	private string m_strLinkCSSClass;

	private string m_strAnchorID;

	private Guid[] m_GuidIDs;

	private Guid[] m_rgGuidSelectedCategories;

	private string[] m_rgstrSelectedCategoryPathes;

	private bool m_fMultiSelect;

	private bool m_fAutoPostBack;

	private bool m_fSupportClientSideCallback;

	private LocStringId m_lsidText;

	private LocStringId m_lsidAccessKey;

	private string m_strButtonID;

	private string m_strCallBackMethodName;

	private string m_strMode = "";

	/// <summary>Gets or sets which area template to use.</summary>
	/// <returns>The area template to use.</returns>
	public string LinkCSSClass
	{
		get
		{
			return m_strLinkCSSClass;
		}
		set
		{
			m_strLinkCSSClass = value;
		}
	}

	/// <summary>Gets or sets the identifier of the anchor area from which to anchor the listings.</summary>
	/// <returns>String. The identifier of the anchor from which to anchor the listings.</returns>
	public string AnchorID
	{
		get
		{
			return m_strAnchorID;
		}
		set
		{
			m_strAnchorID = value;
		}
	}

	public bool Enabled
	{
		get
		{
			if (ViewState["Enabled"] == null)
			{
				ViewState["Enabled"] = true;
				return true;
			}
			return (bool)ViewState["Enabled"];
		}
		set
		{
			ViewState["Enabled"] = value;
		}
	}

	/// <summary>Gets or sets a value indicating if a user is allowed to set the preselected area when the area picker first launches.</summary>
	/// <returns>The preselected area when the area picker first launches.</returns>
	public string InitialSelectedID
	{
		get
		{
			if (m_GuidIDs != null && m_GuidIDs.Length > 0)
			{
				return m_GuidIDs[0].ToString();
			}
			return string.Empty;
		}
		set
		{
			m_GuidIDs = new Guid[1];
			ref Guid reference = ref m_GuidIDs[0];
			reference = new Guid(value);
		}
	}

	internal Guid[] InitialSelectedIDs
	{
		get
		{
			if (!MultiSelect)
			{
				throw new Exception("Invalued call to Single value category\tpicker");
			}
			return m_GuidIDs;
		}
		set
		{
			if (!MultiSelect)
			{
				throw new Exception("Single\tvalue category picker can not have multi values");
			}
			m_GuidIDs = value;
		}
	}

	/// <summary>Gets the IDs of selected areas in the portal site to associate with a listing.</summary>
	/// <returns>System.Guid. The unique identifiers of selected areas in the portal site.</returns>
	public Guid[] SelectedCategories => m_rgGuidSelectedCategories;

	/// <summary>Gets the selected paths of the areas in the portal site to associate with a listing.</summary>
	/// <returns>The paths of the areas in the portal site.</returns>
	public string[] SelectedCategoryPathes => m_rgstrSelectedCategoryPathes;

	/// <summary>Gets or sets a value indicating whether a user can associate a listing with more than one area.</summary>
	/// <returns>true if a user can associate a listing with more than one area; false indicates that a user can associate a listing with only one area. </returns>
	public bool MultiSelect
	{
		get
		{
			return m_fMultiSelect;
		}
		set
		{
			m_fMultiSelect = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether the control posts information back to the server each time a user closes the CategoryPicker control.</summary>
	/// <returns>Boolean true if the control posts information back to the server each time a user closes the CategoryPicker control; otherwise, false.</returns>
	public bool AutoPostBack
	{
		get
		{
			return m_fAutoPostBack;
		}
		set
		{
			m_fAutoPostBack = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether client-side callback is supported.</summary>
	/// <returns>Boolean true if client-side callback is supported; otherwise, false.</returns>
	public bool SupportClientSideCallback
	{
		get
		{
			return m_fSupportClientSideCallback;
		}
		set
		{
			m_fSupportClientSideCallback = value;
		}
	}

	/// <summary>Gets or sets the location identifier of the picker link text.</summary>
	/// <returns>Microsoft.SharePoint.Portal.WebControls.LocStringId. The location identifier of the picker link text.</returns>
	public LocStringId TextLocId
	{
		get
		{
			return m_lsidText;
		}
		set
		{
			m_lsidText = value;
		}
	}

	/// <summary>Gets or sets the identifier of the access key.</summary>
	/// <returns>Microsoft.SharePoint.Portal.WebControls.LocStringId. The identifier of the access key.</returns>
	public LocStringId AccessKeyLocId
	{
		get
		{
			return m_lsidAccessKey;
		}
		set
		{
			m_lsidAccessKey = value;
		}
	}

	/// <summary>Gets or sets the identifier of the button.</summary>
	/// <returns>String. Identifier of the button.</returns>
	public string ButtonID
	{
		get
		{
			return m_strButtonID;
		}
		set
		{
			m_strButtonID = HttpEncodingUtility.HtmlAttributeEncode(SPStringUtility.RemoveNonAlphaNumericChars(value));
		}
	}

	/// <summary>Gets or sets the name of the method to call for client scripts if the user makes changes.</summary>
	/// <returns>String. The name of the method.</returns>
	public string CallBackMethodName
	{
		get
		{
			return m_strCallBackMethodName;
		}
		set
		{
			m_strCallBackMethodName = value;
		}
	}

	/// <summary>Gets or sets whether to display listings in the portal site according to keyword or areas.</summary>
	/// <returns>Display listings in the portal site according to keyword or areas.</returns>
	public string Mode
	{
		get
		{
			return m_strMode;
		}
		set
		{
			m_strMode = value;
		}
	}

	/// <summary>Initializes a new instance of the CategoryPicker class.</summary>
	public CategoryPicker()
	{
	}

	protected override void Render(HtmlTextWriter HtwWriter)
	{
		SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.WebpartDeprecated_Warning_Text), HtwWriter);
	}
}
