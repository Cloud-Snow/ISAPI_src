using System;
using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.Office.Server.Search;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Implements the search box Web Part on the Microsoft Office SharePoint Portal Server 2003 search page.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:SearchBox")]
public class SearchBox : CacheableWebPart, IDesignTimeHtmlProvider
{
	private static readonly string m_strGoBCCSScriptName = "OGBCLS";

	private static readonly string m_strSearchAdvancedScriptName = "OSA";

	private static readonly string m_strTransImage = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "trans.gif");

	private static readonly string m_strTransImageEncoded = Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeTrustedAttributeValueUrl(m_strTransImage);

	private HtmlInputHidden m_searchWithInContextHidden;

	private string m_strAdditionalScopeHiddenName;

	private string m_strAdditionalScopeHiddenValue;

	private string m_strAdditionalScopeName;

	private bool HasAdditionalScope;

	private string m_strHiddenContextSensitiveScopeRealName;

	private string m_strContextSensitiveScopeRealName;

	private bool IsIE5Plus;

	private bool IsIE;

	private bool IsNS7Plus;

	private bool m_bShowAdvancedControl;

	private bool HasSearchRight;

	private TextBox m_searchKeyWordTextBox;

	private DropDownList m_ddlScopes;

	private Microsoft.SharePoint.Portal.WebControls.SearchCommon.SearchScopeDescriptor[] m_rgScopeDescriptors;

	internal string m_strUniqueNamePrefix;

	internal Microsoft.SharePoint.Portal.WebControls.QueryUIError m_error;

	private string m_strKSFromPostOrGetOverride;

	private string m_strScopeFromGetOverride;

	private bool _EnableCache;

	private string _SearchResultPageURL = "";

	private bool _CompactMode;

	private bool _SupportThemes;

	private int _ContextSensitiveScopeType;

	private string _PromptText = "";

	private string _SearchBoxTableClass = "ms-sbtable ms-searchform";

	private bool NothingShouldBeRendered
	{
		get
		{
			if (HasSearchRight && base.UnderPortalSite)
			{
				if (CompactMode)
				{
					return ContextSensitiveScopeType != 0;
				}
				return false;
			}
			return true;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets a flag that indicates whether this Web Part is cached.</summary>
	/// <returns>true if this Web Part is cached; otherwise, false.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public bool EnableCache
	{
		get
		{
			return _EnableCache;
		}
		set
		{
			_EnableCache = value;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets the URL for the page where results are displayed.</summary>
	/// <returns>A string that contains the URL for the page where results are displayed. The default is the search page on the current site.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string SearchResultPageURL
	{
		get
		{
			return _SearchResultPageURL;
		}
		set
		{
			if ("SEARCH_HOME" == value)
			{
				CURLBuilder cURLBuilder = new CURLBuilder(ResourceFileContext.SiteURL, EPage.Search);
				cURLBuilder.RemoveParam(EURLParam.CatID);
				_SearchResultPageURL = cURLBuilder.URL;
			}
			else
			{
				_SearchResultPageURL = value;
			}
			if (!SPUrlUtility.IsProtocolAllowed(_SearchResultPageURL))
			{
				_SearchResultPageURL = "";
				throw new ArgumentException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Exception_SearchBox_cs0));
			}
		}
	}

	private string SiteName
	{
		get
		{
			if (ViewState["_SiteName"] == null)
			{
				return string.Empty;
			}
			return ViewState["_SiteName"].ToString();
		}
		set
		{
			ViewState["_SiteName"] = value;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. </summary>
	protected override string CacheKey
	{
		get
		{
			if (IsIE5Plus)
			{
				return "__SPS_Page_Output_Cache_ForIE5Up__";
			}
			if (IsIE)
			{
				return "__SPS_Page_Output_Cache_ForIE4__";
			}
			if (IsNS7Plus)
			{
				return "__SPS_Page_Output_Cache_ForNS7Up__";
			}
			return "__SPS_Page_Output_Cache_ForNS__";
		}
	}

	/// <summary>Reserved for internal use only.</summary>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string SearchScopes
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	/// <summary>Reserved for internal use only.</summary>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string DefaultScopes
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets a flag that determines the display mode for this Web Part.</summary>
	/// <returns>true indicates that the Web Part is displayed in compact mode; otherwise, false. The default value for this property is false.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public bool CompactMode
	{
		get
		{
			return _CompactMode;
		}
		set
		{
			_CompactMode = value;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead.  </summary>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public bool SupportThemes
	{
		get
		{
			return _SupportThemes;
		}
		set
		{
			_SupportThemes = value;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets additional restrictions on the scope for the query run by this Web Part.</summary>
	/// <returns>A 32-bit signed integer search scope for this Web Part. The default value is zero.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public int ContextSensitiveScopeType
	{
		get
		{
			return _ContextSensitiveScopeType;
		}
		set
		{
			_ContextSensitiveScopeType = value;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets a flag that indicates whether context-sensitive scopes are enabled for this Web Part.</summary>
	/// <returns>true indicates that additional, context-sensitive scope restrictions are enabled for this Web Part; otherwise, false.</returns>
	protected bool SupportContextSensitiveScope => false;

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets the default text displayed in the search box.</summary>
	/// <returns>A string that contains the default text displayed in the search box.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string PromptText
	{
		get
		{
			return _PromptText;
		}
		set
		{
			_PromptText = value;
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets the unique identifier for the localized version of the prompt text.</summary>
	/// <returns>Microsoft.SharePoint.Portal.WebControls.LocStringId contains the unique identifier of the localized version of the prompt text.</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public LocStringId PromptTextLocId
	{
		get
		{
			return LocStringId.ResultMgmt_HideAdvControls_Label;
		}
		set
		{
			PromptText = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(value);
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Gets or sets the background color for this Web Part.</summary>
	/// <returns>A string that contains the background color for this Web Part. The default value is "ms-sbtable".</returns>
	[Browsable(false)]
	[WebPartStorage(Storage.Shared)]
	public string SearchBoxTableClass
	{
		get
		{
			return _SearchBoxTableClass;
		}
		set
		{
			_SearchBoxTableClass = value;
		}
	}

	private string PrefixPartSpecificID(string str)
	{
		return m_strUniqueNamePrefix + str;
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Initializes a new instance of the SearchBox class.</summary>
	public SearchBox()
	{
		base.UseDefaultStyles = false;
		m_error = new Microsoft.SharePoint.Portal.WebControls.QueryUIError();
		HasSearchRight = true;
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Determines whether this Web Part is invoked in context-sensitive mode.</summary>
	protected void DetermineTemplateMode()
	{
		PageInfo pageInfo = PageInfo.GetPageInfo();
		pageInfo.GetEffectiveCategoryId(Guid.Empty);
		TemplateMode = false;
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Overrides the Microsoft.SharePoint.WebPartPages.WebPart.OnInit method. The OnInit method raises the System.Web.UI.Control.Init event that occurs as this Web Part is instantiated.</summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data.</param>
	protected override void OnInit(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		if (NothingShouldBeRendered)
		{
			return;
		}
		try
		{
			DetermineTemplateMode();
			if (TemplateMode)
			{
				return;
			}
			IsIE5Plus = Microsoft.SharePoint.Portal.WebControls.SearchCommon.IsIE5Plus(Page.Request.Browser);
			IsIE = Microsoft.SharePoint.Portal.WebControls.SearchCommon.IsBrowserIE(Page.Request.Browser);
			IsNS7Plus = Microsoft.SharePoint.Portal.WebControls.SearchCommon.IsBrowserNS7Plus(Page.Request.Browser);
			m_bShowAdvancedControl = Microsoft.SharePoint.Portal.WebControls.SearchCommon.ShouldShowAdvancedSearchControl(Page);
			m_strUniqueNamePrefix = "S" + Microsoft.SharePoint.Portal.WebControls.SearchCommon.HashString(UniqueID) + "_";
			m_strHiddenContextSensitiveScopeRealName = PrefixPartSpecificID("SPSCSSRNHC");
			m_strAdditionalScopeHiddenName = PrefixPartSpecificID("SPSSBASHC");
			string text = Page.Request.Form["MSSPSKeywordScopeFrom"];
			if (text != null && text != "None")
			{
				char[] array = new char[1];
				char[] array2 = new char[1];
				char[] array3 = new char[1];
				array[0] = '=';
				array2[0] = ',';
				array3[0] = ';';
				string[] array4 = text.Split(array3);
				for (int i = 0; i < array4.Length; i++)
				{
					string text2 = array4[i].Trim();
					if (!(string.Empty != text2))
					{
						continue;
					}
					string[] array5 = text2.Split(array);
					if (array5.Length > 1)
					{
						switch (array5[0])
						{
						case "SiteName":
							SiteName = Microsoft.SharePoint.Portal.WebControls.SearchCommon.DecodeForHtmlStringArray(array5[1]);
							break;
						case "SearchScopes":
							SearchScopes = Microsoft.SharePoint.Portal.WebControls.SearchCommon.DecodeForHtmlStringArray(array5[1]);
							break;
						case "DefaultScopes":
							DefaultScopes = Microsoft.SharePoint.Portal.WebControls.SearchCommon.DecodeForHtmlStringArray(array5[1]);
							break;
						case "SBoxId":
							m_strKSFromPostOrGetOverride = Page.Request.Form[array5[1]];
							break;
						}
					}
				}
				m_strAdditionalScopeHiddenValue = Page.Request.Form[m_strAdditionalScopeHiddenName];
			}
			else if (Page.Request.HttpMethod.ToUpper(CultureInfo.InvariantCulture) == "GET")
			{
				if (Page.Request.QueryString["sn"] != null)
				{
					SiteName = Page.Request.QueryString["sn"];
				}
				if (Page.Request.QueryString["k"] != null)
				{
					m_strKSFromPostOrGetOverride = Page.Request.QueryString["k"];
				}
				if (Page.Request.QueryString["s"] != null)
				{
					m_strScopeFromGetOverride = Page.Request.QueryString["s"];
					if (m_strScopeFromGetOverride == null)
					{
						m_strScopeFromGetOverride = string.Empty;
					}
				}
				if (Page.Request.QueryString["ct"] != null)
				{
					m_strAdditionalScopeHiddenValue = Page.Request.Url.Query;
				}
			}
			HasAdditionalScope = false;
			if ("" == SearchResultPageURL && m_strAdditionalScopeHiddenValue != null && string.Empty != m_strAdditionalScopeHiddenValue)
			{
				Hashtable hashtable = Microsoft.SharePoint.Portal.WebControls.SearchCommon.SplitDecodeUrlParamString(m_strAdditionalScopeHiddenValue);
				if (hashtable.Contains("ct"))
				{
					HasAdditionalScope = false;
					m_strAdditionalScopeName = string.Empty;
				}
			}
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead.  </summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data.</param>
	protected override void OnLoad(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		base.OnLoad(sender, e);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. Creates child server controls that are rendered in this Web Part.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		StopProcessingRequestIfNotNeeded();
		if (NothingShouldBeRendered)
		{
			return;
		}
		try
		{
			bool isUICultureRTL = SiteInfo.IsUICultureRTL;
			if (TemplateMode)
			{
				return;
			}
			m_rgScopeDescriptors = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetScopeCatalogs(SiteName, SearchScopes, DefaultScopes, bNeedQPCatalogScopes: false, null, HttpContext.Current.Cache);
			Table table = new Table();
			Controls.Add(table);
			table.Attributes.Add("width", "100%");
			table.Attributes.Add("cellspacing", "0");
			table.Attributes.Add("cellpadding", "0");
			TableRow tableRow = new TableRow();
			tableRow.Attributes.Add("class", "ms-sbrow");
			if (CompactMode)
			{
				tableRow.VerticalAlign = VerticalAlign.Bottom;
			}
			table.Rows.Add(tableRow);
			ListItem listItem = null;
			if (HasAdditionalScope)
			{
				listItem = new ListItem(m_strAdditionalScopeName, " SPECIALSCOPE_ ");
			}
			HyperLinkLoc hyperLinkLoc;
			TableCell tableCell;
			if (!CompactMode)
			{
				tableCell = new TableCell();
				tableCell.Attributes.Add("class", SearchBoxTableClass + " ms-sbcellwhite100");
				tableRow.Cells.Add(tableCell);
				tableCell = new TableCell();
				if (SupportThemes)
				{
					if (StringSupport.StringCompareInvariantCulture(HttpContext.Current.Request.Browser.Type, "Netscape6", ignoreCase: true) == 0)
					{
						tableCell.Attributes.Add("class", SearchBoxTableClass);
						tableCell.Controls.Add(new LiteralControl("<img src=\"" + m_strTransImageEncoded + "\" height=1 width=1>"));
					}
					else
					{
						tableCell.Controls.Add(new LiteralControl("\r\n<table border=0 cellspacing=0 cellpadding=0 height=\"100%\" width=10>\r\n<tr height=1><td class=\"" + HttpEncodingUtility.HtmlAttributeEncode(SearchBoxTableClass) + "\" colspan=3 width=10><img src=\"" + m_strTransImageEncoded + "\" height=1 width=10></td></tr>\r\n<tr height=2><td width=2></td><td colspan=2 width=8 class=\"" + HttpEncodingUtility.HtmlAttributeEncode(SearchBoxTableClass) + "\"><img src=\"" + m_strTransImageEncoded + "\" height=2 width=8></td></tr>\r\n<tr height=\"100%\"><td width=2></td><td width=1></td><td width=7 class=\"" + HttpEncodingUtility.HtmlAttributeEncode(SearchBoxTableClass) + "\"><img src=\"" + m_strTransImageEncoded + "\" height=\"100%\" width=7></td></tr>\r\n</table>\r\n"));
					}
				}
				else
				{
					tableCell.Attributes.Add("class", isUICultureRTL ? "ms-sbtopcornerRTL" : "ms-sbtopcorner");
					tableRow.Cells.Add(tableCell);
					Image image = new Image();
					image.ImageUrl = m_strTransImage;
					image.Width = 12;
					image.Attributes.Add("alt", "");
					tableCell.Controls.Add(image);
				}
				tableRow.Cells.Add(tableCell);
				string locResourceString = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(m_bShowAdvancedControl ? LocStringId.ResultMgmt_HideAdvControls_Label : LocStringId.ResultMgmt_ShowAdvControls_Label);
				tableCell = new TableCell();
				tableCell.Attributes.Add("class", SearchBoxTableClass);
				tableCell.Attributes.Add("nowrap", "");
				hyperLinkLoc = new HyperLinkLoc();
				hyperLinkLoc.AllowScriptInUrl = true;
				hyperLinkLoc.NavigateUrl = "javascript:" + PrefixPartSpecificID(m_strSearchAdvancedScriptName) + "()";
				hyperLinkLoc.AccessKey = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(LocStringId.ResultMgmt_ToggleAdvControls_AccessKey);
				hyperLinkLoc.ToolTip = locResourceString;
				ImageLoc imageLoc = new ImageLoc();
				imageLoc.ToolTip = locResourceString;
				imageLoc.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "SPSSearch2.gif");
				imageLoc.Style.Add("cursor", "hand");
				imageLoc.Style.Add("align", "bottom");
				imageLoc.Attributes.Add("alt", locResourceString);
				hyperLinkLoc.Controls.Add(imageLoc);
				tableCell.Controls.Add(hyperLinkLoc);
				tableRow.Cells.Add(tableCell);
				if (!m_bShowAdvancedControl)
				{
					tableCell = new TableCell();
					tableCell.Attributes.Add("class", SearchBoxTableClass);
					tableCell.Attributes.Add("style", "padding-left:\t4px");
					tableRow.Cells.Add(tableCell);
					m_ddlScopes = new DropDownList();
					m_ddlScopes.AutoPostBack = false;
					m_ddlScopes.ID = "SBScopesDDL";
					if (!_SupportThemes)
					{
						m_ddlScopes.Attributes.Add("class", "ms-sbdropdown ms-descriptiontext");
					}
					else
					{
						m_ddlScopes.Attributes.Add("class", "ms-sbdropdown");
					}
					string locResourceString2 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchScopeDropDownToolTip_Text);
					m_ddlScopes.ToolTip = locResourceString2;
					m_ddlScopes.Attributes.Add("Title", locResourceString2);
					m_ddlScopes.EnableViewState = false;
					if (m_rgScopeDescriptors != null)
					{
						for (int i = 0; i < m_rgScopeDescriptors.Length; i++)
						{
							ListItem item = new ListItem(m_rgScopeDescriptors[i].strScopeName, m_rgScopeDescriptors[i].strScopeID);
							m_ddlScopes.Items.Add(item);
						}
					}
					if (listItem != null)
					{
						m_ddlScopes.Items.Add(listItem);
					}
					tableCell.Controls.Add(m_ddlScopes);
				}
			}
			tableCell = new TableCell();
			tableCell.Attributes.Add("style", "padding-left:\t4px");
			if (SupportThemes)
			{
				tableCell.Attributes.Add("class", SearchBoxTableClass);
			}
			else
			{
				tableCell.Attributes.Add("class", SearchBoxTableClass + " ms-descriptiontext");
			}
			tableRow.Cells.Add(tableCell);
			if (CompactMode && PromptText != null && PromptText.Length > 0)
			{
				tableCell.Wrap = false;
				LabelLoc labelLoc = new LabelLoc();
				labelLoc.Text = SPHttpUtility.NoEncode(PromptText);
				tableCell.Controls.Add(labelLoc);
				labelLoc.EnableViewState = false;
				labelLoc.BorderWidth = 0;
			}
			m_searchKeyWordTextBox = new TextBox();
			if (!SupportThemes)
			{
				m_searchKeyWordTextBox.Attributes.Add("class", "ms-sbkeyword ms-descriptiontext");
			}
			m_searchKeyWordTextBox.Style.Add("width", m_bShowAdvancedControl ? "302px" : "170px");
			m_searchKeyWordTextBox.AccessKey = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchButton_AccessKey);
			m_searchKeyWordTextBox.MaxLength = 300;
			tableCell.Controls.Add(m_searchKeyWordTextBox);
			m_searchKeyWordTextBox.ID = PrefixPartSpecificID("InputKeywords");
			string locResourceString3 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_KeywordTextBoxToolTip_Text);
			m_searchKeyWordTextBox.Attributes.Add("alt", locResourceString3);
			m_searchKeyWordTextBox.ToolTip = locResourceString3;
			m_searchKeyWordTextBox.EnableViewState = false;
			m_searchKeyWordTextBox.Attributes.Add("onkeypress", "javascript:OSBKDCS(event, '" + m_strUniqueNamePrefix + "');");
			if (!DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
			{
				if (!string.IsNullOrEmpty(m_strKSFromPostOrGetOverride))
				{
					m_searchKeyWordTextBox.Text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.TrimAndChopStringBySize(m_strKSFromPostOrGetOverride, 300);
				}
				else if ("POST" == Page.Request.HttpMethod.ToUpper(CultureInfo.InvariantCulture) && Page.Request.Form[m_searchKeyWordTextBox.UniqueID] != null)
				{
					m_searchKeyWordTextBox.Text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.TrimAndChopStringBySize(Page.Request.Form[m_searchKeyWordTextBox.UniqueID], 300);
				}
			}
			tableCell = new TableCell();
			tableCell.Attributes.Add("nowrap", "");
			tableCell.Attributes.Add("class", SearchBoxTableClass + " ms-sbgo");
			tableRow.Cells.Add(tableCell);
			string locResourceString4 = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchButtonToolTip_Text);
			hyperLinkLoc = new HyperLinkLoc();
			hyperLinkLoc.AccessKey = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchButton_AccessKey);
			hyperLinkLoc.AllowScriptInUrl = true;
			hyperLinkLoc.NavigateUrl = "javascript:" + PrefixPartSpecificID(m_strGoBCCSScriptName) + "(true)";
			hyperLinkLoc.ToolTip = locResourceString4;
			ImageLoc imageLoc2 = new ImageLoc();
			imageLoc2.ImageUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo01RTL.gif" : "icongo01.gif");
			imageLoc2.Attributes.Add("alt", locResourceString4);
			imageLoc2.ToolTip = locResourceString4;
			imageLoc2.ID = PrefixPartSpecificID("go");
			imageLoc2.Attributes.Add("border", "0");
			imageLoc2.Style.Add("cursor", "hand");
			imageLoc2.Attributes.Add("ONMOUSEOVER", "changeImages(this, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo02RTL.gif" : "icongo02.gif")) + "'); return true;");
			imageLoc2.Attributes.Add("ONMOUSEOUT", "changeImages(this,\t'" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo01RTL.gif" : "icongo01.gif")) + "'); return\ttrue;");
			imageLoc2.Attributes.Add("ONMOUSEDOWN", "changeImages(this, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo03RTL.gif" : "icongo03.gif")) + "'); return true;");
			imageLoc2.Attributes.Add("ONMOUSEUP", "changeImages(this, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo02RTL.gif" : "icongo02.gif")) + "');\treturn true;");
			hyperLinkLoc.Controls.Add(imageLoc2);
			tableCell.Controls.Add(hyperLinkLoc);
			if (!IsIE && !DesignTimeHtmlProviderHelper.IsRenderingDesignTime)
			{
				TextBox textBox = new TextBox();
				textBox.Style.Add("visibility", "hidden");
				textBox.Style.Add("width", "0");
				tableCell.Controls.Add(textBox);
			}
			if (CompactMode)
			{
				tableCell = new TableCell();
				tableCell.Attributes.Add("class", SearchBoxTableClass + " ms-sbcellwhite100");
				tableRow.Cells.Add(tableCell);
			}
			tableRow = new TableRow();
			table.Rows.Add(tableRow);
			if (!CompactMode)
			{
				tableCell = new TableCell();
				tableCell.Attributes.Add("class", SearchBoxTableClass + " ms-sbcellwhite");
				tableRow.Cells.Add(tableCell);
				tableCell = new TableCell();
				tableRow.Cells.Add(tableCell);
				if (SupportThemes)
				{
					string text;
					string text2;
					if (StringSupport.StringCompareInvariantCulture(HttpContext.Current.Request.Browser.Type, "Netscape6", ignoreCase: true) == 0)
					{
						text = "<td width=1><img src=\"" + m_strTransImageEncoded + "\" height=1 width=1></td>";
						text2 = "8";
					}
					else
					{
						text = "<td width=3><img src=\"" + m_strTransImageEncoded + "\" height=1 width=3></td>";
						text2 = "10";
					}
					tableCell.Controls.Add(new LiteralControl("\r\n<table border=0 width=" + text2 + " height=6 cellspacing=0 cellpadding=0>\r\n<tr height=3>" + text + "<td class=\"" + HttpEncodingUtility.HtmlAttributeEncode(SearchBoxTableClass) + "\" width=7 colspan=3><img src=\"" + m_strTransImageEncoded + "\" height=3 width=7></td></tr>\r\n<tr height=2><td></td><td width=1><img src=\"" + m_strTransImageEncoded + "\" height=1 width=1></td><td class=\"" + HttpEncodingUtility.HtmlAttributeEncode(SearchBoxTableClass) + "\" width=6 colspan=2><img src=\"" + m_strTransImageEncoded + "\" height=2 width=6></td></tr>\r\n<tr height=1><td></td><td width=1></td><td width=2><img src=\"" + m_strTransImageEncoded + "\" height=1 width=2></td><td class=\"" + HttpEncodingUtility.HtmlAttributeEncode(SearchBoxTableClass) + "\" width=4><img src=\"" + m_strTransImageEncoded + "\" height=1 width=4></td></tr>\r\n</table>\r\n"));
				}
				else
				{
					tableCell.Attributes.Add("class", isUICultureRTL ? "ms-sblbcornerRTL" : "ms-sblbcorner");
					Image image2 = new Image();
					image2.ImageUrl = m_strTransImage;
					image2.Attributes.Add("alt", "");
					tableCell.Controls.Add(image2);
				}
			}
			tableCell = new TableCell();
			Image image3 = new Image();
			image3.ImageUrl = m_strTransImage;
			image3.Attributes.Add("alt", "");
			tableCell.Controls.Add(image3);
			tableCell.Attributes.Add("class", SearchBoxTableClass);
			tableCell.ColumnSpan = (m_bShowAdvancedControl ? 3 : (CompactMode ? 2 : 4));
			tableRow.Cells.Add(tableCell);
			if (CompactMode)
			{
				tableCell = new TableCell();
				tableCell.Attributes.Add("class", SearchBoxTableClass + " ms-sbcellwhite");
				tableRow.Cells.Add(tableCell);
			}
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. </summary>
	/// <param name="sender">The sender of the event.</param>
	/// <param name="e">A System.EventArgs object that contains the event data.</param>
	protected override void OnPreRender(object sender, EventArgs e)
	{
		StopProcessingRequestIfNotNeeded();
		if (NothingShouldBeRendered || TemplateMode)
		{
			return;
		}
		try
		{
			if (!Page.ClientScript.IsClientScriptBlockRegistered("SPS_SEARCH_CLIENT_SCRIPTS"))
			{
				try
				{
					ScriptLink.Register(Page, "search.js", localizable: false);
				}
				catch
				{
				}
			}
			bool isUICultureRTL = SiteInfo.IsUICultureRTL;
			if (m_ddlScopes != null && !Microsoft.SharePoint.Portal.WebControls.SearchCommon.ViewStateBindForDropDownList(m_ddlScopes, Page))
			{
				int i = m_ddlScopes.Items.Count;
				string text = m_strScopeFromGetOverride;
				if (!string.IsNullOrEmpty(text))
				{
					for (i = 0; i < m_ddlScopes.Items.Count; i++)
					{
						if (text == m_ddlScopes.Items[i].Text)
						{
							m_ddlScopes.SelectedIndex = i;
							break;
						}
					}
				}
				if (i >= m_ddlScopes.Items.Count)
				{
					for (int j = 0; j < m_rgScopeDescriptors.Length; j++)
					{
						if (m_rgScopeDescriptors[j].bIsDefault)
						{
							text = m_rgScopeDescriptors[j].strScopeName;
							break;
						}
					}
					if (text == null || string.Empty == text)
					{
						text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(LocStringId.SearchScopes_AllContentName_Text);
					}
					for (int j = 0; j < m_ddlScopes.Items.Count; j++)
					{
						if (text == m_ddlScopes.Items[j].Text)
						{
							m_ddlScopes.SelectedIndex = j;
							break;
						}
					}
				}
			}
			Page.ClientScript.RegisterHiddenField("SPSHASOO", m_bShowAdvancedControl ? "On" : "Off");
			if (HasAdditionalScope)
			{
				Page.ClientScript.RegisterHiddenField(m_strAdditionalScopeHiddenName, m_strAdditionalScopeHiddenValue);
			}
			Page.ClientScript.RegisterHiddenField("MSSPSKeywordScopeFrom", "None");
			Page.ClientScript.RegisterHiddenField("SPSSBWFEHC", "None");
			string key = PrefixPartSpecificID("sbScripts");
			if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
			{
				StringBuilder stringBuilder = new StringBuilder(1024);
				stringBuilder.Append("<script language=\"JavaScript\" defer>");
				stringBuilder.Append("\r\nfunction ");
				stringBuilder.Append("OSBKDCS");
				stringBuilder.Append("(event1, lid) {\r\n\tif('' == event1 && '' == lid){\r\n\t\t");
				stringBuilder.Append(PrefixPartSpecificID(m_strGoBCCSScriptName));
				stringBuilder.Append("(true);\r\n\t}\r\n\telse\r\n\t{\r\n\t\t");
				stringBuilder.Append(IsIE5Plus ? "var kCode = String.fromCharCode(event1.keyCode);\r\n\t\tif(kCode == \"\\n\" || kCode == \"\\r\")" : "if((event1.which == 10) || (event1.which == 13))");
				stringBuilder.Append("{\r\n\t\t\t");
				stringBuilder.Append((SearchResultPageURL == null || string.Empty == SearchResultPageURL) ? string.Empty : "event1.returnValue = false;\r\n\t\t\t");
				stringBuilder.Append("\r\n\t\t\tif(lid == ''){\r\n\t\t\t");
				stringBuilder.Append(PrefixPartSpecificID(m_strGoBCCSScriptName));
				stringBuilder.Append("(false);\r\n\t\t\t}else{\r\n\t\t\t\tvar f = new Function('javascript:' + _ppsi(lid, '");
				stringBuilder.Append(m_strGoBCCSScriptName);
				stringBuilder.Append("') + '(");
				stringBuilder.Append(IsIE ? "false" : "true");
				stringBuilder.Append(");');\r\n\t\t\t\tf();\r\n\t\t\t}\r\n\t\t}\r\n\t}\r\n}\r\n");
				stringBuilder.Append("\r\nfunction ");
				stringBuilder.Append(PrefixPartSpecificID(m_strGoBCCSScriptName));
				stringBuilder.Append("(bsubmit)\r\n{\r\n\tvar\tf =\tdocument.forms[0];\r\n");
				if (!m_bShowAdvancedControl)
				{
					stringBuilder.Append("\r\n\tif(f.elements['");
					stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
					stringBuilder.Append("'].value == '')\r\n\t{\r\n\t\talert('");
					stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.GetLocResourceString(Microsoft.Office.Server.Search.LocStringId.SearchBox_SearchBoxAlertUserInput_Label)));
					stringBuilder.Append("');\r\n\t\tif(null\t!= event){\r\n\t\t\tevent.returnValue =\tfalse;\r\n\t\t\treturn false;\r\n\t\t}\r\n\t\telse return;\r\n\t}\r\n");
				}
				if (SearchResultPageURL == null || string.Empty == SearchResultPageURL)
				{
					if (HasAdditionalScope && !m_bShowAdvancedControl && m_ddlScopes != null && m_ddlScopes.Items.Count > 0)
					{
						stringBuilder.Append("\tif(f.elements['");
						stringBuilder.Append(m_ddlScopes.UniqueID);
						stringBuilder.Append("'].value == '");
						stringBuilder.Append(" SPECIALSCOPE_ ");
						stringBuilder.Append("'){\r\n\t\tvar opos = '");
						stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Page.Request.Url.GetLeftPart(UriPartial.Path) + m_strAdditionalScopeHiddenValue));
						stringBuilder.Append("';\r\n\t\tvar iS = opos.indexOf('");
						stringBuilder.Append("k");
						stringBuilder.Append("=');\r\n\t\tvar iE = opos.indexOf('&', iE);\r\n\t\twindow.top.window.location = opos.substr(0, iS+");
						stringBuilder.Append(("k".Length + 1).ToString());
						stringBuilder.Append(") + canonicalizedUtf8FromUnicode(f.elements['");
						stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
						stringBuilder.Append("'].value) + opos.substr(iE);\r\n\t\tif(null\t!= event) event.returnValue = false;\r\n\t\treturn;\r\n\t}");
					}
					if (Page.Request.Url.ToString().IndexOf("?") > 0)
					{
						stringBuilder.Append("\tf.action='");
						stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(Page.Request.Url.GetLeftPart(UriPartial.Path)));
						stringBuilder.Append("';\r\n");
					}
					stringBuilder.Append("\tf.elements['");
					stringBuilder.Append("SPSSBWFEHC");
					stringBuilder.Append("'].value=\"Go\";\r\n\tvar\th=\"\";\r\n");
					if (SiteName != null && string.Empty != SiteName)
					{
						stringBuilder.Append("\th+=\"");
						stringBuilder.Append("SiteName");
						stringBuilder.Append('=');
						stringBuilder.Append(SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForHtmlStringArray(SiteName)));
						stringBuilder.Append(';');
						stringBuilder.Append("\";\n");
					}
					if (SearchScopes != null && string.Empty != SearchScopes)
					{
						stringBuilder.Append("\th+=\"");
						stringBuilder.Append("SearchScopes");
						stringBuilder.Append('=');
						stringBuilder.Append(SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForHtmlStringArray(SearchScopes)));
						stringBuilder.Append(';');
						stringBuilder.Append("\";\n");
					}
					if (DefaultScopes != null && string.Empty != DefaultScopes)
					{
						stringBuilder.Append("\th+=\"");
						stringBuilder.Append("DefaultScopes");
						stringBuilder.Append('=');
						stringBuilder.Append(SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.SearchCommon.EncodeForHtmlStringArray(DefaultScopes)));
						stringBuilder.Append(';');
						stringBuilder.Append("\";\n");
					}
					stringBuilder.Append("\th += \"");
					stringBuilder.Append("SBoxId");
					stringBuilder.Append('=');
					stringBuilder.Append("\"+(''!=document.forms[0].elements['");
					stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
					stringBuilder.Append("'].value?'");
					stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
					stringBuilder.Append("':'')+\"");
					stringBuilder.Append(';');
					stringBuilder.Append("\";\n");
					if (m_ddlScopes != null && m_ddlScopes.Items.Count > 0)
					{
						stringBuilder.Append("\th+=\"");
						stringBuilder.Append("SSDDLId");
						stringBuilder.Append('=');
						stringBuilder.Append(m_ddlScopes.UniqueID);
						stringBuilder.Append(';');
						stringBuilder.Append("\";\n");
					}
					if (m_bShowAdvancedControl)
					{
						stringBuilder.Append("\th += ");
						stringBuilder.Append("SPSOASCCS");
						stringBuilder.Append("();\n");
					}
					stringBuilder.Append("\r\n\tf.elements['");
					stringBuilder.Append("MSSPSKeywordScopeFrom");
					stringBuilder.Append("'].value=h;");
					stringBuilder.Append(m_bShowAdvancedControl ? string.Empty : "if(bsubmit)");
					stringBuilder.Append("f.submit();\r\n}");
				}
				else
				{
					stringBuilder.Append("\r\n\tvar\tsk = document.forms[0].elements['");
					stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
					stringBuilder.Append("'].value;\r\n\tvar\tsch\t= '");
					stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SearchResultPageURL));
					stringBuilder.Append("?");
					stringBuilder.Append("k");
					stringBuilder.Append("=' + canonicalizedUtf8FromUnicode(sk);\r\n");
					if (m_ddlScopes != null && m_ddlScopes.Items.Count > 0)
					{
						stringBuilder.Append("\r\n\tvar\td =\tdocument.forms[0].elements['");
						stringBuilder.Append(m_ddlScopes.UniqueID);
						stringBuilder.Append("'];\r\n\tvar\tsv = d.options[d.selectedIndex].value;\r\n\tif('' != sv)\r\n\t{\r\n\t\tvar s = d.options[d.selectedIndex].text;\r\n\t\tif(null\t!= s){\r\n\t\t\ts =\ts.replace(/%/g,\t\"%25\").replace(/,/g, \"%2c\").replace(/;/g, \"%3b\");\r\n\t\t}\r\n\t\tsch\t+= \"&");
						stringBuilder.Append("s");
						stringBuilder.Append("=\" + canonicalizedUtf8FromUnicode(s);\r\n\t}");
					}
					stringBuilder.Append("\r\n\tvar\tctx\t= '';");
					stringBuilder.Append((m_searchWithInContextHidden == null) ? string.Empty : ("ctx =\tdocument.forms[0].elements['" + m_searchWithInContextHidden.UniqueID + "'].value;"));
					stringBuilder.Append("\r\n\tif (ctx\t!= ''");
					stringBuilder.Append((m_ddlScopes == null) ? string.Empty : " && sv == '$$$csScope$$$'");
					stringBuilder.Append(")\r\n\t{\r\n\t\tsch\t+= '&");
					stringBuilder.Append("w");
					stringBuilder.Append("=' + canonicalizedUtf8FromUnicode(ctx);");
					stringBuilder.Append("\r\n\t\tsch += '&");
					stringBuilder.Append("ct");
					stringBuilder.Append("=");
					stringBuilder.Append(0);
					stringBuilder.Append("';\r\n\t}\r\n\r\n\tvar orn = document.getElementById('");
					stringBuilder.Append(m_strHiddenContextSensitiveScopeRealName);
					stringBuilder.Append("');\r\n\tif(null != orn){\r\n\t\tsch += '");
					stringBuilder.Append("&");
					stringBuilder.Append("rs");
					stringBuilder.Append("=");
					stringBuilder.Append("' + canonicalizedUtf8FromUnicode(orn.value);\r\n\t}\r\n");
					stringBuilder.Append("\r\n\twindow.top.window.location = sch;\r\n\tif(null\t!= event) event.returnValue = false;\r\n\treturn;\r\n}\r\n");
				}
				stringBuilder.Append("function ");
				stringBuilder.Append(PrefixPartSpecificID(m_strSearchAdvancedScriptName));
				stringBuilder.Append("(){\r\n\tvar f = document.forms[0];\r\n\tvar\th =\tf.elements['");
				stringBuilder.Append("SPSHASOO");
				stringBuilder.Append("'];\r\n\tif(null\t!= h){\r\n\t\tif(h.value==\"On\"){\r\n\t\t\th.value=\"Off\";\r\n\t\t\tf.elements['");
				stringBuilder.Append("MSSPSKeywordScopeFrom");
				stringBuilder.Append("'].value=\"");
				stringBuilder.Append("SBoxId");
				stringBuilder.Append('=');
				stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
				stringBuilder.Append(';');
				stringBuilder.Append("\";\r\n\t\t} \r\n\t\t\t\telse \r\n\t\t\t\t{\r\n\t\t\th.value=\"On\";\r\n\t\t}\r\n\t}\r\n\tf.elements['");
				stringBuilder.Append("SPSSBWFEHC");
				stringBuilder.Append("'].value=\"Advanced\";\r\n\tif(null\t!= f.elements['__VIEWSTATE'])\r\n\t\tf.elements['__VIEWSTATE'].parentNode.removeChild(f.elements['__VIEWSTATE']);\r\n\tif(null\t!= f.elements['MSO_PageHashCode'])\r\n\t\tf.elements['MSO_PageHashCode'].parentNode.removeChild(f.elements['MSO_PageHashCode']);\r\n");
				if (SearchResultPageURL != null && string.Empty != SearchResultPageURL)
				{
					stringBuilder.Append("\r\n\tf.elements['");
					stringBuilder.Append("MSSPSKeywordScopeFrom");
					stringBuilder.Append("'].value=\"");
					stringBuilder.Append("SBoxId");
					stringBuilder.Append('=');
					stringBuilder.Append("\"+(''!=f.elements['");
					stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
					stringBuilder.Append("'].value?'");
					stringBuilder.Append(m_searchKeyWordTextBox.UniqueID);
					stringBuilder.Append("':'')+\"");
					stringBuilder.Append(';');
					stringBuilder.Append("\";\n");
					stringBuilder.Append("\tf.action=\"");
					stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SearchResultPageURL));
					stringBuilder.Append("\";\r\n");
				}
				stringBuilder.Append("\tf.target = '_top';\r\n\tf.submit();\r\n}");
				stringBuilder.Append("// -->\r\n\t\t\t\t\t\t</script>");
				Page.ClientScript.RegisterClientScriptBlock(GetType(), key, stringBuilder.ToString());
			}
			if (!Page.ClientScript.IsClientScriptBlockRegistered("SPSSearchGoIcon"))
			{
				Page.ClientScript.RegisterClientScriptBlock(GetType(), "SPSSearchGoIcon", "\r\n<SCRIPT\tLANGUAGE=\"JavaScript\">\r\n<!--\r\nfunction newImage(arg) {\r\n\tvar\trslt = new Image();\r\n\trslt.src = arg;\r\n\treturn rslt;\r\n}\r\n\r\nfunction changeImages(a, b)\t{\r\n\ta.src =\tb;\r\n}\r\n\r\nnewImage(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo02RTL.gif" : "icongo02.gif")) + "\");\r\nnewImage(\"" + SPHttpUtility.EcmaScriptStringLiteralEncode(ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, isUICultureRTL ? "icongo03RTL.gif" : "icongo03.gif")) + "\");\r\n// -->\r\n</SCRIPT>\r\n");
			}
			base.OnPreRender(sender, e);
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead. </summary>
	/// <param name="writer">The HtmlTextWriter object that receives the WebPart content.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		StopProcessingRequestIfNotNeeded();
		if (NothingShouldBeRendered)
		{
			return;
		}
		try
		{
			if (EnableCache && RenderCachedOutput(ref writer))
			{
				return;
			}
			if (TemplateMode)
			{
				RenderTemplateMode(writer);
				return;
			}
			if (m_searchKeyWordTextBox != null)
			{
				m_searchKeyWordTextBox.Text = Microsoft.SharePoint.Portal.WebControls.SearchCommon.TrimAndChopStringBySize(m_searchKeyWordTextBox.Text, 300);
			}
			if (!string.IsNullOrEmpty(m_strContextSensitiveScopeRealName))
			{
				writer.Write("<input type=\"hidden\" name=\"");
				writer.Write(m_strHiddenContextSensitiveScopeRealName);
				writer.Write("\" value=\"");
				writer.Write(HttpEncodingUtility.HtmlAttributeEncode(m_strContextSensitiveScopeRealName));
				writer.Write("\">");
			}
			base.RenderWebPart(writer);
			if (m_error.IsFatal)
			{
				writer.Write(m_error.ToHtmlString());
			}
			if (EnableCache)
			{
				StoreCachedOutput(ref writer);
			}
		}
		catch (Exception ex)
		{
			m_error.AddMessage(Microsoft.SharePoint.Portal.WebControls.QueryUIError.ErrorLevel.Info, ex.ToString());
			writer.Write(m_error.ToHtmlString());
		}
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead. For Enterprise Search in Microsoft Office SharePoint Server 2007, use the <see cref="T:Microsoft.SharePoint.PortalWebControls.SearchBoxEx" /> instead.  </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Dispose()
	{
		base.Dispose();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		CreateChildControls();
		StringWriter stringWriter = new StringWriter();
		HtmlTextWriter output = new HtmlTextWriter(stringWriter);
		RenderWebPart(output);
		return stringWriter.ToString();
	}
}
