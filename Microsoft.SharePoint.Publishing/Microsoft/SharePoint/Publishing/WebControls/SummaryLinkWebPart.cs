using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Security.Cryptography;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Derived ASP.NET Web Part that is used to interact with SummaryLinks.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[CLSCompliant(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:SummaryLinkWebPart")]
public sealed class SummaryLinkWebPart : CmsDataFormWebPart, INamingContainer, IWebPartVariationUpdate
{
	internal enum styleType
	{
		Link,
		Header
	}

	private enum postBackAction
	{
		NoOp,
		DragDrop,
		AddLink,
		EditLink,
		DeleteLink,
		AddGroup,
		EditGroup,
		DeleteGroup,
		EditView,
		SortLinks
	}

	private enum dropCommand
	{
		DropItemInGroup,
		DropItemAboveItem,
		DropItemBelowItem,
		DropItemBelowGroupHeader,
		DropGroupAboveGroup,
		DropGroupBelowGroup
	}

	private const string MainXslPath = "/Style Library/XSL Style Sheets/SummaryLinkMain.xsl";

	private const string HeaderXslPath = "/Style Library/XSL Style Sheets/Header.xsl";

	private const string ItemXslPath = "/Style Library/XSL Style Sheets/ItemStyle.xsl";

	private const string PostbackKeySourceListItemId = "SourceListItemId";

	private const string PostbackKeyTargetListItemId = "TargetListItemId";

	private const string PostbackKeySourceGroupId = "SourceGroupId";

	private const string PostbackKeyTargetGroupId = "TargetGroupId";

	private const string PostbackKeyIsGroupDrop = "IsGroupDrop";

	private const string PostbackKeyDropPlacement = "DropPlacement";

	private const string PostbackKeyLinkId = "LinkId";

	private const string PostbackKeyLoginName = "LoginName";

	private const string PostbackKeySipAddress = "SipAddress";

	private const string PostbackKeyTitle = "Title";

	private const string PostbackKeyDescription = "Description";

	private const string PostbackKeyLinkUrl = "LinkUrl";

	private const string PostbackKeyImageUrl = "ImageUrl";

	private const string PostbackKeyImageAltText = "ImageAltText";

	private const string PostbackKeyGroup = "Group";

	private const string PostbackKeyStyle = "Style";

	private const string PostbackKeyOpenInNewWindow = "OpenInNewWindow";

	private const string PostbackKeyLinkToolTip = "LinkToolTip";

	private const string PostbackKeyName = "Name";

	private const string PostbackKeyColumns = "Columns";

	private const string PostbackKeyLinkStyle = "LinkStyle";

	private const string PostbackKeyHeaderStyle = "HeaderStyle";

	private const string PostbackKeyUpdateAllLinks = "UpdateAllLinks";

	private const string PostbackKeySummaryLinkValue = "SummaryLinkValue";

	private SummaryLinkFieldControl wrappingControl;

	private bool canHaveServerControls = true;

	private string summaryLinkStore = "";

	private ArrayList managedLinks;

	private string managedLinkHash;

	private SummaryLinkCollection selectedData;

	private SummaryLinkFieldValue summaryLinkValue;

	private DropDownList headerTemplates = new DropDownList();

	private DropDownList itemTemplates = new DropDownList();

	private Hashtable postbackData;

	private bool isFieldControlMode => wrappingControl != null;

	public override bool CanHaveServerControls
	{
		get
		{
			return canHaveServerControls;
		}
		set
		{
			canHaveServerControls = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	protected override string DefaultSampleData => string.Format(CultureInfo.InvariantCulture, "<dsQueryResponse>\r\n                    <Rows>\r\n                        <Row Title=\"{0}\" Order=\"1\" BeginColumn=\"True\" IsGroupHeader=\"True\" />\r\n                        <Row Title=\"{1} 1\" LinkUrl=\"http://{1}1\" Group=\"{0}\" Order=\"2\" BeginColumn=\"False\" IsGroupHeader=\"False\" />\r\n                        <Row Title=\"{1} 2\" LinkUrl=\"http://{1}2\" Group=\"{0}\" Order=\"3\" BeginColumn=\"False\" IsGroupHeader=\"False\" />\r\n                        <Row Title=\"{1} 3\" LinkUrl=\"http://{1}3\" Group=\"{0}\" Order=\"4\" BeginColumn=\"False\" IsGroupHeader=\"False\" />\r\n                    </Rows>\r\n                    </dsQueryResponse>", new object[2]
	{
		Resources.GetString("SlwpSampleDataGroupHeaderTitle"),
		Resources.GetString("SlwpSampleDataItemTitle")
	});

	/// <summary>Stores the serialized SummaryLink data.</summary>
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string SummaryLinkStore
	{
		get
		{
			return summaryLinkStore;
		}
		set
		{
			summaryLinkStore = value;
		}
	}

	/// <summary>Stores the URLs of the SummaryLinks, for automatic link update.</summary>
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[ManagedLink(Fixup = true)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public ArrayList ManagedLinks
	{
		get
		{
			if (managedLinks == null)
			{
				managedLinks = new ArrayList();
			}
			return managedLinks;
		}
		set
		{
			managedLinks = value;
		}
	}

	/// <summary>Hash table of ManagedLinks used to determine if any link targets have changed.</summary>
	public string ManagedLinkHash
	{
		get
		{
			return managedLinkHash;
		}
		set
		{
			managedLinkHash = value;
		}
	}

	/// <summary>Gets or sets the SummaryLinkValue for the Web Part.</summary>
	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)]
	[WebPartStorage(Storage.None)]
	public SummaryLinkFieldValue SummaryLinkValue
	{
		get
		{
			if (summaryLinkValue == null)
			{
				summaryLinkValue = new SummaryLinkFieldValue(summaryLinkStore);
			}
			return summaryLinkValue;
		}
		set
		{
			summaryLinkValue = value;
			if (summaryLinkValue != null)
			{
				summaryLinkStore = summaryLinkValue.ToString();
			}
			else
			{
				summaryLinkStore = string.Empty;
			}
		}
	}

	private bool isEditMode
	{
		get
		{
			bool result = false;
			try
			{
				if (!IsDesignTime() && ConsoleUtilities.IsCurrentlyInSomeEditMode(Page) && isEditModeAllowed)
				{
					result = true;
				}
			}
			catch (HttpException)
			{
				result = false;
			}
			return result;
		}
	}

	private bool isEditModeAllowed
	{
		get
		{
			bool result = false;
			if (isFieldControlMode)
			{
				WebPartManager webPartManager = null;
				if (Page != null)
				{
					webPartManager = WebPartManager.GetCurrentWebPartManager(Page);
				}
				result = ((webPartManager == null || webPartManager.Personalization.Scope != PersonalizationScope.User) ? true : false);
			}
			else if (!base.IsStandalone)
			{
				SPWebPartManager sPWebPartManager = null;
				if (Page != null)
				{
					sPWebPartManager = WebPartManager.GetCurrentWebPartManager(Page) as SPWebPartManager;
				}
				result = ((sPWebPartManager == null || sPWebPartManager.GetPermissions(this) == Permissions.AllProperties) ? true : false);
			}
			return result;
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		if (UpdateManagedLinks() && !Page.IsPostBack)
		{
			setSaveProperties();
		}
		base.OnInit(e);
	}

	/// <summary>Constructs a new SummaryLinkWebPart.</summary>
	public SummaryLinkWebPart()
		: base("/Style Library/XSL Style Sheets/SummaryLinkMain.xsl", "/Style Library/XSL Style Sheets/Header.xsl", "/Style Library/XSL Style Sheets/ItemStyle.xsl")
	{
	}

	/// <summary>Constructs a SummaryLinkWebPart wrapped by a SummaryLinkFieldControl This SummaryLinkWebPart stores and uses information in the SummaryLinkFieldControl.</summary>
	/// <param name="wrappingControl">A SummaryLinkFieldControl component to use as a wrapper for the SummaryLinkWebPart object.</param>
	public SummaryLinkWebPart(SummaryLinkFieldControl wrappingControl)
		: base("/Style Library/XSL Style Sheets/SummaryLinkMain.xsl", "/Style Library/XSL Style Sheets/Header.xsl", "/Style Library/XSL Style Sheets/ItemStyle.xsl")
	{
		this.wrappingControl = wrappingControl;
	}

	private bool UpdateManagedLinks()
	{
		bool result = false;
		checked
		{
			if (hasWebPartStorage() && validateManagedLinks())
			{
				string strA = computeManagedLinkHash();
				if (string.CompareOrdinal(strA, managedLinkHash) != 0)
				{
					SPSite contextSite = CommonUtility.TryGetCurrentContextSite();
					int num = 0;
					foreach (SummaryLink summaryLink in SummaryLinkValue.SummaryLinks)
					{
						try
						{
							if (!string.IsNullOrEmpty(summaryLink.LinkUrl))
							{
								string url = (string)managedLinks[num];
								summaryLink.LinkUrl = TaxonomyNavUrlFixup.DecodeFixupUrl(contextSite, url);
								num++;
							}
							if (!string.IsNullOrEmpty(summaryLink.ImageUrl))
							{
								summaryLink.ImageUrl = (string)managedLinks[num];
								num++;
							}
						}
						catch (ArgumentException)
						{
							num++;
						}
					}
					SummaryLinkStore = SummaryLinkValue.ToString();
					managedLinkHash = strA;
					result = true;
				}
			}
			return result;
		}
	}

	private bool validateManagedLinks()
	{
		bool result = true;
		int num = 0;
		checked
		{
			foreach (SummaryLink summaryLink in SummaryLinkValue.SummaryLinks)
			{
				if (!string.IsNullOrEmpty(summaryLink.LinkUrl))
				{
					num++;
				}
				if (!string.IsNullOrEmpty(summaryLink.ImageUrl))
				{
					num++;
				}
			}
			if (ManagedLinks.Count == 0 || ManagedLinks.Count != num)
			{
				result = false;
			}
			return result;
		}
	}

	private string computeManagedLinkHash()
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string managedLink in ManagedLinks)
		{
			stringBuilder.Append(managedLink);
		}
		byte[] bytes = Encoding.ASCII.GetBytes(stringBuilder.ToString());
		using SHA1CryptoServiceProvider sHA1CryptoServiceProvider = new SHA1CryptoServiceProvider();
		byte[] inputBytes = sHA1CryptoServiceProvider.ComputeHash(bytes);
		return byteArrayToString(inputBytes);
	}

	private static string byteArrayToString(byte[] inputBytes)
	{
		StringBuilder stringBuilder = new StringBuilder(inputBytes.Length);
		for (int i = 0; i < inputBytes.Length; i = checked(i + 1))
		{
			stringBuilder.Append(inputBytes[i].ToString("X2", CultureInfo.InvariantCulture));
		}
		return stringBuilder.ToString();
	}

	private void setSaveProperties()
	{
		if (hasWebPartStorage())
		{
			try
			{
				base.SaveProperties = true;
			}
			catch (WebPartPageUserException)
			{
				ULS.SendTraceTag(308131u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SummaryLinkWebPart cannot save updated managed links on page {0} because current user doesn't have sufficient permissions.", SPContext.Current.ListItemServerRelativeUrl);
			}
		}
	}

	private bool hasWebPartStorage()
	{
		return base.WebPartManager != null;
	}

	/// <summary>Returns the tool parts that are displayed in the tool pane.</summary>
	/// <returns>An array of tool parts that will appear in the tool pane.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		WebPartToolPart webPartToolPart = new WebPartToolPart();
		return new ToolPart[2]
		{
			new SummaryLinkToolPart(),
			webPartToolPart
		};
	}

	/// <summary>Connects the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPart" /> object to the data source control.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	protected override bool ConnectToDataSourceControl()
	{
		return false;
	}

	/// <summary>Gets the path to the XPath navigator.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Xml.XPath.XPathNavigator" />
	/// .</returns>
	/// <param name="viewPath"></param>
	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		if (IsDesignTime())
		{
			return base.GetXPathNavigator(viewPath);
		}
		IssueQuery();
		XPathNavigator xPathNavigator = null;
		return new SummaryLinkNavigator(selectedData);
	}

	/// <summary>Provides a callback for the data source.</summary>
	/// <param name="data">The associated data.</param>
	public void OnDataSelected(IEnumerable data)
	{
		selectedData = data as SummaryLinkCollection;
	}

	private void IssueQuery()
	{
		if (isEditMode)
		{
			updateSummaryLinks();
		}
		selectedData = SummaryLinkValue.SummaryLinks;
	}

	/// <param name="argList"></param>
	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		argList.AddParameter("slw_columnwidth", string.Empty, 100 / SummaryLinkValue.DisplayColumns);
		PostBackOptions postBackOptions = new PostBackOptions(this, "SLWPToken");
		postBackOptions.TrackFocus = true;
		argList.AddParameter("slw_webpartpostback", string.Empty, SPHttpUtility.EcmaScriptStringLiteralEncode(Page.ClientScript.GetPostBackEventReference(postBackOptions)));
		argList.AddParameter("slw_iseditmode", string.Empty, isEditMode);
		argList.AddParameter("slw_viewemptytext", string.Empty, Resources.GetString("WebPartViewEmptyText"));
		argList.AddParameter("slw_clientid", string.Empty, ClientID);
		if (IsDesignTime())
		{
			argList.AddParameter("slw_isungroupedmode", string.Empty, false);
		}
		else
		{
			argList.AddParameter("slw_isungroupedmode", string.Empty, SummaryLinkValue.Groups.Count == 0);
		}
		WebPartRuntime value = new WebPartRuntime();
		argList.AddExtensionObject("http://schemas.microsoft.com/WebPart/v3/Publishing/runtime", value);
		base.ModifyXsltArgumentList(argList);
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (isEditMode)
		{
			if (SPUtility.ContextCompatibilityLevel < 15)
			{
				CssRegistration.Register("Themable/portal.css");
			}
			discoverImportedTemplates();
		}
	}

	/// <param name="e"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (isEditMode)
		{
			ScriptLink.Register(Page, "cmssummarylinks.js", SPUtility.ContextCompatibilityLevel < 15);
			registerSlwpVariables();
		}
		base.OnPreRender(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (isEditMode)
		{
			SummaryLinkToolbar child = new SummaryLinkToolbar(this);
			Controls.Add(child);
		}
		base.CreateChildControls();
	}

	/// <returns>Returns 
	/// <see cref="T:System.Object" />
	/// .</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override object SaveViewState()
	{
		Pair pair = new Pair();
		if (isEditMode)
		{
			pair.First = base.SaveViewState();
			pair.Second = SummaryLinkValue.ToString();
		}
		return pair;
	}

	/// <summary>Loads the last saved view state of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPart" /> object.</summary>
	/// <param name="savedState"></param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void LoadViewState(object savedState)
	{
		Pair pair = (Pair)savedState;
		if (savedState == null)
		{
			base.LoadViewState((object)null);
			return;
		}
		base.LoadViewState(pair.First);
		if (pair.Second != null)
		{
			string serializedValue = (string)pair.Second;
			SummaryLinkValue = new SummaryLinkFieldValue(serializedValue);
		}
	}

	private void registerSlwpVariables()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (CommonUtilities.IsSspAvailable())
		{
			stringBuilder.Append("var slwp_isSspAvailable = true;");
		}
		else
		{
			stringBuilder.Append("var slwp_isSspAvailable = false;");
		}
		stringBuilder.Append("var slwp_webUrl = '");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SPContext.GetContext(HttpContext.Current).Web.ServerRelativeUrl.TrimEnd('/')));
		stringBuilder.Append("';");
		SPPageContentManager.RegisterClientScriptBlock(Page, GetType(), "variablesScript", stringBuilder.ToString());
	}

	internal string getNewItemOnClickScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("popupAddEditLinkDialog");
		stringBuilder.Append("(");
		stringBuilder.Append("'Add'");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedGroupQueryStringValue());
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedStyleQueryStringValue(styleType.Link));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		string displayName = CmsDataFormWebPart.GetDisplayName(itemTemplates, SummaryLinkValue.LinkStyle);
		stringBuilder.Append(getEncodedQueryStringValue(displayName));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedPostBackEventReference());
		stringBuilder.Append("'");
		stringBuilder.Append(")");
		stringBuilder.Append(";return false;");
		return stringBuilder.ToString();
	}

	internal string getNewGroupOnClickScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("popupAddEditGroupDialog");
		stringBuilder.Append("(");
		stringBuilder.Append("'Add'");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("''");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedGroupQueryStringValue());
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedPostBackEventReference());
		stringBuilder.Append("'");
		stringBuilder.Append(")");
		stringBuilder.Append(";return false;");
		return stringBuilder.ToString();
	}

	internal string getConfigureStylesAndLayoutOnClickScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("popupConfigureStylesAndLayoutDialog");
		stringBuilder.Append("(");
		stringBuilder.Append(getEncodedNumColummns());
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedStyleQueryStringValue(styleType.Link));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		string displayName = CmsDataFormWebPart.GetDisplayName(itemTemplates, SummaryLinkValue.LinkStyle);
		stringBuilder.Append(getEncodedQueryStringValue(displayName));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedStyleQueryStringValue(styleType.Header));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		string displayName2 = CmsDataFormWebPart.GetDisplayName(headerTemplates, SummaryLinkValue.GroupStyle);
		stringBuilder.Append(getEncodedQueryStringValue(displayName2));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedPostBackEventReference());
		stringBuilder.Append("'");
		stringBuilder.Append(")");
		stringBuilder.Append(";return false;");
		return stringBuilder.ToString();
	}

	internal string getSortLinksOnClickScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("popupSortLinksDialog");
		stringBuilder.Append("(");
		stringBuilder.Append("'");
		stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(SummaryLinkValue.ToString()));
		stringBuilder.Append("'");
		stringBuilder.Append(",");
		stringBuilder.Append("'");
		stringBuilder.Append(getEncodedPostBackEventReference());
		stringBuilder.Append("'");
		stringBuilder.Append(")");
		stringBuilder.Append(";return false;");
		return stringBuilder.ToString();
	}

	internal string getEncodedNumColummns()
	{
		return SPHttpUtility.EcmaScriptStringLiteralEncode(Convert.ToString(SummaryLinkValue.DisplayColumns, CultureInfo.InvariantCulture));
	}

	internal static string getEncodedQueryStringValue(string value)
	{
		return SPHttpUtility.EcmaScriptStringLiteralEncode(value);
	}

	internal string getEncodedPostBackEventReference()
	{
		PostBackOptions postBackOptions = new PostBackOptions(this, "SLWPToken");
		postBackOptions.TrackFocus = true;
		return SPHttpUtility.EcmaScriptStringLiteralEncode(Page.ClientScript.GetPostBackEventReference(postBackOptions));
	}

	internal string getEncodedGroupQueryStringValue()
	{
		StringBuilder stringBuilder = new StringBuilder();
		int count = SummaryLinkValue.Groups.Count;
		checked
		{
			for (int i = 0; i < count; i++)
			{
				string keyOrValueToEncode = SummaryLinkValue.Groups[i];
				keyOrValueToEncode = SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode);
				stringBuilder.Append(keyOrValueToEncode);
				if (i < count - 1)
				{
					stringBuilder.Append("&");
				}
			}
			return SPHttpUtility.EcmaScriptStringLiteralEncode(stringBuilder.ToString());
		}
	}

	internal string getEncodedStyleQueryStringValue(styleType theStyleType)
	{
		StringBuilder stringBuilder = new StringBuilder();
		switch (theStyleType)
		{
		case styleType.Link:
			foreach (ListItem item in itemTemplates.Items)
			{
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(item.Text));
				stringBuilder.Append("&");
			}
			break;
		case styleType.Header:
			foreach (ListItem item2 in headerTemplates.Items)
			{
				stringBuilder.Append(SPHttpUtility.UrlKeyValueEncode(item2.Text));
				stringBuilder.Append("&");
			}
			break;
		}
		int length = stringBuilder.Length;
		if (length >= 1)
		{
			stringBuilder.Remove(checked(stringBuilder.Length - 1), 1);
		}
		return SPHttpUtility.EcmaScriptStringLiteralEncode(stringBuilder.ToString());
	}

	private void discoverImportedTemplates()
	{
		PopulateHeaderDropDown(headerTemplates, "");
		PopulateItemDropDown(itemTemplates, "");
	}

	internal string getItemDisplayName(string templateName)
	{
		return CmsDataFormWebPart.GetDisplayName(itemTemplates, templateName);
	}

	/// <param name="eventArg"></param>
	protected override void PreprocessPostBackEvent(ref string eventArg)
	{
		if (parsePostBackData(ref eventArg))
		{
			performPostBackActions();
		}
	}

	private bool parsePostBackData(ref string postBackData)
	{
		bool result = false;
		string[] array = postBackData.Split(';');
		string text = array[0];
		if (text == "SLWP_PARAM")
		{
			string[] array2 = array;
			foreach (string text2 in array2)
			{
				int num = text2.IndexOf('=');
				if (num == -1)
				{
					continue;
				}
				string text3 = text2.Substring(0, num);
				if (text3.Length > 0)
				{
					string keyOrValueToDecode = checked(text2.Substring(num + 1, text2.Length - num - 1));
					if (postbackData == null)
					{
						postbackData = new Hashtable();
					}
					postbackData[text3] = SPHttpUtility.UrlKeyValueDecode(keyOrValueToDecode);
				}
			}
			postBackData = "";
			result = true;
		}
		return result;
	}

	private void updateSummaryLinks()
	{
		SummaryLinkValue.UpdateLinkProperties();
	}

	private void performPostBackActions()
	{
		updateSummaryLinks();
		switch (getPostBackAction())
		{
		case postBackAction.DragDrop:
			performDragDropCommand();
			break;
		case postBackAction.AddLink:
			performAddLinkCommand();
			break;
		case postBackAction.EditLink:
			performEditLinkCommand();
			break;
		case postBackAction.DeleteLink:
			performDeleteLinkCommand();
			break;
		case postBackAction.AddGroup:
			performAddGroupCommand();
			break;
		case postBackAction.EditGroup:
			performEditGroupCommand();
			break;
		case postBackAction.DeleteGroup:
			performDeleteGroupCommand();
			break;
		case postBackAction.EditView:
			performEditViewCommand();
			break;
		case postBackAction.SortLinks:
			performSortLinksCommand();
			break;
		}
		if (!hasWebPartStorage())
		{
			return;
		}
		SummaryLinkStore = SummaryLinkValue.ToString();
		ArrayList arrayList = new ArrayList(checked(SummaryLinkValue.SummaryLinks.Count * 2));
		foreach (SummaryLink summaryLink in SummaryLinkValue.SummaryLinks)
		{
			if (!string.IsNullOrEmpty(summaryLink.LinkUrl))
			{
				string value = TaxonomyNavUrlFixup.EncodeFixupUrlForContextSite(summaryLink.LinkUrl);
				arrayList.Add(value);
			}
			if (!string.IsNullOrEmpty(summaryLink.ImageUrl))
			{
				arrayList.Add(summaryLink.ImageUrl);
			}
		}
		managedLinks = arrayList;
		managedLinkHash = computeManagedLinkHash();
		setSaveProperties();
	}

	private postBackAction getPostBackAction()
	{
		postBackAction result = postBackAction.NoOp;
		if (postbackData != null && postbackData.ContainsKey("Action"))
		{
			result = postbackData["Action"].ToString() switch
			{
				"DragDrop" => postBackAction.DragDrop, 
				"AddLink" => postBackAction.AddLink, 
				"EditLink" => postBackAction.EditLink, 
				"DeleteLink" => postBackAction.DeleteLink, 
				"AddGroup" => postBackAction.AddGroup, 
				"EditGroup" => postBackAction.EditGroup, 
				"DeleteGroup" => postBackAction.DeleteGroup, 
				"EditView" => postBackAction.EditView, 
				"SortLinks" => postBackAction.SortLinks, 
				_ => postBackAction.NoOp, 
			};
		}
		return result;
	}

	private void validateDragDropCommandParams()
	{
		validateParamPresent("SourceListItemId");
		validateParamPresent("TargetListItemId");
		validateParamPresent("SourceGroupId");
		validateParamPresent("TargetGroupId");
		validateParamPresent("IsGroupDrop");
		validateParamPresent("DropPlacement");
	}

	private void performDragDropCommand()
	{
		validateDragDropCommandParams();
		switch (getPostbackDropCommand())
		{
		case dropCommand.DropItemAboveItem:
		{
			int itemFrom3 = Convert.ToInt32(postbackData["SourceListItemId"], CultureInfo.InvariantCulture);
			int itemTo2 = Convert.ToInt32(postbackData["TargetListItemId"], CultureInfo.InvariantCulture);
			moveListItem(itemFrom3, itemTo2, SummaryLinkCollection.relativePlacement.before);
			break;
		}
		case dropCommand.DropItemBelowItem:
		{
			int itemFrom2 = Convert.ToInt32(postbackData["SourceListItemId"], CultureInfo.InvariantCulture);
			int itemTo = Convert.ToInt32(postbackData["TargetListItemId"], CultureInfo.InvariantCulture);
			moveListItem(itemFrom2, itemTo, SummaryLinkCollection.relativePlacement.after);
			break;
		}
		case dropCommand.DropItemBelowGroupHeader:
		{
			int itemFrom = Convert.ToInt32(postbackData["SourceListItemId"], CultureInfo.InvariantCulture);
			string groupTo3 = postbackData["TargetGroupId"].ToString();
			moveItemBelowGroupHeader(itemFrom, groupTo3);
			break;
		}
		case dropCommand.DropGroupAboveGroup:
		{
			string groupFrom2 = postbackData["SourceGroupId"].ToString();
			string groupTo2 = postbackData["TargetGroupId"].ToString();
			moveGroup(groupFrom2, groupTo2, SummaryLinkCollection.relativePlacement.before);
			break;
		}
		case dropCommand.DropGroupBelowGroup:
		{
			string groupFrom = postbackData["SourceGroupId"].ToString();
			string groupTo = postbackData["TargetGroupId"].ToString();
			moveGroup(groupFrom, groupTo, SummaryLinkCollection.relativePlacement.after);
			break;
		}
		}
	}

	private void moveGroup(string groupFrom, string groupTo, SummaryLinkCollection.relativePlacement placement)
	{
		if (!string.IsNullOrEmpty(groupFrom) && !string.IsNullOrEmpty(groupTo))
		{
			SummaryLinkCollection summaryLinks = SummaryLinkValue.SummaryLinks;
			List<SummaryLink> list = summaryLinks.removeRangeFromGroup(groupFrom);
			if (list.Count > 0)
			{
				summaryLinks.insertRangeAdjacentToGroup(list, groupTo, placement);
			}
		}
	}

	private void moveItemBelowGroupHeader(int itemFrom, string groupTo)
	{
		if (string.IsNullOrEmpty(groupTo))
		{
			return;
		}
		string id = itemFrom.ToString(CultureInfo.InvariantCulture);
		SummaryLinkCollection summaryLinks = SummaryLinkValue.SummaryLinks;
		SummaryLink summaryLink;
		try
		{
			summaryLink = summaryLinks[id];
		}
		catch (IndexOutOfRangeException)
		{
			return;
		}
		summaryLinks.Remove(summaryLink);
		summaryLink.Group = groupTo;
		int count = summaryLinks.Count;
		int index = count;
		checked
		{
			for (int i = 0; i < count; i++)
			{
				if (summaryLinks[i].IsGroupHeader && string.Compare(summaryLinks[i].Title, groupTo, StringComparison.Ordinal) == 0)
				{
					index = i + 1;
					break;
				}
			}
			summaryLinks.Insert(index, summaryLink);
		}
	}

	private void moveListItem(int itemFrom, int itemTo, SummaryLinkCollection.relativePlacement placement)
	{
		if (itemFrom == itemTo)
		{
			return;
		}
		SummaryLinkCollection summaryLinks = SummaryLinkValue.SummaryLinks;
		SummaryLink summaryLink = null;
		SummaryLink summaryLink2 = null;
		bool flag = false;
		bool flag2 = false;
		foreach (SummaryLink item in summaryLinks)
		{
			if (item.Order == itemFrom)
			{
				summaryLink = item;
				flag = true;
			}
			if (item.Order == itemTo)
			{
				summaryLink2 = item;
				flag2 = true;
			}
			if (flag && flag2)
			{
				break;
			}
		}
		if (!flag || !flag2)
		{
			return;
		}
		summaryLinks.Remove(summaryLink);
		summaryLink.Group = summaryLink2.Group;
		int count = summaryLinks.Count;
		checked
		{
			for (int i = 0; i < count; i++)
			{
				if (summaryLinks[i].Order == itemTo)
				{
					if (placement == SummaryLinkCollection.relativePlacement.before)
					{
						summaryLinks.Insert(i, summaryLink);
					}
					else
					{
						summaryLinks.Insert(i + 1, summaryLink);
					}
					break;
				}
			}
		}
	}

	private dropCommand getPostbackDropCommand()
	{
		if (isDroppingAbove())
		{
			if (isGroupDrop())
			{
				return dropCommand.DropGroupAboveGroup;
			}
			return dropCommand.DropItemAboveItem;
		}
		if (isGroupDrop())
		{
			return dropCommand.DropGroupBelowGroup;
		}
		if (string.IsNullOrEmpty(postbackData["TargetListItemId"].ToString()))
		{
			return dropCommand.DropItemBelowGroupHeader;
		}
		return dropCommand.DropItemBelowItem;
	}

	private bool isGroupDrop()
	{
		return string.Compare(postbackData["IsGroupDrop"].ToString(), "true", StringComparison.OrdinalIgnoreCase) == 0;
	}

	private bool isDroppingAbove()
	{
		return string.Compare(postbackData["DropPlacement"].ToString(), "above", StringComparison.OrdinalIgnoreCase) == 0;
	}

	private void validateAddLinkCommandParams()
	{
		validateParamPresent("LoginName");
		validateParamPresent("SipAddress");
		validateParamPresent("Title");
		validateParamPresent("Description");
		validateParamPresent("LinkUrl");
		validateParamPresent("LinkToolTip");
		validateParamPresent("ImageUrl");
		validateParamPresent("ImageAltText");
		validateParamPresent("Group");
		validateGroupExists(postbackData["Group"].ToString());
		validateParamPresent("Style");
		validateParamPresent("OpenInNewWindow");
	}

	private void performAddLinkCommand()
	{
		validateAddLinkCommandParams();
		SummaryLink summaryLink = new SummaryLink(postbackData["Title"].ToString());
		if (!summaryLink.IsGroupHeader)
		{
			summaryLink.LoginName = postbackData["LoginName"].ToString();
			summaryLink.SipAddress = postbackData["SipAddress"].ToString();
			summaryLink.Description = postbackData["Description"].ToString();
			summaryLink.LinkUrl = postbackData["LinkUrl"].ToString();
			summaryLink.LinkToolTip = postbackData["LinkToolTip"].ToString();
			summaryLink.ImageUrl = postbackData["ImageUrl"].ToString();
			summaryLink.ImageUrlAltText = postbackData["ImageAltText"].ToString();
			summaryLink.Group = postbackData["Group"].ToString();
			summaryLink.OpenInNewWindow = Convert.ToBoolean(postbackData["OpenInNewWindow"].ToString(), CultureInfo.InvariantCulture);
			string displayName = (string)postbackData["Style"];
			string templateName = CmsDataFormWebPart.GetTemplateName(itemTemplates, displayName);
			if (!string.IsNullOrEmpty(templateName))
			{
				summaryLink.Style = templateName;
			}
			addLinkToGroup(summaryLink, postbackData["Group"].ToString());
		}
	}

	private void validateEditLinkCommandParams()
	{
		validateParamPresent("LinkId");
		validateParamPresent("LoginName");
		validateParamPresent("SipAddress");
		validateParamPresent("Title");
		validateParamPresent("Description");
		validateParamPresent("LinkUrl");
		validateParamPresent("LinkToolTip");
		validateParamPresent("ImageUrl");
		validateParamPresent("ImageAltText");
		validateParamPresent("Group");
		validateGroupExists(postbackData["Group"].ToString());
		validateParamPresent("Style");
		validateParamPresent("OpenInNewWindow");
	}

	private void performEditLinkCommand()
	{
		validateEditLinkCommandParams();
		SummaryLink summaryLink = SummaryLinkValue.SummaryLinks[postbackData["LinkId"].ToString()];
		if (!summaryLink.IsGroupHeader)
		{
			summaryLink.LoginName = postbackData["LoginName"].ToString();
			summaryLink.SipAddress = postbackData["SipAddress"].ToString();
			summaryLink.Title = postbackData["Title"].ToString();
			summaryLink.Description = postbackData["Description"].ToString();
			summaryLink.LinkUrl = postbackData["LinkUrl"].ToString();
			summaryLink.LinkToolTip = postbackData["LinkToolTip"].ToString();
			summaryLink.ImageUrl = postbackData["ImageUrl"].ToString();
			summaryLink.ImageUrlAltText = postbackData["ImageAltText"].ToString();
			summaryLink.OpenInNewWindow = Convert.ToBoolean(postbackData["OpenInNewWindow"].ToString(), CultureInfo.InvariantCulture);
			string displayName = (string)postbackData["Style"];
			string templateName = CmsDataFormWebPart.GetTemplateName(itemTemplates, displayName);
			if (!string.IsNullOrEmpty(templateName))
			{
				summaryLink.Style = templateName;
			}
			string text = postbackData["Group"].ToString();
			if (string.Compare(summaryLink.Group, text, StringComparison.Ordinal) != 0)
			{
				SummaryLinkValue.SummaryLinks.Remove(summaryLink);
				summaryLink.Group = postbackData["Group"].ToString();
				addLinkToGroup(summaryLink, text);
			}
		}
	}

	private void validateDeleteLinkCommandParams()
	{
		validateParamPresent("LinkId");
	}

	private void performDeleteLinkCommand()
	{
		validateDeleteLinkCommandParams();
		SummaryLink item = SummaryLinkValue.SummaryLinks[postbackData["LinkId"].ToString()];
		SummaryLinkValue.SummaryLinks.Remove(item);
	}

	private void addLinkToGroup(SummaryLink link, string group)
	{
		SummaryLinkCollection summaryLinks = SummaryLinkValue.SummaryLinks;
		checked
		{
			if (string.IsNullOrEmpty(group))
			{
				bool flag = false;
				for (int i = 0; i < summaryLinks.Count; i++)
				{
					if (summaryLinks[i].IsGroupHeader)
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					summaryLinks.Add(link);
				}
				return;
			}
			bool flag2 = false;
			int num = 0;
			for (int j = 0; j < summaryLinks.Count; j++)
			{
				if (summaryLinks[j].IsGroupHeader && string.Compare(summaryLinks[j].Title, group, StringComparison.Ordinal) == 0)
				{
					flag2 = true;
					num = j;
					break;
				}
			}
			int index = num;
			bool flag3 = false;
			for (int k = num + 1; k < summaryLinks.Count; k++)
			{
				if (summaryLinks[k].IsGroupHeader)
				{
					index = k;
					flag3 = true;
					break;
				}
			}
			if (flag2)
			{
				if (!flag3)
				{
					summaryLinks.Add(link);
				}
				else
				{
					summaryLinks.Insert(index, link);
				}
			}
		}
	}

	private void validateAddGroupCommandParams()
	{
		validateParamPresent("Name");
	}

	private void performAddGroupCommand()
	{
		validateAddGroupCommandParams();
		string text = postbackData["Name"].ToString();
		if (SummaryLinkValue.Groups.Count == 0)
		{
			SummaryLink summaryLink = new SummaryLink(text);
			summaryLink.IsGroupHeader = true;
			SummaryLinkValue.SummaryLinks.Insert(0, summaryLink);
			foreach (SummaryLink summaryLink3 in SummaryLinkValue.SummaryLinks)
			{
				if (!summaryLink3.IsGroupHeader)
				{
					summaryLink3.Group = text;
				}
			}
		}
		else
		{
			SummaryLink summaryLink2 = new SummaryLink(text);
			summaryLink2.IsGroupHeader = true;
			SummaryLinkValue.SummaryLinks.Add(summaryLink2);
		}
		SummaryLinkValue.Groups.Add(text);
	}

	private void validateEditGroupCommandParams()
	{
		validateParamPresent("LinkId");
		validateParamPresent("Name");
	}

	private void performEditGroupCommand()
	{
		validateEditGroupCommandParams();
		SummaryLink summaryLink = SummaryLinkValue.SummaryLinks[postbackData["LinkId"].ToString()];
		string title = summaryLink.Title;
		string text = (summaryLink.Title = postbackData["Name"].ToString());
		foreach (SummaryLink summaryLink2 in SummaryLinkValue.SummaryLinks)
		{
			if (!summaryLink2.IsGroupHeader && string.Compare(summaryLink2.Group, title, StringComparison.Ordinal) == 0)
			{
				summaryLink2.Group = text;
			}
		}
		int count = SummaryLinkValue.Groups.Count;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			if (string.Compare(SummaryLinkValue.Groups[i], title, StringComparison.Ordinal) == 0)
			{
				SummaryLinkValue.Groups[i] = text;
			}
		}
	}

	private void validateDeleteGroupCommandParams()
	{
		validateParamPresent("LinkId");
	}

	private void performDeleteGroupCommand()
	{
		validateDeleteGroupCommandParams();
		SummaryLink summaryLink = SummaryLinkValue.SummaryLinks[postbackData["LinkId"].ToString()];
		if (!summaryLink.IsGroupHeader)
		{
			return;
		}
		string title = summaryLink.Title;
		SummaryLinkValue.Groups.Remove(title);
		SummaryLinkCollection summaryLinks = SummaryLinkValue.SummaryLinks;
		List<SummaryLink> list = summaryLinks.removeRangeFromGroup(title);
		if (list.Count > 0)
		{
			list.RemoveAt(0);
		}
		if (list.Count <= 0)
		{
			return;
		}
		if (summaryLinks.Count > 0)
		{
			string empty = string.Empty;
			SummaryLink summaryLink2 = summaryLinks[0];
			if (!summaryLink2.IsGroupHeader)
			{
				return;
			}
			empty = summaryLink2.Title;
			foreach (SummaryLink item in list)
			{
				item.Group = empty;
			}
			summaryLinks.insertRangeAdjacentToGroup(list, empty, SummaryLinkCollection.relativePlacement.after);
			return;
		}
		foreach (SummaryLink item2 in list)
		{
			item2.Group = string.Empty;
		}
		summaryLinks.AddRange(list);
	}

	private void validateEditViewCommandParams()
	{
		validateParamPresent("Columns");
		validateParamPresent("LinkStyle");
		validateParamPresent("HeaderStyle");
		validateParamPresent("UpdateAllLinks");
	}

	private void performEditViewCommand()
	{
		validateEditViewCommandParams();
		int displayColumns = Convert.ToInt32(postbackData["Columns"], CultureInfo.InvariantCulture);
		SummaryLinkValue.DisplayColumns = displayColumns;
		string displayName = (string)postbackData["LinkStyle"];
		string templateName = CmsDataFormWebPart.GetTemplateName(itemTemplates, displayName);
		if (!string.IsNullOrEmpty(templateName))
		{
			SummaryLinkValue.LinkStyle = templateName;
		}
		string displayName2 = (string)postbackData["UpdateAllLinks"];
		string templateName2 = CmsDataFormWebPart.GetTemplateName(itemTemplates, displayName2);
		if (!string.IsNullOrEmpty(templateName2))
		{
			foreach (SummaryLink summaryLink in SummaryLinkValue.SummaryLinks)
			{
				summaryLink.Style = templateName2;
			}
		}
		string displayName3 = (string)postbackData["HeaderStyle"];
		string templateName3 = CmsDataFormWebPart.GetTemplateName(headerTemplates, displayName3);
		if (!string.IsNullOrEmpty(templateName3))
		{
			SummaryLinkValue.GroupStyle = templateName3;
		}
	}

	private void validateSortLinksCommandParams()
	{
		validateParamPresent("SummaryLinkValue");
	}

	private void performSortLinksCommand()
	{
		validateSortLinksCommandParams();
		string serializedValue = (string)postbackData["SummaryLinkValue"];
		SummaryLinkFieldValue summaryLinkFieldValue = new SummaryLinkFieldValue(serializedValue);
		SummaryLinkValue = summaryLinkFieldValue;
	}

	private void validateParamPresent(string param)
	{
		if (!postbackData.ContainsKey(param))
		{
			ULS.SendTraceTag(913275244u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SummaryLinkWebPart postback data did not include required parameter {0}.", param);
			throw new SummaryLinkWebPartException(Resources.GetString("ErrorPostbackParamMissing"));
		}
	}

	private void validateGroupExists(string group)
	{
		bool flag = false;
		if (string.IsNullOrEmpty(group))
		{
			if (summaryLinkValue.Groups.Count == 0)
			{
				flag = true;
			}
		}
		else
		{
			foreach (string group2 in SummaryLinkValue.Groups)
			{
				if (string.Compare(group2, group, StringComparison.Ordinal) == 0)
				{
					flag = true;
					break;
				}
			}
		}
		if (!flag)
		{
			ULS.SendTraceTag(913275245u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "SummaryLinkWebPart postback data referenced a non-existing group {0}.", group);
			throw new SummaryLinkWebPartException(Resources.GetString("ErrorPostbackInvalidGroup"));
		}
	}

	public void Update(PublishingWeb ownerWeb)
	{
		ListName = null;
	}

	protected override void EnsureList()
	{
		if (DarkDeploymentUtility.IsFeatureEnabledEx(ExpFeatureId.SPPPLATPublishingOnPremWork))
		{
			try
			{
				base.EnsureList();
				return;
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(9204380u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "SummaryLinkWebPart EnsureList exception swallowed: {0}.", ex);
				return;
			}
		}
		base.EnsureList();
	}
}
