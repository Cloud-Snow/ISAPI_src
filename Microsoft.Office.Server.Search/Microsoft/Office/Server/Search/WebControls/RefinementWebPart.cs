using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Schema;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:RefinementWebPart")]
public class RefinementWebPart : DataFormWebPart
{
	public const string MoreLinkPanelIDSuffix = "MoreLinkPanel_9D80D80E-97A5-4057-99C5-CC1AB0E18984";

	private QueryId _QryID;

	private string _RefinementPanelCaption;

	private string _FilterCategoriesDefinition;

	private int _AccuracyIndex = 50;

	private int _DisplayedCategories = 6;

	private int _NumberOfCharsToDisplay = 19;

	private bool _UseDefaultConfiguration = true;

	private bool _ShowMessages;

	internal Microsoft.Office.Server.Search.WebControls.QueryUIError _QueryError;

	private QueryManager _Qdra;

	protected RefinementManager _RefinementManager;

	private bool _IsMorePanelAsyncPostBackInitialized;

	private bool _IsMorePanelAsyncPostBack;

	private bool _HasValidFilterConfigXml;

	private bool _ForceOnInit;

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_QueryId", "SearchResults_CRQueryOptions", "SearchResults_QueryId_ToolTip")]
	[WebBrowsable(true)]
	public QueryId QueryNumber
	{
		get
		{
			return _QryID;
		}
		set
		{
			_QryID = value;
			_ForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RefinementPanel_ToolPart_Prop_RefCaption", "RefinementPanel_ToolPart_Cat_Refinement", "RefinementPanel_ToolPart_Tooltip_RefCaption")]
	[WebBrowsable(true)]
	public string RefinementPanelCaption
	{
		get
		{
			return _RefinementPanelCaption;
		}
		set
		{
			if (value != null && value.Length > 300)
			{
				throw new WebPartPageUserException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars), new object[2]
				{
					value?.Length ?? 0,
					(ushort)300
				}));
			}
			_RefinementPanelCaption = value;
			_ForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RefinementPanel_ToolPart_Prop_FilterCatDef", "RefinementPanel_ToolPart_Cat_Refinement", "RefinementPanel_ToolPart_Tooltip_FilterCatDef")]
	[WebBrowsable(true)]
	public string FilterCategoriesDefinition
	{
		get
		{
			return _FilterCategoriesDefinition;
		}
		set
		{
			_FilterCategoriesDefinition = value;
			if (!UseDefaultConfiguration)
			{
				_ForceOnInit = true;
			}
			_HasValidFilterConfigXml = IsValidXml(_FilterCategoriesDefinition, Microsoft.Office.Server.Search.WebControls.RefinementUtility.FilterConfigXmlXsd, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_ValidatingFilterConfigXML));
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RefinementPanel_ToolPart_Prop_AccuracyIndex", "RefinementPanel_ToolPart_Cat_Refinement", "RefinementPanel_ToolPart_Tooltip_AccuracyIndex")]
	[WebBrowsable(true)]
	public int AccuracyIndex
	{
		get
		{
			return _AccuracyIndex;
		}
		set
		{
			if (value < 0)
			{
				throw new WebPartPageUserException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars)));
			}
			if (value > 500)
			{
				_AccuracyIndex = 500;
			}
			else
			{
				_AccuracyIndex = value;
			}
			_ForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RefinementPanel_ToolPart_Prop_DispCat", "RefinementPanel_ToolPart_Cat_Refinement", "RefinementPanel_ToolPart_Tooltip_DispCat")]
	[WebBrowsable(true)]
	public int DisplayedCategories
	{
		get
		{
			return _DisplayedCategories;
		}
		set
		{
			if (value < 0)
			{
				throw new WebPartPageUserException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars)));
			}
			if (value > 50)
			{
				_DisplayedCategories = 50;
			}
			else
			{
				_DisplayedCategories = value;
			}
			_ForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RefinementPanel_ToolPart_Prop_NumCharsDisp", "RefinementPanel_ToolPart_Cat_Refinement", "RefinementPanel_ToolPart_Tooltip_NumCharsDisp")]
	[WebBrowsable(true)]
	public int NumberOfCharsToDisplay
	{
		get
		{
			return _NumberOfCharsToDisplay;
		}
		set
		{
			if (value < 0)
			{
				throw new WebPartPageUserException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchBox_ErrorChars)));
			}
			if (value > 50)
			{
				_NumberOfCharsToDisplay = 300;
			}
			else
			{
				_NumberOfCharsToDisplay = value;
			}
			_ForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("RefinementPanel_ToolPart_Prop_UseDefaultConfig", "RefinementPanel_ToolPart_Cat_Refinement", "RefinementPanel_ToolPart_Tooltip_UseDefaultConfig")]
	[WebBrowsable(true)]
	public bool UseDefaultConfiguration
	{
		get
		{
			return _UseDefaultConfiguration;
		}
		set
		{
			_UseDefaultConfiguration = value;
			_ForceOnInit = true;
		}
	}

	[Personalizable(PersonalizationScope.Shared)]
	[Resources("SearchResults_ShowMessages", "", "SearchResults_ShowMessages_ToolTip")]
	[WebBrowsable(true)]
	public bool ShowMessages
	{
		get
		{
			return _ShowMessages;
		}
		set
		{
			_ShowMessages = value;
			_ForceOnInit = true;
		}
	}

	public RefinementWebPart()
	{
		AllowConnect = false;
		Array.Resize(ref _assemblyReferences, _assemblyReferences.Length + 2);
		_assemblyReferences[_assemblyReferences.Length - 2] = "<%@ Register TagPrefix=\"SearchWC\" Namespace=\"Microsoft.Office.Server.Search.WebControls\" Assembly=\"Microsoft.Office.Server.Search, Version=16.0.0.0, Culture=neutral, PublicKeyToken=71e9bce111e9429c\" %>";
		_QueryError = Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.CreateQueryUIErrorObject() as Microsoft.Office.Server.Search.WebControls.QueryUIError;
	}

	public virtual string GetDefaultConfiguration(Location location)
	{
		if (location == null || location.Config.Type != LocationType.FASTSearch)
		{
			return Microsoft.Office.Server.Search.WebControls.RefinementUtility.DefaultSharePointConfiguration;
		}
		return Microsoft.Office.Server.Search.WebControls.RefinementUtility.DefaultFASTConfiguration;
	}

	public override string LoadResource(string strId)
	{
		string stringByStringId = Microsoft.Office.Server.Search.StringResourceManager.GetStringByStringId(strId);
		if (stringByStringId != null)
		{
			return stringByStringId;
		}
		return base.LoadResource(strId);
	}

	public override ToolPart[] GetToolParts()
	{
		ToolPart[] toolParts = base.GetToolParts();
		if (toolParts != null && toolParts.Length == 3)
		{
			ToolPart toolPart = toolParts[2];
			toolParts[2] = toolParts[1];
			toolParts[1] = toolParts[0];
			toolParts[0] = toolPart;
		}
		else
		{
			ULS.SendTraceTag(1684943222u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "Refinement webpart doesn't have the expected number (3) of toolpart.");
		}
		return toolParts;
	}

	protected bool IsMorePanelAsyncPostBack()
	{
		if (_IsMorePanelAsyncPostBackInitialized)
		{
			return _IsMorePanelAsyncPostBack;
		}
		_IsMorePanelAsyncPostBackInitialized = true;
		ScriptManager current = ScriptManager.GetCurrent(Page);
		if (current == null)
		{
			ULS.SendTraceTag(1684943223u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "page.ScriptManager is null.");
			_IsMorePanelAsyncPostBack = false;
			return _IsMorePanelAsyncPostBack;
		}
		if (!current.IsInAsyncPostBack)
		{
			ULS.SendTraceTag(1684943224u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "not in async post back.");
			_IsMorePanelAsyncPostBack = false;
			return _IsMorePanelAsyncPostBack;
		}
		_IsMorePanelAsyncPostBack = true;
		return _IsMorePanelAsyncPostBack;
	}

	protected override void OnInit(EventArgs e)
	{
		string name = Title + " OnInit";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				_ForceOnInit = false;
				if (UseDefaultConfiguration || string.IsNullOrEmpty(Xsl))
				{
					Xsl = Microsoft.Office.Server.Search.WebControls.RefinementUtility.DefaultXsl;
				}
				if (UseDefaultConfiguration || string.IsNullOrEmpty(FilterCategoriesDefinition))
				{
					FilterCategoriesDefinition = GetDefaultConfiguration(null);
				}
				base.SampleData = Microsoft.Office.Server.Search.WebControls.RefinementUtility.SampleData;
				_Qdra = SharedQueryManager.GetInstance(Page, QueryNumber).QueryManager;
				if (!_HasValidFilterConfigXml)
				{
					ULS.SendTraceTag(1684943225u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "The refinement filter configuration XML is invalid.");
					base.OnInit(e);
					return;
				}
				_RefinementManager = RefinementManager.GetInstance(Page, QueryNumber);
				_RefinementManager.ParentWebPart = this;
				_RefinementManager.QueryNumber = QueryNumber;
				_RefinementManager.NumberOfCharsToDisplay = NumberOfCharsToDisplay;
				_RefinementManager.DisplayedCategories = DisplayedCategories;
				_RefinementManager.AccuracyIndex = AccuracyIndex;
				_RefinementManager.UseDefaultConfiguration = UseDefaultConfiguration;
				_RefinementManager.FilterCategories = FilterCategoriesDefinition;
				base.OnInit(e);
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "Refinement::OnInit", DateTime.Now - now);
			}
		}
	}

	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		try
		{
			argList.SetParameter("RefinementPanelCaption", string.Empty, string.IsNullOrEmpty(RefinementPanelCaption) ? string.Empty : RefinementPanelCaption);
			argList.SetParameter("TagsCategoryId", string.Empty, "Metadata" + '_' + "Tags");
			argList.SetParameter("MetadataServiceUrl", string.Empty, SPContext.Current.Web.Url + "/_vti_bin/TaxonomyInternalService.json");
			argList.SetParameter("MoreLinkPanelIDSuffix", string.Empty, "MoreLinkPanel_9D80D80E-97A5-4057-99C5-CC1AB0E18984");
			argList.SetParameter("IsUIRightToLeft", string.Empty, SPContext.Current.Web.RegionalSettings.IsUIRightToLeft.ToString(CultureInfo.InvariantCulture).ToLowerInvariant());
			argList.SetParameter("ApplyButtonText", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_MoreControlApplyButton_Text));
			argList.SetParameter("QueryId", string.Empty, QueryNumber.ToString());
			argList.SetParameter("IdPrefix", string.Empty, "REF_" + QueryInfo.NormalizeWebPartIdForScript(ID) + "_");
			argList.SetParameter("IsDesignMode", string.Empty, base.DesignMode ? "True" : "False");
			argList.SetParameter("RefineByHeading", string.Empty, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_RefineByHeading));
			if (CultureInfo.CurrentUICulture != null && CultureInfo.CurrentUICulture.TextInfo != null && CultureInfo.CurrentUICulture.TextInfo.IsRightToLeft)
			{
				argList.SetParameter("IsRTL", string.Empty, "True");
			}
			else
			{
				argList.SetParameter("IsRTL", string.Empty, "False");
			}
			CultureInfo cultureInfo = CultureInfo.CurrentCulture;
			if (Page.Request.UserLanguages != null && Page.Request.UserLanguages.Length > 0)
			{
				try
				{
					cultureInfo = new CultureInfo(Page.Request.UserLanguages[0]);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1684943226u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "TaxonomyFilterGenerator: Ignoring exception in CultureInfo ctor and using the language of the thread instead.: {0}", ex.ToString());
				}
			}
			argList.SetParameter("CurrentLcid", string.Empty, cultureInfo.LCID);
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
			if (ex2.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex2.ToString());
			}
		}
		catch (Exception ex3)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex3, ShowMessages));
		}
	}

	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		try
		{
			if (!_HasValidFilterConfigXml)
			{
				return null;
			}
			if (NumberOfCharsToDisplay <= 0)
			{
				string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_InvalidNumberOfCharsToDisplay_Error);
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, text);
				ULS.SendTraceTag(1684943408u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, text);
				return null;
			}
			if (DisplayedCategories <= 0)
			{
				string text2 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_InvalidDisplayedCategories_Error);
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, text2);
				ULS.SendTraceTag(1684943409u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.High, text2);
				return null;
			}
			XmlDocument xmlDocument = _RefinementManager.GetRefinementXml();
			if (xmlDocument == null || !xmlDocument.HasChildNodes || !xmlDocument.FirstChild.HasChildNodes)
			{
				xmlDocument = NoResultRefinementXml();
			}
			if (!IsValidXml(xmlDocument, Microsoft.Office.Server.Search.WebControls.RefinementUtility.FiltersXmlXsd, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_ValidatingFilterResultXML)))
			{
				return null;
			}
			return xmlDocument.CreateNavigator();
		}
		catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, ShowMessages));
			if (ex.InnerException != null)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
		}
		return null;
	}

	protected override void OnLoad(EventArgs e)
	{
		_ForceOnInit = false;
		base.OnLoad(e);
		if (!SearchHelper.IsSearchSKU)
		{
			CssRegistration.Register("WebTaggingUI.css");
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		string name = Title + " OnPreRender";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			base.OnPreRender(e);
			if (!SearchHelper.IsSearchSKU)
			{
				ScriptLink.RegisterScriptAfterUI(Page, "ScriptResources.resx", localizable: false, defer: true);
				ScriptLink.RegisterOnDemand(Page, "SP.js", localizable: false);
				ScriptLink.RegisterOnDemand(Page, "SP.UI.Rte.js", localizable: false);
				ScriptLink.RegisterOnDemand(Page, "ScriptForWebTaggingUI.js", localizable: false);
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "Refinement::OnPreRender", DateTime.Now - now);
			}
		}
	}

	protected override void CreateChildControls()
	{
		string name = Title + " CreateChildControls";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			base.CreateChildControls();
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "Refinement::CreateChildControls", DateTime.Now - now);
			}
		}
	}

	protected override void RenderWebPart(HtmlTextWriter output)
	{
		string name = Title + " RenderWebPart";
		string text = "ms-searchref-main";
		using (new SPMonitoredScope(name))
		{
			DateTime now = DateTime.Now;
			try
			{
				if (_ForceOnInit && !_QueryError.HasError)
				{
					output.Write("<span class=ms-descriptiontext>" + Microsoft.Office.Server.Search.WebControls.WebPartPlatform.Current.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResults_RefreshPageToSeeChanges_Text)) + "</span>");
					return;
				}
				if (!ShowMessages && !_ForceOnInit)
				{
					output.Write("<div id=\"SRCHREF\" class=\"srch-WPBody " + text + "\" accesskey=\"W\" >");
					base.RenderWebPart(output);
					output.Write("</div>");
					return;
				}
				if (_QueryError.HasError && _QueryError.IsFatal)
				{
					output.Write("<div id=\"SRCHREF_Error_" + ID + "\" >");
					output.Write(_QueryError.ToHtmlString());
					output.Write("</div>");
					return;
				}
				output.Write("<div id=\"SRCHREF\" class=\"srch-WPBody " + text + "\" >");
				output.Write(_QueryError.ToHtmlString());
				base.RenderWebPart(output);
				output.Write("</div>");
			}
			catch (Microsoft.Office.Server.Search.WebControls.SrhdcException ex)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex, ShowMessages));
				if (ex.InnerException != null)
				{
					_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Info, ex.ToString());
				}
			}
			catch (Exception ex2)
			{
				_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, Microsoft.Office.Server.Search.WebControls.QueryUIError.GetErrorMessageOrRedirectToErrorPage(ex2, ShowMessages));
			}
			if (_Qdra != null)
			{
				_Qdra.TraceLog.Report(this, "Refinement::Render", DateTime.Now - now);
			}
		}
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}

	private bool IsValidXml(string xmlString, string xsd, string message)
	{
		if (string.IsNullOrEmpty(xmlString) || string.IsNullOrEmpty(xsd) || string.IsNullOrEmpty(message))
		{
			ULS.SendTraceTag(1684943410u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Invalid input parameters when calling IsValidXml()");
			return false;
		}
		try
		{
			XmlDocument xmlDocument = new XmlDocument();
			XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
			xmlReaderSettings.CloseInput = true;
			xmlReaderSettings.XmlResolver = null;
			XmlReaderSettings settings = xmlReaderSettings;
			using (XmlReader reader = XmlReader.Create(new StringReader(xmlString), settings))
			{
				xmlDocument.Load(reader);
			}
			return IsValidXml(xmlDocument, xsd, message);
		}
		catch (XmlException ex)
		{
			ULS.SendTraceTag(1684943411u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Error loading the refinement configuration XML: {0}", ex.Message);
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, message + ": " + ex.Message);
			return false;
		}
	}

	private bool IsValidXml(XmlDocument xmlDoc, string xsd, string message)
	{
		if (xmlDoc == null || string.IsNullOrEmpty(xsd) || string.IsNullOrEmpty(message))
		{
			ULS.SendTraceTag(1684943412u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Unexpected, "Invalid input parameters when calling IsValidXml()");
			return false;
		}
		bool result = true;
		XmlReader reader = XmlReader.Create(new StringReader(xsd));
		XmlSchema schema = XmlSchema.Read(reader, null);
		try
		{
			xmlDoc.Schemas.Add(schema);
			xmlDoc.Validate(null);
		}
		catch (XmlSchemaValidationException ex)
		{
			ULS.SendTraceTag(1684943413u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Medium, "({0}) XML validation failed: {1}", message, ex.Message);
			_QueryError.AddMessage(Microsoft.Office.Server.Search.WebControls.ErrorLevel.Fatal, message + ": " + ex.Message);
			result = false;
		}
		return result;
	}

	private XmlDocument NoResultRefinementXml()
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("FilterPanel");
		XmlElement xmlElement2 = xmlDocument.CreateElement("FilterCategory");
		xmlElement2.SetAttribute("Id", "Message");
		xmlElement2.SetAttribute("ConfigId", "Message");
		xmlElement2.SetAttribute("Type", "Message");
		xmlElement2.SetAttribute("DisplayName", string.Empty);
		xmlElement2.SetAttribute("ManagedProperty", string.Empty);
		XmlElement xmlElement3 = xmlDocument.CreateElement("Filters");
		XmlElement xmlElement4 = xmlDocument.CreateElement("Filter");
		XmlElement xmlElement5 = xmlDocument.CreateElement("Value");
		xmlElement5.InnerText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.RefinementPanel_NoFiltersMsg_Text);
		XmlElement newChild = xmlDocument.CreateElement("Url");
		XmlElement xmlElement6 = xmlDocument.CreateElement("Selection");
		xmlElement6.InnerText = "Selected";
		xmlElement4.AppendChild(xmlElement5);
		xmlElement4.AppendChild(newChild);
		xmlElement4.AppendChild(xmlElement6);
		xmlElement3.AppendChild(xmlElement4);
		xmlElement2.AppendChild(xmlElement3);
		xmlElement.AppendChild(xmlElement2);
		xmlDocument.AppendChild(xmlElement);
		return xmlDocument;
	}
}
