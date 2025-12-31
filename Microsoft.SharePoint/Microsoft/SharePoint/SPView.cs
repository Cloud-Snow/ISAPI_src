using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Xml;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a view of the data that is contained in a list on a SharePoint site. </summary>
[ClientCallableType(Name = "View", ServerTypeId = "{2399F45D-1784-4965-9A5F-A3415790A0D0}", FactoryType = typeof(SPObjectFactory), ObjectUrlPathPropertyName = "Microsoft.SharePoint.SPObjectUrlPath.GetUrlPath", EntityKeyPropertyNames = "ID", PatchUpdateMethodClientName = "Update", PutUpdateMethodClientName = "Update", DeleteMethodClientName = "DeleteObject", ObjectIdentityPropertyName = "CanonicalId", SampleUrl = "{apiroot}/web/lists({listid})/Views({viewid})")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPView
{
	private readonly SPViewCollection m_Views;

	private readonly object[,] m_arrViewSchema;

	private readonly int m_Index;

	private XmlDocument m_xdView;

	private bool m_bFullBlownXmlDoc;

	private bool m_isXslView;

	private bool m_isGroupRender;

	private bool m_bExistsInDatabase;

	private Hashtable m_aggrDict;

	private SPUserResource m_titleResource;

	private bool m_bTitleDirty;

	private IView m_iviewFinder;

	private bool? m_isGroupByView;

	private bool? _evaluatedViewDataForTimeline;

	private bool? _evaluatedViewDataForStrikethroughOnCompleted;

	private bool m_isListView = true;

	private bool? _vanillaUser = null;

	private string _baseViewID;

	private string _overrideSelectCommand;

	private string _listViewXml;

	/// <summary>Gets the parent view collection for the view.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewCollection" /> object that represents the parent view collection.</returns>
	public SPViewCollection Views => m_Views;

	/// <summary>Gets the parent list for the view. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	public SPList ParentList => m_Views.List;

	/// <summary>Gets the view fields that are used in the view. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewFieldCollection" /> object that represents the view fields.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public SPViewFieldCollection ViewFields
	{
		get
		{
			if (m_xdView != null && m_bFullBlownXmlDoc)
			{
				return new SPViewFieldCollection(this, Node);
			}
			return new SPViewFieldCollection(this, GetInnerXmlForNode("ViewFields"));
		}
	}

	internal IView FinderView
	{
		get
		{
			if (m_iviewFinder == null)
			{
				SPList parentList = ParentList;
				if (parentList != null && parentList.HasExternalDataSource)
				{
					XmlNode nodeFromXmlDom = GetNodeFromXmlDom("Method");
					SPListDataSource dataSource = parentList.DataSource;
					IMethodInstance methodInstance = dataSource.DetermineFinderByMethodXml(nodeFromXmlDom);
					m_iviewFinder = dataSource.Entity.GetFinderView(methodInstance.Name);
				}
			}
			return m_iviewFinder;
		}
	}

	internal string InternalName
	{
		get
		{
			return GetAttributeValue("Name");
		}
		set
		{
			SetAttributeValue("Name", value);
		}
	}

	internal bool ExistsInDatabase
	{
		get
		{
			return m_bExistsInDatabase;
		}
		set
		{
			m_bExistsInDatabase = value;
		}
	}

	/// <summary>Gets the level of publication for documents that are displayed in the view.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFileLevel" /> value that indicates the level of publication.</returns>
	public SPFileLevel Level
	{
		get
		{
			string attributeValue = GetAttributeValue("Level");
			if (attributeValue != null)
			{
				return (SPFileLevel)Convert.ToByte(attributeValue, 10);
			}
			return SPFileLevel.Published;
		}
	}

	internal uint Flags
	{
		get
		{
			if (m_arrViewSchema != null)
			{
				return (uint)m_arrViewSchema[2, m_Index];
			}
			return 0u;
		}
	}

	/// <summary>Gets the GUID that identifies the view. </summary>
	/// <returns>A System.Guid structure that identifies the view.</returns>
	[ClientCallable(Name = "Id")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	public Guid ID
	{
		get
		{
			if (!m_bExistsInDatabase)
			{
				return Guid.Empty;
			}
			return new Guid(InternalName);
		}
	}

	internal string CanonicalId => SPObjectFactory.GetViewCanonicalId(this);

	/// <summary>Gets or sets the display name for the view. </summary>
	/// <returns>A string that contains the display name.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxLength, Value = 255)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string Title
	{
		get
		{
			string text = null;
			if (PersonalView || CultureInfo.CurrentUICulture.LCID == m_Views.List.Lists.Web.UICulture.LCID || TitleResource == null)
			{
				text = GetAttributeValue("DisplayName");
				if (!string.IsNullOrEmpty(text) && text.StartsWith("$Resources", StringComparison.Ordinal))
				{
					text = SPUtility.GetLocalizedString(text, "core", (uint)CultureInfo.CurrentUICulture.LCID);
				}
			}
			else
			{
				text = TitleResource.Value;
			}
			return text;
		}
		set
		{
			if (!SPUtility.StsCompareStrings(Title, value))
			{
				if (!PersonalView && TitleResource != null)
				{
					TitleResource.Value = value;
				}
				if (PersonalView || CultureInfo.CurrentUICulture.LCID == m_Views.List.Lists.Web.UICulture.LCID)
				{
					SetAttributeValue("DisplayName", value);
					m_bTitleDirty = true;
				}
			}
		}
	}

	public SPUserResource TitleResource
	{
		get
		{
			if (m_titleResource == null && !string.IsNullOrEmpty(InternalName))
			{
				SPWeb web = m_Views.List.Lists.Web;
				m_titleResource = m_Views.List.UserResources["_ViewTitle" + InternalName];
				if (m_titleResource == null)
				{
					string text = GetAttributeValue("DisplayName");
					string text2 = null;
					if (!string.IsNullOrEmpty(text))
					{
						text2 = text;
						if (text.StartsWith("$Resources", StringComparison.Ordinal))
						{
							text = SPUtility.GetLocalizedString(text2, "core", web.Language);
						}
						m_titleResource = new SPUserResource("_ViewTitle" + InternalName, text, SPResourceType.SingleLine, m_Views.List, text2, web.UICulture);
					}
				}
			}
			return m_titleResource;
		}
	}

	/// <summary>Gets the type of the view. </summary>
	/// <returns>A string that specifies an <see cref="T:Microsoft.SharePoint.SPViewCollection.SPViewType" /> value.</returns>
	[ClientCallable(Name = "ViewType")]
	[ClientCallableConstraint(FixedId = "a", Type = ClientCallableConstraintType.RegularExpression, Value = "HTML|GRID|CALENDAR|RECURRENCE|CHART|GANTT")]
	public string Type => GetAttributeValue("Type");

	private SPViewCollection.SPViewType InternalType
	{
		get
		{
			return SPViewCollection.StringToSPViewType(Type);
		}
		set
		{
			SetAttributeValue("Type", SPViewCollection.SPViewTypeToString(value));
		}
	}

	[ClientCallableConstraint(FixedId = "validUrl", Type = ClientCallableConstraintType.Custom, Value = "It MUST be a server-relative URL or an absolute URL.")]
	[ClientCallable]
	public string ImageUrl => GetAttributeValue("ImageUrl");

	/// <summary>Gets the Content Approval type for the view. </summary>
	/// <returns>A string that indicates the Content Approval type, which can be one of the following values:HideUnapproved -- Unapproved draft items are hidden from users who only have permission to read items.Contributor -- Pending and rejected items for the current user are displayed.Moderator -- Pending and rejected items for all users are displayed to users who have managed list permissions.</returns>
	[ClientCallableConstraint(FixedId = "valid", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or conform to ViewModerationType as specified in [MS-WSSCAML].")]
	[ClientCallable]
	public string ModerationType => GetAttributeValue("ModerationType");

	/// <summary>Gets the site-relative URL of the page that contains the view. </summary>
	/// <returns>A string that contains the site-relative URL.</returns>
	public string Url
	{
		get
		{
			if (!m_bExistsInDatabase)
			{
				return null;
			}
			return SPUtility.ConvertToServiceRelUrl(GetAttributeValue("Url"), ParentList.ParentWebUrl);
		}
	}

	/// <summary>Gets the server-relative URL of the view page.</summary>
	/// <returns>A string that contains the URL.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.ServerRelativeUrl)]
	[ClientCallable]
	public string ServerRelativeUrl => GetAttributeValue("Url");

	/// <summary>Gets or sets a Boolean value that specifies whether the view is hidden. </summary>
	/// <returns>true if the view is hidden; otherwise, false.</returns>
	[ClientCallable]
	public bool Hidden
	{
		get
		{
			return GetBooleanAttributeValue("Hidden");
		}
		set
		{
			SetBooleanAttributeValue("Hidden", value);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the view is read-only. </summary>
	/// <returns>true if the view is read-only; otherwise, false.</returns>
	[ClientCallable]
	public bool ReadOnlyView => GetBooleanAttributeValue("ReadOnly");

	internal bool IsXslView
	{
		get
		{
			return m_isXslView;
		}
		set
		{
			m_isXslView = value;
		}
	}

	internal bool IsGroupRender
	{
		get
		{
			return m_isGroupRender;
		}
		set
		{
			m_isGroupRender = value;
		}
	}

	internal bool IsGroupByView
	{
		get
		{
			if (m_isGroupByView.HasValue)
			{
				return m_isGroupByView.Value;
			}
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(ListViewXml)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			m_isGroupByView = false;
			XmlNode xmlNode = xmlDocument.SelectSingleNode("descendant::Query");
			if (xmlNode != null)
			{
				XmlNode xmlNode2 = xmlNode.SelectSingleNode("GroupBy");
				if (xmlNode2 != null)
				{
					m_isGroupByView = true;
				}
			}
			return m_isGroupByView.Value;
		}
	}

	[ClientCallable]
	public bool RequiresClientIntegration => GetBooleanAttributeValue("RequiresClientIntegration");

	/// <summary>Gets a Boolean value that indicates whether the view was modified in an HTML editor. </summary>
	/// <returns>true if the view was modified in an HTML editor; otherwise, false.</returns>
	[ClientCallable]
	public bool EditorModified
	{
		get
		{
			return GetBooleanAttributeValue("FPModified");
		}
		set
		{
			SetBooleanAttributeValue("FPModified", value);
		}
	}

	public bool TabularView
	{
		get
		{
			string attributeValue = GetAttributeValue("TabularView");
			if (attributeValue != null && string.Compare(attributeValue, "FALSE", StringComparison.OrdinalIgnoreCase) == 0)
			{
				return false;
			}
			return true;
		}
		set
		{
			if (ParentList != null)
			{
				SPListTemplateType baseTemplate = ParentList.BaseTemplate;
				switch (baseTemplate)
				{
				case SPListTemplateType.PictureLibrary:
					if (SPUtility.ContextCompatibilityLevel < 15)
					{
						return;
					}
					break;
				case SPListTemplateType.Survey:
					return;
				}
				if (baseTemplate == SPListTemplateType.UserInformation)
				{
					return;
				}
			}
			SetBooleanAttributeValue("TabularView", value);
		}
	}

	internal bool ViewStyleSupportsCbx
	{
		get
		{
			if (StyleID == null)
			{
				return true;
			}
			if (int.Parse(StyleID, CultureInfo.InvariantCulture) == 17)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the view is threaded. </summary>
	/// <returns>true if the view is threaded; otherwise, false.</returns>
	[ClientCallable]
	public bool Threaded => GetBooleanAttributeValue("Threaded");

	/// <summary>Gets or sets the recursive scope for the view of a document library.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPViewScope" /> value that specifies the scope.</returns>
	[ClientCallable]
	public SPViewScope Scope
	{
		get
		{
			string attributeValue = GetAttributeValue("Scope");
			return ConvertStringToViewScope(attributeValue);
		}
		set
		{
			SetAttributeValue("Scope", value switch
			{
				SPViewScope.Default => "", 
				SPViewScope.Recursive => "Recursive", 
				SPViewScope.RecursiveAll => "RecursiveAll", 
				SPViewScope.FilesOnly => "FilesOnly", 
				_ => throw new ArgumentException(), 
			});
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the root folder is returned in the list view.</summary>
	/// <returns>true to return the root folder in the view; otherwise, false.</returns>
	[ClientCallable]
	public bool IncludeRootFolder
	{
		get
		{
			return GetBooleanAttributeValue("IncludeRootFolder");
		}
		set
		{
			SetBooleanAttributeValue("IncludeRootFolder", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the view is the default view. </summary>
	/// <returns>true if the view is the default view; otherwise, false.</returns>
	[ClientCallable]
	public bool DefaultView
	{
		get
		{
			return GetBooleanAttributeValue("DefaultView");
		}
		set
		{
			SetBooleanAttributeValue("DefaultView", value);
		}
	}

	internal bool CanHaveServerControl
	{
		get
		{
			return GetBooleanAttributeValue("CanHaveServerControl");
		}
		set
		{
			SetBooleanAttributeValue("CanHaveServerControl", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the view applies to a mobile device.</summary>
	/// <returns>true if the view applies to a mobile device; otherwise, false.</returns>
	[ClientCallable]
	public bool MobileView
	{
		get
		{
			return GetBooleanAttributeValue("MobileView");
		}
		set
		{
			if ((Type != "HTML" && Type != "CALENDAR" && Type != "RECURRENCE") || PersonalView)
			{
				throw new SPException(SPResource.GetString("MobileViewCannotBeEnabled"));
			}
			SetBooleanAttributeValue("MobileView", value);
			if (!value)
			{
				SetBooleanAttributeValue("MobileDefaultView", attrValue: false);
			}
		}
	}

	public Uri MobileUrl
	{
		get
		{
			string text = GetAttributeValue("MobileUrl");
			if (string.IsNullOrEmpty(text))
			{
				text = ((!(Type.ToUpper(CultureInfo.InvariantCulture) == "CALENDAR")) ? (SPMobileUtility.GetAppRootDirName() + SPMobileUtility.GetViewFileNameForVersion(SPUtility.ContextCompatibilityLevel)) : (SPMobileUtility.GetAppRootDirName() + "viewdaily.aspx"));
			}
			if (SPUtility.StsStartsWith(text, "/"))
			{
				text = text.Substring(1);
			}
			return new Uri(text, UriKind.Relative);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the view is the default view for a mobile device.</summary>
	/// <returns>true if the view is the default view for a mobile device; otherwise, false.</returns>
	[ClientCallable]
	public bool MobileDefaultView
	{
		get
		{
			return GetBooleanAttributeValue("MobileDefaultView");
		}
		set
		{
			if ((Type != "HTML" && Type != "CALENDAR" && Type != "RECURRENCE") || PersonalView)
			{
				throw new SPException(SPResource.GetString("MobileViewCannotBeEnabled"));
			}
			SetBooleanAttributeValue("MobileDefaultView", value);
			if (value)
			{
				SetBooleanAttributeValue("MobileView", attrValue: true);
			}
		}
	}

	/// <summary>Gets or sets the ID of the content type with which the view is associated so that the view is available only on folders of this content type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> object that represents ID of the content type with which the view is associated.</returns>
	[ClientCallable]
	public SPContentTypeId ContentTypeId
	{
		get
		{
			string attributeValue = GetAttributeValue("ContentTypeID");
			if (attributeValue == null)
			{
				return SPBuiltInContentTypeId.System;
			}
			return new SPContentTypeId(attributeValue);
		}
		set
		{
			SetAttributeValue("ContentTypeID", value.ToString());
		}
	}

	internal bool AllowedInRootOfList
	{
		get
		{
			SPContentTypeId contentTypeId = ContentTypeId;
			if (!contentTypeId.Equals(SPBuiltInContentTypeId.System))
			{
				return contentTypeId.Equals(SPBuiltInContentTypeId.RootOfList);
			}
			return true;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the view is the default view for the associated content type.   </summary>
	/// <returns>true if the view is the default view; otherwise, false.</returns>
	[ClientCallable]
	public bool DefaultViewForContentType
	{
		get
		{
			return GetBooleanAttributeValue("DefaultViewForContentType");
		}
		set
		{
			SetBooleanAttributeValue("DefaultViewForContentType", value);
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the view is personalized. </summary>
	/// <returns>true if the view is personalized; otherwise, false.</returns>
	[ClientCallable]
	public bool PersonalView => GetBooleanAttributeValue("Personal");

	/// <summary>Gets a Boolean value that specifies whether the view supports recurrence rowsets. </summary>
	/// <returns>true if the view supports recurrence; otherwise, false.</returns>
	public bool RecurrenceRowset => GetBooleanAttributeValue("RecurrenceRowset");

	/// <summary>Gets a Boolean value that indicates whether users can reorder items through the user interface. </summary>
	/// <returns>true if items can be reordered; otherwise, false.</returns>
	[ClientCallable]
	public bool OrderedView => GetBooleanAttributeValue("OrderedView");

	/// <summary>Gets or sets a string that contains the query for the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the Where clause for the query.</returns>
	[ClientCallable(Name = "ViewQuery")]
	[ClientCallableConstraint(FixedId = "SPViewViewQuery", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null, or be a valid XML fragment that conforms to CamlQueryRoot as specified in [MS-WSSCAML].")]
	public string Query
	{
		get
		{
			return GetInnerXmlForNode("Query");
		}
		set
		{
			SetInnerXmlForNode("Query", value);
		}
	}

	[ClientCallableConstraint(FixedId = "validxml", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null, or be a valid XML Document according to [XML] where the root XML element conforms to a Method Xml Fragment as specified in [MS-WSSCAP].")]
	[ClientCallable]
	public string Method
	{
		get
		{
			return GetOuterXmlForNode("Method");
		}
		set
		{
			SetMethod(value);
		}
	}

	internal byte[] AllUsersProperties
	{
		get
		{
			if (m_arrViewSchema != null)
			{
				return (byte[])m_arrViewSchema[21, m_Index];
			}
			return null;
		}
	}

	internal byte[] PerUserProperties
	{
		get
		{
			if (m_arrViewSchema != null)
			{
				return (byte[])m_arrViewSchema[20, m_Index];
			}
			return null;
		}
	}

	internal string WebPartIdProperty
	{
		get
		{
			string attributeValue = GetAttributeValue("WebPartIdProperty");
			if (!string.IsNullOrEmpty(attributeValue))
			{
				return attributeValue;
			}
			if (m_arrViewSchema != null)
			{
				return (string)m_arrViewSchema[23, m_Index];
			}
			return null;
		}
		set
		{
			SetAttributeValue("WebPartIdProperty", value);
		}
	}

	internal byte[] PartCache
	{
		get
		{
			if (m_arrViewSchema != null)
			{
				return (byte[])m_arrViewSchema[22, m_Index];
			}
			return null;
		}
	}

	[ClientCallable(Name = "ViewProjectedFields")]
	[ClientCallableConstraint(FixedId = "SPViewProjectedFields", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or be an XML fragment that conforms to ProjectedFieldsDefinition as specified in [MS-WSSCAML].")]
	public string ProjectedFields
	{
		get
		{
			return GetInnerXmlForNode("ProjectedFields");
		}
		set
		{
			SetInnerXmlForNode("ProjectedFields", value);
		}
	}

	[ClientCallable(Name = "ViewJoins")]
	[ClientCallableConstraint(FixedId = "SPViewViewJoins", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or be an XML fragment that conforms to ListJoinsDefinition as specified in [MS-WSSCAML].")]
	public string Joins
	{
		get
		{
			return GetInnerXmlForNode("Joins");
		}
		set
		{
			SetInnerXmlForNode("Joins", value);
		}
	}

	public string CalendarSettings
	{
		get
		{
			return GetInnerXmlForNode("CalendarSettings");
		}
		set
		{
			SetInnerXmlForNode("CalendarSettings", value);
		}
	}

	/// <summary>Gets or sets the limit for the number of items that are returned in the view query per page.</summary>
	/// <returns>An unsigned 32-bit integer that indicates the row limit.</returns>
	[ClientCallableConstraint(Type = ClientCallableConstraintType.MaxValue, Value = 2147483647u)]
	[ClientCallableProperty(RESTfulPropertyType = typeof(int))]
	public uint RowLimit
	{
		get
		{
			string innerXmlForNode = GetInnerXmlForNode("RowLimit");
			if (innerXmlForNode == null || string.Empty == innerXmlForNode)
			{
				return 30u;
			}
			return Convert.ToUInt32(innerXmlForNode);
		}
		set
		{
			if (value > int.MaxValue)
			{
				SetInnerXmlForNode("RowLimit", "2147483647");
			}
			else
			{
				SetInnerXmlForNode("RowLimit", Convert.ToString(value));
			}
		}
	}

	public uint MobileItemLimit
	{
		get
		{
			XmlNode node = GetNode("Mobile");
			string value = ((node == null) ? string.Empty : SPGlobal.GetNamedStringItem(node, "MobileItemLimit"));
			if (string.IsNullOrEmpty(value))
			{
				return 3u;
			}
			return Convert.ToUInt32(value, CultureInfo.InvariantCulture);
		}
		set
		{
			XmlNode xmlNode = GetNodeFromXmlDom("Mobile");
			if (xmlNode == null)
			{
				xmlNode = SPGlobal.CreateNodeAndSetInnerXml(m_xdView, "Mobile", string.Empty);
				Node.AppendChild(xmlNode);
			}
			if (value > int.MaxValue)
			{
				SPGlobal.SetNamedStringItem(m_xdView, xmlNode, "MobileItemLimit", "2147483647");
			}
			else
			{
				SPGlobal.SetNamedStringItem(m_xdView, xmlNode, "MobileItemLimit", Convert.ToString(value, CultureInfo.InvariantCulture));
			}
		}
	}

	public string MobileSimpleViewField
	{
		get
		{
			XmlNode node = GetNode("Mobile");
			if (node != null)
			{
				return SPGlobal.GetNamedStringItem(node, "MobileSimpleViewField");
			}
			return string.Empty;
		}
		set
		{
			XmlNode xmlNode = GetNodeFromXmlDom("Mobile");
			if (xmlNode == null)
			{
				xmlNode = SPGlobal.CreateNodeAndSetInnerXml(m_xdView, "Mobile", string.Empty);
				Node.AppendChild(xmlNode);
			}
			SPGlobal.SetNamedStringItem(m_xdView, xmlNode, "MobileSimpleViewField", value);
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the list supports displaying more items page by page. </summary>
	/// <returns>true if the list supports displaying more items page by page; otherwise, false.</returns>
	[ClientCallable]
	public bool Paged
	{
		get
		{
			XmlNode node = GetNode("RowLimit");
			if (node != null)
			{
				return SPGlobal.GetNamedBoolItem(node, "Paged");
			}
			return false;
		}
		set
		{
			XmlNode xmlNode = GetNodeFromXmlDom("RowLimit");
			if (xmlNode == null)
			{
				xmlNode = SPGlobal.CreateNodeAndSetInnerXml(m_xdView, "RowLimit", "2147483647");
				Node.AppendChild(xmlNode);
			}
			SPGlobal.SetNamedBoolItem(m_xdView, xmlNode, "Paged", value);
		}
	}

	/// <summary>Gets or sets alternate rendering when the value set by the <see cref="P:Microsoft.SharePoint.SPView.RowLimit" /> property is exceeded.</summary>
	/// <returns>A string that contains the XML definition for alternate rendering.</returns>
	public string RowLimitExceeded
	{
		get
		{
			return GetInnerXmlForNode("RowLimitExceeded");
		}
		set
		{
			SetInnerXmlForNode("RowLimitExceeded", value);
		}
	}

	/// <summary> An attribute of the view specifying its parameter bindings. Gets or sets these bindings. </summary>
	/// <returns>Returns a <see cref="T:System.String" /> of parameter bindings.</returns>
	public string ParameterBindings
	{
		get
		{
			return GetInnerXmlForNode("ParameterBindings");
		}
		set
		{
			SetInnerXmlForNode("ParameterBindings", value);
		}
	}

	/// <summary> An attribute specifying the XSL file used by the view. Gets or sets the XSL file. </summary>
	/// <returns>Returns a <see cref="T:System.String" /> of the name of an XSL file.</returns>
	public string XslLink
	{
		get
		{
			return GetInnerXmlForNode("XslLink");
		}
		set
		{
			SetInnerXmlForNode("XslLink", value);
		}
	}

	public string Xsl
	{
		get
		{
			return GetInnerXmlForNode("Xsl");
		}
		set
		{
			SetInnerXmlForNode("Xsl", value);
		}
	}

	[ClientCallable]
	public string JSLink
	{
		get
		{
			return GetInnerXmlForNode("JSLink");
		}
		set
		{
			if (m_Views.List == null || !VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.SPX_GU29) || SPWebPartManager.CanUserScript(m_Views.List.ParentWeb))
			{
				SetInnerXmlForNode("JSLink", value);
				return;
			}
			ULS.SendTraceTag(9200711u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "Failed to Set SPView.JSLink for View {0} in List{1} at Web {2}", Title, m_Views.List.Title, m_Views.List.ParentWeb.Url);
		}
	}

	internal string JSLinkInternal
	{
		set
		{
			SetInnerXmlForNode("JSLink", value);
		}
	}

	public string JS
	{
		get
		{
			return GetInnerXmlForNode("JS");
		}
		set
		{
			SetInnerXmlForNode("JS", value);
		}
	}

	/// <summary>Gets or sets the toolbar for the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the toolbar definition.</returns>
	[ClientCallableConstraint(FixedId = "SPViewToolbar", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or be a CAMLViewRoot as specified in [MS-WSSCAML].")]
	[ClientCallable]
	public string Toolbar
	{
		get
		{
			return GetInnerXmlForNode("Toolbar");
		}
		set
		{
			SetInnerXmlForNode("Toolbar", value);
		}
	}

	public string InlineEdit
	{
		get
		{
			return GetInnerXmlForNode("InlineEdit");
		}
		set
		{
			SetInnerXmlForNode("InlineEdit", value);
		}
	}

	/// <summary>Gets the type of toolbar that is used in the view. </summary>
	/// <returns>A string that indicates the toolbar type.</returns>
	public string ToolbarType
	{
		get
		{
			string text = string.Empty;
			if (m_arrViewSchema != null)
			{
				text = (string)m_arrViewSchema[8, m_Index];
			}
			if (string.IsNullOrEmpty(text))
			{
				XmlNode nodeFromXmlDom = GetNodeFromXmlDom("Toolbar");
				if (nodeFromXmlDom == null)
				{
					text = "None";
				}
				else
				{
					text = SPGlobal.GetNamedStringItem(nodeFromXmlDom, "Type");
					if (string.IsNullOrEmpty(text))
					{
						text = "None";
					}
				}
			}
			else if (string.Equals(text, "Standard", StringComparison.OrdinalIgnoreCase))
			{
				XmlNode nodeFromXmlDom2 = GetNodeFromXmlDom("Toolbar");
				if (nodeFromXmlDom2 != null && SPGlobal.GetNamedBoolItem(nodeFromXmlDom2, "ShowAlways"))
				{
					text = "ShowToolbar";
				}
			}
			SPWeb web = ParentList.Lists.Web;
			if (web.UIVersion <= 3 && text == "ShowToolbar")
			{
				text = "Standard";
			}
			return text;
		}
	}

	/// <summary>Gets the name of the predefined toolbar template that is used for the view toolbar.</summary>
	/// <returns>A string that contains the name of the toolbar template.</returns>
	[ClientCallable]
	public string ToolbarTemplateName => GetAttributeValue("ToolbarTemplate");

	internal bool ViewSupportsTimeline
	{
		get
		{
			if (!_evaluatedViewDataForTimeline.HasValue)
			{
				_evaluatedViewDataForTimeline = false;
				if (((ParentList != null) & (ParentList.ParentWeb.UIVersion >= 15)) && ParentList.BaseTemplate == SPListTemplateType.TasksWithTimelineAndHierarchy)
				{
					using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader("<ViewData>" + ViewData + "</ViewData>"));
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					while (xmlTextReader.Read())
					{
						if (string.Compare(xmlTextReader.LocalName, "FieldRef", StringComparison.OrdinalIgnoreCase) == 0)
						{
							string attribute = xmlTextReader.GetAttribute("Type");
							if (!string.IsNullOrEmpty(attribute) && string.Compare(attribute, "TimelineDueDate", StringComparison.OrdinalIgnoreCase) == 0)
							{
								_evaluatedViewDataForTimeline = !string.IsNullOrEmpty(xmlTextReader.GetAttribute("Name"));
								break;
							}
						}
					}
				}
			}
			return _evaluatedViewDataForTimeline.Value;
		}
	}

	internal bool ViewSupportsStrikeThroughOnCompleted
	{
		get
		{
			if (!_evaluatedViewDataForStrikethroughOnCompleted.HasValue)
			{
				_evaluatedViewDataForStrikethroughOnCompleted = false;
				if (((ParentList != null) & (ParentList.ParentWeb.UIVersion >= 15)) && ParentList.BaseTemplate == SPListTemplateType.TasksWithTimelineAndHierarchy)
				{
					using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader("<ViewData>" + ViewData + "</ViewData>"));
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					while (xmlTextReader.Read())
					{
						if (string.Compare(xmlTextReader.LocalName, "FieldRef", StringComparison.OrdinalIgnoreCase) == 0)
						{
							string attribute = xmlTextReader.GetAttribute("Type");
							if (!string.IsNullOrEmpty(attribute) && string.Compare(attribute, "StrikeThroughPercentComplete", StringComparison.OrdinalIgnoreCase) == 0)
							{
								_evaluatedViewDataForStrikethroughOnCompleted = !string.IsNullOrEmpty(xmlTextReader.GetAttribute("Name"));
								break;
							}
						}
					}
				}
			}
			return _evaluatedViewDataForStrikethroughOnCompleted.Value;
		}
	}

	internal bool UseSchemaXmlToolbar => GetBooleanAttributeValue("UseSchemaXmlToolbar");

	internal bool IsListView
	{
		get
		{
			return m_isListView;
		}
		set
		{
			m_isListView = value;
		}
	}

	internal bool IsFreeFormView => GetBooleanAttributeValue("FreeForm");

	/// <summary>Gets or sets definitions for column and row formatting that are used in a datasheet view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the descriptions of column and row formatting.</returns>
	[ClientCallableConstraint(FixedId = "viewformatdefinitions", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or be an XML fragment that conforms to a ViewFormatDefinitions as specified by [MS-WSSCAML].")]
	[ClientCallable]
	public string Formats
	{
		get
		{
			return GetInnerXmlForNode("Formats");
		}
		set
		{
			SetInnerXmlForNode("Formats", value);
		}
	}

	/// <summary>Gets or sets field references for one or more aggregate, or total, columns used in a view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the field references.</returns>
	[ClientCallableConstraint(FixedId = "validcaml", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or be an XML fragment that conforms to the following XML schema, where FieldRefDefinitionAggregation is defined in [MS-WSSCAML]: <xs:sequence><xs:element name=\"FieldRef\" type=\"FieldRefDefinitionAggregation\" minOccurs=\"0\" maxOccurs=\"unbounded\" /></xs:sequence>")]
	[ClientCallable]
	public string Aggregations
	{
		get
		{
			return GetInnerXmlForNode("Aggregations");
		}
		set
		{
			SetInnerXmlForNode("Aggregations", value);
		}
	}

	/// <summary>Gets or sets a string that specifies whether aggregate, or total, columns are used in the view. </summary>
	/// <returns>A string that specifies On if an aggregate column is used in the view; otherwise, an empty string.</returns>
	[ClientCallableConstraint(FixedId = "validstr", Type = ClientCallableConstraintType.Custom, Value = "If the Aggregations property is null, it MUST be null; otherwise it MUST conform to AggregationsValueType as defined in [MS-WSSCAML].")]
	[ClientCallable]
	public string AggregationsStatus
	{
		get
		{
			XmlNode node = GetNode("Aggregations");
			if (node != null)
			{
				return SPGlobal.GetNamedStringItem(node, "Value");
			}
			return null;
		}
		set
		{
			XmlNode nodeFromXmlDom = GetNodeFromXmlDom("Aggregations");
			if (nodeFromXmlDom == null)
			{
				throw new ArgumentException();
			}
			SPGlobal.SetNamedStringItem(m_xdView, nodeFromXmlDom, "Value", value);
		}
	}

	/// <summary>Gets the entire schema for the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) and HTML string that contains the entire view schema.</returns>
	[ClientCallableConstraint(FixedId = "validstr", Type = ClientCallableConstraintType.Custom, Value = "It MUST be an XML document that conforms to ViewDefinitions as defined in [MS-WSSCAML].")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.NotNull)]
	[ClientCallable]
	public string HtmlSchemaXml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetHtmlSchemaXml(sPXmlTextWriter);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	internal bool StyleWithVanillaUserField
	{
		get
		{
			if (!_vanillaUser.HasValue)
			{
				XmlNode node = GetNode("ViewStyle");
				string text = ((node == null) ? null : SPGlobal.GetNamedStringItem(node, "ID"));
				if (!string.IsNullOrEmpty(text) && IsViewIdFreeForm(text))
				{
					_vanillaUser = true;
				}
				else
				{
					_vanillaUser = false;
				}
			}
			return _vanillaUser.Value;
		}
	}

	/// <summary>Gets the ID of the view style for the view. </summary>
	/// <returns>A string that contains the ID.</returns>
	[ClientCallable(Name = "StyleId")]
	[ClientCallableConstraint(FixedId = "viewstylereference", Type = ClientCallableConstraintType.Custom, Value = "Specifies a value that MUST either be null or conform to ViewStyleReference as defined in [MS-WSSCAML].")]
	public string StyleID
	{
		get
		{
			XmlNode node = GetNode("ViewStyle");
			if (node != null)
			{
				return SPGlobal.GetNamedStringItem(node, "ID");
			}
			return null;
		}
	}

	/// <summary>Gets the ID of the base view for the view. </summary>
	/// <returns>A string that contains the ID.</returns>
	[ClientCallable(Name = "BaseViewId")]
	[ClientCallableConstraint(Type = ClientCallableConstraintType.Custom, FixedId = "a", Value = "It MUST be an integer encoded as a string. Its value MUST be equal to or greater than 0. Its value MUST be equal to or less than 255.")]
	public string BaseViewID
	{
		get
		{
			if (_baseViewID != null)
			{
				return _baseViewID;
			}
			_baseViewID = GetAttributeValue("BaseViewID");
			return _baseViewID;
		}
	}

	/// <summary>Gets or sets the body of the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the view body definition.</returns>
	public string ViewBody
	{
		get
		{
			return GetInnerXmlForNode("ViewBody");
		}
		set
		{
			SetInnerXmlForNode("ViewBody", value);
		}
	}

	/// <summary>Gets or sets what is displayed when the query returns no list data for the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the definition for what is displayed when the view is empty.</returns>
	public string ViewEmpty
	{
		get
		{
			return GetInnerXmlForNode("ViewEmpty");
		}
		set
		{
			SetInnerXmlForNode("ViewEmpty", value);
		}
	}

	/// <summary>Gets or sets the footer area for the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the view footer definition.</returns>
	public string ViewFooter
	{
		get
		{
			return GetInnerXmlForNode("ViewFooter");
		}
		set
		{
			SetInnerXmlForNode("ViewFooter", value);
		}
	}

	/// <summary>Gets or sets the header area for the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the view header definition.</returns>
	public string ViewHeader
	{
		get
		{
			return GetInnerXmlForNode("ViewHeader");
		}
		set
		{
			SetInnerXmlForNode("ViewHeader", value);
		}
	}

	/// <summary>Gets or sets the definition of the Group By footer that is used in the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the footer definition.</returns>
	public string GroupByFooter
	{
		get
		{
			return GetInnerXmlForNode("GroupByFooter");
		}
		set
		{
			SetInnerXmlForNode("GroupByFooter", value);
		}
	}

	/// <summary>Gets or sets the definition of the Group By header used in the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the header definition.</returns>
	public string GroupByHeader
	{
		get
		{
			return GetInnerXmlForNode("GroupByHeader");
		}
		set
		{
			SetInnerXmlForNode("GroupByHeader", value);
		}
	}

	public string OpenApplicationExtension
	{
		get
		{
			string result = string.Empty;
			if (m_arrViewSchema != null)
			{
				result = (string)m_arrViewSchema[9, m_Index];
			}
			return result;
		}
		set
		{
			SetInnerXmlForNode("OpenApplicationExtension", value);
		}
	}

	/// <summary>Gets properties of the view, including the GUID, the type, the display name, the URL, and the ID of the base view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains a fragment that specifies the properties.</returns>
	public string PropertiesXml => GetPropertiesXml(closeViewTag: true, noDefaultViewAttribute: false);

	/// <summary>Gets or sets the schema definition for additional properties that are associated with the view.</summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the definition for additional properties associated with the view, such as follows: Copy Code&lt;FieldRef Name="Title" Type="CalendarMonthTitle" /&gt;
	/// &lt;FieldRef Name="Title" Type="CalendarWeekTitle" /&gt;
	/// &lt;FieldRef Name="Location" Type="CalendarWeekLocation" /&gt;
	/// &lt;FieldRef Name="Title" Type="CalendarDayTitle" /&gt;
	/// &lt;FieldRef Name="Location" Type="CalendarDayLocation" /&gt;</returns>
	[ClientCallableConstraint(FixedId = "SPViewViewData", Type = ClientCallableConstraintType.Custom, Value = "It MUST be null or be an XML fragment that conforms to the following XML schema where FieldRefDefinitionViewData is defined in [MS-WSSCAML]: <xs:sequence><xs:element name=\"FieldRef\" type=\"FieldRefDefinitionViewData\" minOccurs=\"3\" maxOccurs=\"5\" /></xs:sequence>")]
	[ClientCallable]
	public string ViewData
	{
		get
		{
			return GetInnerXmlForNode("ViewData");
		}
		set
		{
			SetInnerXmlForNode("ViewData", value);
			_evaluatedViewDataForTimeline = null;
		}
	}

	public string CssStyleSheet => GetAttributeValue("CssStyleSheet");

	/// <summary>Gets the schema that defines the view. </summary>
	/// <returns>A Collaborative Application Markup Language (CAML) string that contains the view schema.</returns>
	public string SchemaXml
	{
		get
		{
			using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
			using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
			{
				GetSchemaXml(sPXmlTextWriter);
				sPXmlTextWriter.Flush();
			}
			return sPChunkedStringBuffer.ToString();
		}
	}

	internal string OverrideSelectCommand
	{
		get
		{
			return _overrideSelectCommand;
		}
		set
		{
			_overrideSelectCommand = value;
		}
	}

	[ClientCallable]
	internal string ListViewXml
	{
		get
		{
			return GetListViewXml(noDefaultViewAttribute: false);
		}
		set
		{
			_listViewXml = value;
		}
	}

	internal XmlNode Node
	{
		get
		{
			EnsureHeaderXmlDocument();
			return m_xdView.DocumentElement;
		}
	}

	internal SPView(SPViewCollection views, object[,] arrViewSchema, int index)
	{
		m_Views = views;
		m_arrViewSchema = arrViewSchema;
		m_Index = index;
		m_bExistsInDatabase = true;
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	internal SPView(SPViewCollection views, XmlDocument xd)
	{
		m_Views = views;
		m_Index = -1;
		m_xdView = xd;
		m_bFullBlownXmlDoc = true;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPView" /> class.</summary>
	/// <param name="list"></param>
	/// <param name="xd"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public SPView(SPList list, XmlDocument xd)
		: this(list.Views, xd)
	{
	}

	public bool AllowsField(SPField fldCandidate)
	{
		bool result = true;
		if (ParentList != null && ParentList.HasExternalDataSource)
		{
			result = SPExternalList.FieldAllowedForSPView(fldCandidate, this);
		}
		return result;
	}

	internal void SetReadOnly(bool value)
	{
		SetBooleanAttributeValue("ReadOnly", value);
	}

	internal static SPViewScope ConvertStringToViewScope(string str)
	{
		return str switch
		{
			"Recursive" => SPViewScope.Recursive, 
			"RecursiveAll" => SPViewScope.RecursiveAll, 
			"FilesOnly" => SPViewScope.FilesOnly, 
			_ => SPViewScope.Default, 
		};
	}

	internal void SetToolbarType(uint toolbarType)
	{
		SetToolbarType(toolbarType switch
		{
			0u => "Standard", 
			1u => "FreeForm", 
			2u => "None", 
			4u => "ShowToolbar", 
			_ => "Standard", 
		});
	}

	internal void SetToolbarType(string strType)
	{
		string text = strType;
		if (strType == "ShowToolbar")
		{
			text = "Standard";
		}
		if (m_arrViewSchema != null)
		{
			m_arrViewSchema[8, m_Index] = text;
		}
		XmlNode xmlNode = GetNodeFromXmlDom("Toolbar");
		if (xmlNode == null)
		{
			xmlNode = m_xdView.CreateElement("Toolbar");
			XmlNode nodeFromXmlDom = GetNodeFromXmlDom("ViewFields");
			Node.InsertBefore(xmlNode, nodeFromXmlDom);
		}
		SPGlobal.SetNamedStringItem(m_xdView, xmlNode, "Type", text);
		if (strType == "ShowToolbar")
		{
			SPGlobal.SetNamedStringItem(m_xdView, xmlNode, "ShowAlways", "TRUE");
		}
	}

	internal void GetHtmlSchemaXml(XmlTextWriter w)
	{
		EnsureFullBlownXmlDocument();
		XmlNode xmlNode = m_xdView.Clone();
		XmlNode namedItem = xmlNode.FirstChild.Attributes.GetNamedItem("DisplayName");
		if (namedItem != null)
		{
			namedItem.Value = Title;
		}
		xmlNode.WriteTo(w);
	}

	internal static bool IsViewIdFreeForm(string ID)
	{
		switch (ID)
		{
		default:
			return ID == "20";
		case "12":
		case "13":
		case "14":
		case "15":
		case "16":
		case "18":
		case "19":
			return true;
		}
	}

	internal string GetPropertiesXml(bool closeViewTag, bool noDefaultViewAttribute)
	{
		using SPChunkedStringBuffer sPChunkedStringBuffer = new SPChunkedStringBuffer();
		using (SPXmlTextWriter sPXmlTextWriter = new SPXmlTextWriter(sPChunkedStringBuffer))
		{
			GetPropertiesXml(sPXmlTextWriter, closeViewTag, noDefaultViewAttribute);
			sPXmlTextWriter.Flush();
		}
		return sPChunkedStringBuffer.ToString();
	}

	internal void GetPropertiesXml(XmlTextWriter xwtr, bool closeViewTag)
	{
		GetPropertiesXml(xwtr, closeViewTag, noDefaultViewAttribute: false);
	}

	internal void GetPropertiesXml(XmlTextWriter xwtr, bool closeViewTag, bool noDefaultViewAttribute)
	{
		if (m_xdView != null && m_bFullBlownXmlDoc)
		{
			xwtr.WriteStartElement("View");
			XmlAttributeCollection attributes = m_xdView.DocumentElement.Attributes;
			int count = attributes.Count;
			for (int i = 0; i < count; i++)
			{
				XmlAttribute xmlAttribute = attributes[i];
				if (!noDefaultViewAttribute || (string.Compare(xmlAttribute.Name, "DefaultView", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(xmlAttribute.Name, "MobileView", StringComparison.OrdinalIgnoreCase) != 0))
				{
					if (string.Compare(xmlAttribute.Name, "DisplayName", StringComparison.OrdinalIgnoreCase) == 0)
					{
						xwtr.WriteAttributeString(xmlAttribute.Name, Title);
					}
					else
					{
						xwtr.WriteAttributeString(xmlAttribute.Name, xmlAttribute.Value);
					}
				}
			}
			if (closeViewTag)
			{
				xwtr.WriteEndElement();
			}
			return;
		}
		string s = (string)m_arrViewSchema[1, m_Index];
		if (!closeViewTag)
		{
			xwtr.WriteStartElement("View");
			using StringReader input = new StringReader(s);
			using XmlTextReader xmlTextReader = new XmlTextReader(input);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			if (!xmlTextReader.Read() || !SPUtility.StsCompareStrings("view", xmlTextReader.Name))
			{
				throw new FormatException();
			}
			if (xmlTextReader.HasAttributes)
			{
				while (xmlTextReader.MoveToNextAttribute())
				{
					if (!noDefaultViewAttribute || (string.Compare(xmlTextReader.Name, "DefaultView", StringComparison.OrdinalIgnoreCase) != 0 && string.Compare(xmlTextReader.Name, "MobileDefaultView", StringComparison.OrdinalIgnoreCase) != 0))
					{
						if (string.Compare(xmlTextReader.Name, "DisplayName", StringComparison.OrdinalIgnoreCase) == 0)
						{
							xwtr.WriteAttributeString(xmlTextReader.Name, Title);
						}
						else
						{
							xwtr.WriteAttributeString(xmlTextReader.Name, xmlTextReader.Value);
						}
					}
				}
			}
			if (xmlTextReader.MoveToElement())
			{
				xwtr.WriteRaw(xmlTextReader.ReadInnerXml());
			}
			return;
		}
		XmlDocument xmlDocument = new XmlDocument();
		using (StringReader input2 = new StringReader(s))
		{
			using XmlTextReader xmlTextReader2 = new XmlTextReader(input2);
			xmlTextReader2.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader2);
		}
		XmlNode namedItem = xmlDocument.FirstChild.Attributes.GetNamedItem("DisplayName");
		if (namedItem != null)
		{
			namedItem.Value = Title;
		}
		xwtr.WriteRaw(xmlDocument.OuterXml);
	}

	internal void GetSchemaXml(XmlTextWriter w)
	{
		GetPropertiesXml(w, closeViewTag: false);
		GetOuterXmlForNode(w, "Method");
		GetOuterXmlForNode(w, "Query");
		GetOuterXmlForNode(w, "ViewFields");
		GetOuterXmlForNode(w, "Joins");
		GetOuterXmlForNode(w, "ProjectedFields");
		if ((Flags & 0x4000000) != 0 || (Flags & 0x80000) != 0)
		{
			GetOuterXmlForNode(w, "ViewData");
		}
		GetOuterXmlForNode(w, "CalendarViewStyles");
		GetOuterXmlForNode(w, "RowLimit");
		GetOuterXmlForNode(w, "Formats");
		GetOuterXmlForNode(w, "Aggregations");
		GetOuterXmlForNode(w, "ViewStyle");
		GetOuterXmlForNode(w, "OpenApplicationExtension");
		w.WriteEndElement();
	}

	internal string GetListViewXml(bool noDefaultViewAttribute)
	{
		if (GetOuterXmlForNode("ViewFields") == null)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder(8192);
		if (noDefaultViewAttribute)
		{
			stringBuilder.Append(GetPropertiesXml(closeViewTag: false, noDefaultViewAttribute));
		}
		else
		{
			stringBuilder.Append(PropertiesXml);
			stringBuilder.Remove(stringBuilder.Length - 2, 1);
		}
		stringBuilder.Append(GetOuterXmlForNode("Method"));
		stringBuilder.Append(GetOuterXmlForNode("Query"));
		stringBuilder.Append(GetOuterXmlForNode("ViewFields"));
		stringBuilder.Append(GetOuterXmlForNode("Joins"));
		stringBuilder.Append(GetOuterXmlForNode("ProjectedFields"));
		stringBuilder.Append(GetOuterXmlForNode("RowLimit"));
		stringBuilder.Append(GetOuterXmlForNode("Aggregations"));
		stringBuilder.Append(GetOuterXmlForNode("ViewStyle"));
		stringBuilder.Append(GetOuterXmlForNode("InlineEdit"));
		stringBuilder.Append(GetOuterXmlForNode("JS"));
		stringBuilder.Append(GetOuterXmlForNode("JSLink"));
		stringBuilder.Append(GetOuterXmlForNode("Xsl"));
		stringBuilder.Append(GetOuterXmlForNode("XslLink"));
		stringBuilder.Append("<Toolbar Type=\"");
		if (ToolbarType == "ShowToolbar")
		{
			stringBuilder.Append("Standard\"");
			stringBuilder.Append(" ShowAlways=\"");
			stringBuilder.Append("TRUE");
			stringBuilder.Append("\"");
		}
		else
		{
			stringBuilder.Append(ToolbarType);
			stringBuilder.Append("\"");
		}
		stringBuilder.Append("/>");
		stringBuilder.Append("</View>");
		return stringBuilder.ToString();
	}

	public void SetViewXml(string viewXml)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(viewXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		ListViewXml = xmlDocument.FirstChild.InnerXml;
	}

	public string GetViewXml()
	{
		return ListViewXml;
	}

	/// <summary>Returns the title of the view. </summary>
	/// <returns>A string that contains the title.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return Title;
	}

	/// <summary>Returns the view in HTML format. </summary>
	/// <returns>A string that contains the view in HTML format.</returns>
	[ClientCallableMethod(OperationType = OperationType.Read)]
	[return: ClientCallableConstraint(FixedId = "validhtml", Type = ClientCallableConstraintType.Custom, Value = "It MUST be HTML as specified in [HTML].")]
	public string RenderAsHtml()
	{
		return m_Views.List.RenderAsHtml(null, this);
	}

	/// <summary>Returns the view in HTML format but allows for rendering within a frameset.</summary>
	/// <returns>A string that contains the view in HTML format.</returns>
	/// <param name="bInFrameset">true to specify that the view is in a frameset; otherwise, false.</param>
	/// <param name="bIncludeNewItem">true to display the New List Item button; otherwise, false.</param>
	/// <param name="strSourceAbsoluteUrl">A string that contains the site-relative list view URL in the form "Lists/List_Name/View_File_Name.aspx".</param>
	public string RenderAsHtml(bool bInFrameset, bool bIncludeNewItem, string strSourceAbsoluteUrl)
	{
		SPWeb sPWeb = null;
		if (bInFrameset)
		{
			sPWeb = m_Views.List.Lists.Web;
			sPWeb.Request.SetVar(sPWeb.Url, "ListUrl", ParentList.DefaultViewUrl);
			sPWeb.Request.SetVar(sPWeb.Url, "IncludeNewItem", bIncludeNewItem.ToString());
			if (strSourceAbsoluteUrl != null)
			{
				sPWeb.Request.SetVar(sPWeb.Url, "Source", strSourceAbsoluteUrl);
			}
		}
		string result = RenderAsHtml();
		if (bInFrameset)
		{
			sPWeb.Request.ClearAllVars(sPWeb.Url);
		}
		return result;
	}

	/// <summary>Updates the database with changes that are made to the view. </summary>
	[ClientCallableExceptionConstraint(FixedId = "viewdne1", Condition = "View does not exist.", ErrorType = typeof(InvalidOperationException))]
	[ClientCallable]
	public void Update()
	{
		string text = null;
		int lBaseViewID = -1;
		if (!m_bExistsInDatabase)
		{
			throw new InvalidOperationException();
		}
		EnsureFullBlownXmlDocument();
		text = BaseViewID;
		if (text != null)
		{
			lBaseViewID = Convert.ToInt32(text);
		}
		if (GetNodeFromXmlDom("RowLimit") == null)
		{
			RowLimit = 2147483647u;
		}
		SPSecurity.SetListInHttpContext(HttpContext.Current, m_Views.List.InternalName);
		SPViewScope scope = Scope;
		uint num = Flags & 0xFFDFEFF7u;
		if (scope == SPViewScope.Recursive || scope == SPViewScope.RecursiveAll)
		{
			num |= 0x1000;
		}
		if (scope == SPViewScope.Recursive || scope == SPViewScope.FilesOnly)
		{
			num |= 0x200000;
		}
		if (EditorModified)
		{
			num |= 2;
		}
		num = (IncludeRootFolder ? (num | 0x8000000) : (num & 0xF7FFFFFFu));
		if (Hidden)
		{
			num |= 8;
		}
		num = (MobileView ? (num | 0x800000) : (num & 0xFF7FFFFFu));
		num = (MobileDefaultView ? (num | 0x1000000) : (num & 0xFEFFFFFFu));
		num = (TabularView ? (num | 4) : (num & 0xFFFFFFFBu));
		num = (DefaultViewForContentType ? (num | 0x10000000) : (num & 0xEFFFFFFFu));
		num = (ReadOnlyView ? (num | 0x20) : (num & 0xFFFFFFDFu));
		m_Views.List.Lists.Web.Request.UpdateView(m_Views.List.Lists.Web.Url, m_Views.List.InternalName, InternalName, m_bTitleDirty ? Title : null, lBaseViewID, string.IsNullOrEmpty(_listViewXml) ? Node.InnerXml : _listViewXml, ContentTypeId.ToString(), DefaultView, PersonalView, (int)num, (byte)Level);
		m_Views.SetViewsStateAsDirty();
		m_bTitleDirty = false;
		if (m_titleResource != null)
		{
			m_titleResource.UpdateInternal();
		}
	}

	/// <summary>Returns the formula that is implemented in an aggregate, or total, view of a list column. </summary>
	/// <returns>A string that contains the formula.</returns>
	/// <param name="name">A string that represents the type of aggregation that is defined for that field in the view. Possible values include COUNT, AVG, MAX, MIN, SUM, STDEV, and VAR.</param>
	public string GetAggregationString(string name)
	{
		if (m_aggrDict != null)
		{
			return (string)m_aggrDict[name];
		}
		EnsureFullBlownXmlDocument();
		XmlNode node = GetNode("Aggregations");
		if (node == null || node.ChildNodes.Count == 0)
		{
			return string.Empty;
		}
		XmlNodeList childNodes = node.ChildNodes;
		m_aggrDict = new Hashtable(childNodes.Count);
		foreach (XmlNode item in childNodes)
		{
			if (item.Name == "FieldRef")
			{
				string namedStringItem = SPGlobal.GetNamedStringItem(item, "Name");
				if (!m_aggrDict.Contains(namedStringItem))
				{
					m_aggrDict[namedStringItem] = SPGlobal.GetNamedStringItem(item, "Type");
				}
			}
		}
		return (string)m_aggrDict[name];
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public static void OptOutTabularView(IEnumerable<SPTabularViewUpgradeInfo> viewsToUpgrade)
	{
		if (viewsToUpgrade == null)
		{
			throw new ArgumentNullException("viewsToUpgrade");
		}
		SPFarm local = SPFarm.Local;
		if (!local.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		SPSqlCommand sPSqlCommand = null;
		SqlSession sqlSession = null;
		using (sPSqlCommand = new SPSqlCommand())
		{
			sPSqlCommand.SetQuery("UPDATE AllWebParts\n");
			sPSqlCommand.AppendQuery("  SET AllWebParts.tp_Flags = (AllWebParts.tp_Flags & ~4)\n");
			sPSqlCommand.AppendQuery("  FROM AllWebParts\n");
			sPSqlCommand.AppendQuery("  INNER JOIN AllLists\n");
			sPSqlCommand.AppendQuery("  ON (AllLists.tp_ID=AllWebParts.tp_ListId) AND\n");
			sPSqlCommand.AppendQuery("     (");
			bool flag = true;
			foreach (SPTabularViewUpgradeInfo item in viewsToUpgrade)
			{
				if (item == null)
				{
					throw new ArgumentNullException("viewInfo object");
				}
				if (item.HasValidParameters)
				{
					if (flag)
					{
						flag = false;
					}
					else
					{
						sPSqlCommand.AppendQuery(" OR ");
					}
					sPSqlCommand.AppendQuery("(");
					sPSqlCommand.AppendQuery(item.BuildListClause());
					sPSqlCommand.AppendQuery(" AND ");
					sPSqlCommand.AppendQuery(item.BuildViewClause());
					sPSqlCommand.AppendQuery(")");
				}
			}
			if (flag)
			{
				throw new ArgumentException();
			}
			sPSqlCommand.AppendQuery(")\n");
			sPSqlCommand.AppendQuery("  WHERE AllWebParts.tp_Flags IS NOT NULL AND (AllWebParts.tp_Flags & 1) = 1\n");
			SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(local);
			foreach (SPWebService item2 in sPWebServiceCollection)
			{
				foreach (SPWebApplication webApplication in item2.WebApplications)
				{
					foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
					{
						sqlSession = contentDatabase.SqlSession;
						sqlSession.ExecuteNonQuery(sPSqlCommand);
					}
				}
			}
		}
	}

	/// <summary>Creates and returns a duplicate of the view. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> object that represents the duplicate view.</returns>
	/// <param name="strNewViewName">A string that contains the view name.</param>
	/// <param name="iRowLimit">An unsigned 32-bit integer that specifies the maximum number of items to return in the view.</param>
	/// <param name="bPaged">true if the view supports displaying more items page by page; otherwise, false.</param>
	/// <param name="bMakeViewDefault">true if the duplicate view is the default view; otherwise, false.</param>
	public SPView Clone(string strNewViewName, uint iRowLimit, bool bPaged, bool bMakeViewDefault)
	{
		EnsureFullBlownXmlDocument();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(Node.OuterXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlElement documentElement = xmlDocument.DocumentElement;
		SPWeb web = m_Views.List.Lists.Web;
		string pbstrFileUrl = null;
		string baseViewID = BaseViewID;
		int lBaseViewID = -1;
		SPSecurity.SetListInHttpContext(HttpContext.Current, m_Views.List.InternalName);
		web.Request.GetFileUrlFromViewTitle(web.Url, m_Views.List.InternalName, SPUtility.GetLocalizedString(strNewViewName, "core", web.Language), out pbstrFileUrl);
		string text = pbstrFileUrl;
		string text2 = ParentList.ParentWebUrl;
		if (!SPUtilityInternal.StsEndsWith(text2, "/"))
		{
			text2 += "/";
		}
		text = text2 + text;
		SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "Url", text);
		SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "DisplayName", strNewViewName);
		if (baseViewID != null)
		{
			SPGlobal.SetNamedStringItem(xmlDocument, documentElement, "BaseViewID", baseViewID);
			lBaseViewID = Convert.ToInt32(baseViewID);
		}
		SPView sPView = new SPView(m_Views, xmlDocument);
		sPView.DefaultView = bMakeViewDefault;
		sPView.RowLimit = iRowLimit;
		sPView.Paged = bPaged;
		sPView.InternalType = InternalType;
		uint num = Flags;
		if (num == 0)
		{
			try
			{
				num = Convert.ToUInt32(InternalType, CultureInfo.InvariantCulture);
			}
			catch
			{
			}
		}
		num &= 0xFFEFFFFFu;
		string pbstrGuid = null;
		web.Request.CreateView(web.Url, m_Views.List.InternalName, strNewViewName, lBaseViewID, sPView.Node.InnerXml, pbstrFileUrl, num, bMakeViewDefault, out pbstrGuid);
		SPGlobal.SetNamedStringItem(xmlDocument, sPView.Node, "Name", pbstrGuid);
		sPView.ExistsInDatabase = true;
		m_Views.SetViewsStateAsDirty();
		return sPView;
	}

	/// <summary>Applies the specified style to the view. </summary>
	/// <param name="viewStyle">An <see cref="T:Microsoft.SharePoint.SPViewStyle" /> object that represents the view style.</param>
	public void ApplyStyle(SPViewStyle viewStyle)
	{
		XmlNode xmlNode = GetNodeFromXmlDom("ViewStyle");
		if (xmlNode == null)
		{
			XmlNode xmlNode2 = SPGlobal.CreateNodeAndSetInnerXml(m_xdView, "ViewStyle", string.Empty);
			Node.AppendChild(xmlNode2);
			xmlNode = xmlNode2;
		}
		SPGlobal.SetNamedIntItem(m_xdView, xmlNode, "ID", viewStyle.ID);
		ViewHeader = null;
		ViewBody = null;
		ViewFooter = null;
		ViewEmpty = null;
		GroupByHeader = null;
		GroupByFooter = null;
	}

	private void EnsureHeaderXmlDocument()
	{
		if (m_xdView == null)
		{
			m_xdView = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader((string)m_arrViewSchema[1, m_Index])))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				m_xdView.Load(xmlTextReader);
			}
			m_bFullBlownXmlDoc = false;
		}
	}

	internal void EnsureFullBlownXmlDocument()
	{
		if (m_xdView != null && m_bFullBlownXmlDoc)
		{
			return;
		}
		SPList list = m_Views.List;
		SPWeb web = list.Lists.Web;
		SPSecurity.SetListInHttpContext(HttpContext.Current, list.InternalName);
		try
		{
			using SPChunkedStringBuffer buf = new SPChunkedStringBuffer();
			using SPXmlTextWriter xtw = new SPXmlTextWriter(buf);
			SPXmlStringCallback pXMLCallback = new SPXmlStringCallback(xtw);
			web.Request.GetSingleViewSchemaXml(web.Url, list.InternalName, InternalName, (byte)Level, pXMLCallback);
			using SPXmlTextReader sPXmlTextReader = new SPXmlTextReader(buf);
			sPXmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			m_xdView.Load(sPXmlTextReader);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1664961u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPView.EnsureFullBlownXmlDocument: failed with {0}", ex.Message);
			SPStringCallback sPStringCallback = new SPStringCallback();
			web.Request.GetSingleViewSchemaXml(web.Url, list.InternalName, InternalName, (byte)Level, sPStringCallback);
			using XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(sPStringCallback.StringResult));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			m_xdView.Load(xmlTextReader);
		}
		m_bFullBlownXmlDoc = true;
	}

	private string GetAttributeValue(string attrName)
	{
		EnsureHeaderXmlDocument();
		return Node.Attributes.GetNamedItem(attrName)?.Value;
	}

	private bool GetBooleanAttributeValue(string attrName)
	{
		string attributeValue = GetAttributeValue(attrName);
		if (attributeValue != null && (string.Compare(attributeValue, "TRUE", StringComparison.OrdinalIgnoreCase) == 0 || attributeValue == "-1"))
		{
			return true;
		}
		return false;
	}

	private string SetAttributeValue(string attrName, string attrValue)
	{
		EnsureFullBlownXmlDocument();
		XmlNode namedItem = Node.Attributes.GetNamedItem(attrName);
		if (namedItem != null)
		{
			namedItem.Value = attrValue;
		}
		else
		{
			XmlAttribute xmlAttribute = m_xdView.CreateAttribute(attrName);
			xmlAttribute.Value = attrValue;
			Node.Attributes.SetNamedItem(xmlAttribute);
		}
		return attrValue;
	}

	private bool SetBooleanAttributeValue(string attrName, bool attrValue)
	{
		EnsureFullBlownXmlDocument();
		XmlNode namedItem = Node.Attributes.GetNamedItem(attrName);
		if (namedItem != null)
		{
			namedItem.Value = (attrValue ? "TRUE" : "FALSE");
		}
		else
		{
			XmlAttribute xmlAttribute = m_xdView.CreateAttribute(attrName);
			xmlAttribute.Value = (attrValue ? "TRUE" : "FALSE");
			Node.Attributes.SetNamedItem(xmlAttribute);
		}
		return attrValue;
	}

	private XmlNode GetNode(string nodeName)
	{
		XmlDocument xmlDocument = new XmlDocument();
		string outerXmlForNode = GetOuterXmlForNode(nodeName);
		if (string.IsNullOrEmpty(outerXmlForNode))
		{
			return null;
		}
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(outerXmlForNode)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		return xmlDocument.DocumentElement;
	}

	internal XmlNode GetNodeFromXmlDom(string nodeName)
	{
		EnsureFullBlownXmlDocument();
		XmlNodeList childNodes = Node.ChildNodes;
		for (int i = 0; i < childNodes.Count; i++)
		{
			if (childNodes.Item(i).Name == nodeName)
			{
				return childNodes.Item(i);
			}
		}
		return null;
	}

	internal void GetOuterXmlForNode(XmlTextWriter w, string nodeName)
	{
		w.WriteRaw(GetOuterXmlForNode(nodeName));
	}

	private string GetOuterXmlForNode(string nodeName)
	{
		if (m_xdView != null && m_bFullBlownXmlDoc)
		{
			return GetNodeFromXmlDom(nodeName)?.OuterXml;
		}
		return nodeName switch
		{
			"Query" => (string)m_arrViewSchema[3, m_Index], 
			"ViewFields" => (string)m_arrViewSchema[4, m_Index], 
			"RowLimit" => (string)m_arrViewSchema[5, m_Index], 
			"Formats" => (string)m_arrViewSchema[6, m_Index], 
			"Aggregations" => (string)m_arrViewSchema[7, m_Index], 
			"OpenApplicationExtension" => (string)m_arrViewSchema[9, m_Index], 
			"ViewStyle" => (string)m_arrViewSchema[10, m_Index], 
			"ParameterBindings" => (string)m_arrViewSchema[11, m_Index], 
			"XslLink" => (string)m_arrViewSchema[13, m_Index], 
			"Xsl" => (string)m_arrViewSchema[12, m_Index], 
			"JSLink" => (string)m_arrViewSchema[25, m_Index], 
			"JS" => (string)m_arrViewSchema[24, m_Index], 
			"InlineEdit" => (string)m_arrViewSchema[14, m_Index], 
			"Mobile" => (string)m_arrViewSchema[15, m_Index], 
			"CalendarViewStyles" => (string)m_arrViewSchema[16, m_Index], 
			"Method" => (string)m_arrViewSchema[17, m_Index], 
			"Joins" => (string)m_arrViewSchema[18, m_Index], 
			"ProjectedFields" => (string)m_arrViewSchema[19, m_Index], 
			_ => GetNodeFromXmlDom(nodeName)?.OuterXml, 
		};
	}

	private string GetInnerXmlFromOuterXml(string nodeName, string xml)
	{
		if (xml == null)
		{
			return xml;
		}
		using (StringReader input = new StringReader(xml))
		{
			using XmlTextReader xmlTextReader = new XmlTextReader(input);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlTextReader.WhitespaceHandling = WhitespaceHandling.Significant;
			if (xmlTextReader.MoveToContent() != XmlNodeType.None && xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.Name == nodeName)
			{
				return xmlTextReader.ReadInnerXml();
			}
		}
		throw new ArgumentException();
	}

	private string GetInnerXmlForNode(string nodeName)
	{
		return GetInnerXmlFromOuterXml(nodeName, GetOuterXmlForNode(nodeName));
	}

	private string SetInnerXmlForNode(string nodeName, string xml)
	{
		XmlNode xmlNode = GetNodeFromXmlDom(nodeName);
		if (xml != null)
		{
			if (xmlNode == null)
			{
				xmlNode = m_xdView.CreateElement(nodeName);
				Node.AppendChild(xmlNode);
			}
			xmlNode.InnerXml = xml;
			return xml;
		}
		xmlNode?.ParentNode.RemoveChild(xmlNode);
		return null;
	}

	internal bool IsProjectedField(string strField)
	{
		string projectedFields = ProjectedFields;
		if (!string.IsNullOrEmpty(projectedFields))
		{
			XmlTextReader xmlTextReader = new XmlTextReader(projectedFields, XmlNodeType.Element, null);
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			while (xmlTextReader.Read())
			{
				if (xmlTextReader.Name == "Field" && xmlTextReader.NodeType == XmlNodeType.Element)
				{
					string attribute = xmlTextReader.GetAttribute("Name");
					if (attribute == strField)
					{
						return true;
					}
				}
			}
		}
		return false;
	}

	private void SetMethod(string xmlMethod)
	{
		XmlNode xmlNode = null;
		if (!string.IsNullOrEmpty(xmlMethod))
		{
			XmlDocument xmlDocument = new XmlDocument();
			using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(xmlMethod)))
			{
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlDocument.Load(xmlTextReader);
			}
			XmlNode documentElement = xmlDocument.DocumentElement;
			if (documentElement.Name == "Method")
			{
				string value = SPUtility.XmlGetAttrVal(documentElement, "Name");
				if (string.IsNullOrEmpty(value))
				{
					throw new SPException(SPResource.GetString("SPViewMethod_NameMustBeSpecified", xmlMethod));
				}
				EnsureFullBlownXmlDocument();
				XmlAttribute xmlAttribute = m_xdView.CreateAttribute("Name");
				xmlAttribute.Value = value;
				xmlNode = m_xdView.CreateElement("Method");
				xmlNode.Attributes.SetNamedItem(xmlAttribute);
				foreach (XmlNode childNode in documentElement.ChildNodes)
				{
					if (!(childNode.Name != "Filter"))
					{
						string value2 = SPUtility.XmlGetAttrVal(childNode, "Name");
						string text = SPUtility.XmlGetAttrVal(childNode, "Value");
						if (string.IsNullOrEmpty(value2) || text == null)
						{
							throw new SPException(SPResource.GetString("SPViewMethod_FilterNameAndValueMustBeSpecified", xmlMethod));
						}
						XmlNode xmlNode3 = m_xdView.CreateElement("Filter");
						XmlAttribute xmlAttribute2 = m_xdView.CreateAttribute("Name");
						xmlAttribute2.Value = value2;
						xmlNode3.Attributes.SetNamedItem(xmlAttribute2);
						XmlAttribute xmlAttribute3 = m_xdView.CreateAttribute("Value");
						xmlAttribute3.Value = text;
						xmlNode3.Attributes.SetNamedItem(xmlAttribute3);
						xmlNode.AppendChild(xmlNode3);
					}
				}
			}
		}
		XmlNode nodeFromXmlDom = GetNodeFromXmlDom("Method");
		nodeFromXmlDom?.ParentNode.RemoveChild(nodeFromXmlDom);
		if (xmlNode != null)
		{
			Node.AppendChild(xmlNode);
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "viewalreadydeleted", ErrorCode = -2130575320, Condition = "The view has already been deleted.", ErrorType = typeof(SPException))]
	[ClientCallableMethod(Name = "DeleteObject", RemoveThisObjectFromParentCollection = true)]
	internal void Delete()
	{
		Views.Delete(ID);
	}

	internal uint GetLookupFieldCount()
	{
		uint num = 0u;
		foreach (string viewField in ViewFields)
		{
			SPField fieldByInternalName = ParentList.Fields.GetFieldByInternalName(viewField);
			SPFieldType sPFieldType = fieldByInternalName.Type;
			if (sPFieldType == SPFieldType.Invalid)
			{
				try
				{
					sPFieldType = (SPFieldType)Enum.Parse(typeof(SPFieldType), fieldByInternalName.FieldTypeDefinition.BaseRenderingTypeName);
				}
				catch (ArgumentException)
				{
				}
			}
			if (sPFieldType == SPFieldType.Lookup || sPFieldType == SPFieldType.User || sPFieldType == SPFieldType.WorkflowStatus)
			{
				num++;
			}
		}
		return num;
	}

	internal HashSet<SPField> GetIndexableFieldsFromQuery()
	{
		HashSet<SPField> hashSet = new HashSet<SPField>();
		XmlReaderSettings xmlReaderSettings = new XmlReaderSettings();
		xmlReaderSettings.ConformanceLevel = ConformanceLevel.Auto;
		XmlTextReader xmlTextReader = new XmlTextReader(Query, XmlNodeType.Element, null);
		xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
		using (XmlReader xmlReader = XmlReader.Create(xmlTextReader, xmlReaderSettings))
		{
			bool flag = false;
			while (xmlReader.Read())
			{
				if (xmlReader.NodeType == XmlNodeType.Element && SPUtility.StsCompareStrings("Where", xmlReader.Name))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				return hashSet;
			}
			while (!xmlReader.EOF && (xmlReader.NodeType != XmlNodeType.EndElement || !SPUtility.StsCompareStrings("Where", xmlReader.Name)))
			{
				if (xmlReader.NodeType == XmlNodeType.Element)
				{
					if (isQueryElementIndexable(xmlReader.Name))
					{
						xmlReader.Skip();
						continue;
					}
					if (SPUtility.StsCompareStrings("FieldRef", xmlReader.Name))
					{
						string attribute = xmlReader.GetAttribute("Name");
						if (!string.IsNullOrEmpty(attribute))
						{
							SPField fieldByInternalName = ParentList.Fields.GetFieldByInternalName(attribute);
							if (fieldByInternalName.Indexable)
							{
								hashSet.Add(fieldByInternalName);
							}
						}
					}
				}
				if (!xmlReader.Read())
				{
					break;
				}
			}
		}
		if (hashSet.Count == 0)
		{
			ULS.SendTraceTag(5908508u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPView.GetIndexableFieldsFromQuery: Not able to find any fields to index for the view [ID={0}, Name={1}, Url={2}]", ID.ToString(), InternalName, Url);
		}
		return hashSet;
	}

	private bool isQueryElementIndexable(string elementName)
	{
		HashSet<string> hashSet = new HashSet<string>();
		hashSet.Add("Or");
		HashSet<string> hashSet2 = hashSet;
		return hashSet2.Contains(elementName);
	}
}
