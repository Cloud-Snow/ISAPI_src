using System;
using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the base class for Web Parts that render hierarchical data using Extensible Stylesheet Language (XSL) style sheets.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:LevelHierarchyWebPart")]
public abstract class LevelHierarchyWebPart : CmsDataFormWebPart, INamingContainer
{
	private const int MaxHeaderTextLength = 500;

	private LevelHierarchyDataSource levelHierarchyDataSource;

	private int levelsToShow = 2;

	private string header = "";

	private string headerTemplate = "DefaultHeader";

	private int displayColumns = 3;

	private string level1Style = "Vertical";

	private string level2Style = "Vertical";

	private string level3Style = "Vertical";

	/// <summary>Gets the default sample data that is used by Microsoft SharePoint Designer 2010 when there is no actual data available.</summary>
	protected override string DefaultSampleData => string.Format(CultureInfo.InvariantCulture, "<Levels>\r\n                      <Level LevelNumber=\"1\" Path=\"/{0}1\" Title=\"{0} 1\" BeginColumn=\"true\" >\r\n                        <Item LevelNumber=\"1\" Path=\"/{1}1\" Title=\"{1} 1\" />\r\n                        <Item LevelNumber=\"1\" Path=\"/{1}2\" Title=\"{1} 2\" />\r\n                        <Item LevelNumber=\"1\" Path=\"/{1}3\" Title=\"{1} 3\" />\r\n                      </Level>\r\n                      <Level LevelNumber=\"1\" Path=\"/{0}2\" Title=\"{0} 2\" BeginColumn=\"true\" >\r\n                        <Item LevelNumber=\"1\" Path=\"/{1}1\" Title=\"{1} 1\" />\r\n                        <Item LevelNumber=\"1\" Path=\"/{1}2\" Title=\"{1} 2\" />\r\n                        <Item LevelNumber=\"1\" Path=\"/{1}3\" Title=\"{1} 3\" />\r\n                      </Level>\r\n                    </Levels>", new object[2]
	{
		Resources.GetString("SlwpSampleDataSiteTitle"),
		Resources.GetString("SlwpSampleDataPageTitle")
	});

	private bool isEditMode
	{
		get
		{
			bool result = false;
			try
			{
				if (!base.DesignMode && ConsoleUtilities.GetContextualControlMode(Page) == SPControlMode.Edit)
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

	/// <summary>Gets the level of the data source in the hierarchy.</summary>
	/// <returns>A LevelHierarchyDataSource that represents the level of the data source in the hierarchy.</returns>
	protected virtual LevelHierarchyDataSource LevelHierarchyDataSource
	{
		get
		{
			if (levelHierarchyDataSource == null)
			{
				levelHierarchyDataSource = CreateDataSource();
			}
			return levelHierarchyDataSource;
		}
	}

	/// <summary>Gets or sets the number of levels to show in this Web Part.</summary>
	/// <returns>An int that contains the number of levels to show in this Web Part.</returns>
	[Category("CategoryContent")]
	[DefaultValue(2)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int LevelsToShow
	{
		get
		{
			return levelsToShow;
		}
		set
		{
			levelsToShow = value;
		}
	}

	/// <summary>Gets or sets the text to display above the level information in the Web Part.</summary>
	/// <exception cref="T:Microsoft.SharePoint.WebPartPages.WebPartPageUserException">Header text contains too many characters. The maximum allowed is 500.</exception>
	[Category("CategoryOrganization")]
	[DefaultValue("")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Header
	{
		get
		{
			return header;
		}
		set
		{
			if (!string.IsNullOrEmpty(value) && value.Length > 500)
			{
				throw new WebPartPageUserException(Resources.GetFormattedString("ErrorInvalidTocHeaderLength", 500));
			}
			header = value;
		}
	}

	/// <summary>Gets or sets the style used to display the header text.</summary>
	/// <returns>The name of the XSL template used to display the header text.</returns>
	[Category("CategoryOrganization")]
	[DefaultValue("DefaultHeader")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string HeaderTemplate
	{
		get
		{
			return headerTemplate;
		}
		set
		{
			headerTemplate = value;
		}
	}

	/// <summary>Gets or sets the number of columns used to render levels.</summary>
	[Category("CategoryOrganization")]
	[DefaultValue(3)]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public int DisplayColumns
	{
		get
		{
			return displayColumns;
		}
		set
		{
			if (value < 1)
			{
				displayColumns = 1;
			}
			else
			{
				displayColumns = value;
			}
		}
	}

	/// <summary>Gets or sets the style used to display items in the first level.</summary>
	/// <returns>The name of the XSL template to use to display first level data.</returns>
	[Category("CategoryOrganization")]
	[DefaultValue("Vertical")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Level1Style
	{
		get
		{
			return level1Style;
		}
		set
		{
			level1Style = value;
		}
	}

	/// <summary>Gets or sets the style used to display items in the second level data.</summary>
	/// <returns>The name of the XSL template used to display second level data.</returns>
	[Category("CategoryOrganization")]
	[DefaultValue("Vertical")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Level2Style
	{
		get
		{
			return level2Style;
		}
		set
		{
			level2Style = value;
		}
	}

	/// <summary>Gets or sets the style used to display items in the third level.</summary>
	/// <returns>The name of the XSL template used to display third level data.</returns>
	[Category("CategoryOrganization")]
	[DefaultValue("Vertical")]
	[Personalizable(PersonalizationScope.Shared)]
	[WebBrowsable(false)]
	public string Level3Style
	{
		get
		{
			return level3Style;
		}
		set
		{
			level3Style = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyWebPart" /> object.</summary>
	protected LevelHierarchyWebPart()
		: base("/Style Library/XSL Style Sheets/TableOfContentsMain.xsl", "/Style Library/XSL Style Sheets/Header.xsl", "/Style Library/XSL Style Sheets/LevelStyle.xsl")
	{
		ULS.Initialize();
		base.DataSourceID = "";
		DataSource = null;
	}

	/// <summary>Configures the data source, binds it to the Data Form Web Part, and runs the XSLT transform. Any errors generated by this action are logged to the trace log.</summary>
	/// <param name="e">An EventArgs object that represents the event information.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		ConfigureDataSource();
		ForceTransformRerun();
		base.OnPreRender(e);
	}

	/// <summary>Raises the load event.</summary>
	/// <param name="e">An EventArgs object that represents the event information.</param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
	}

	/// <summary>Overrides the base class and creates a specified data source control during the DataFormWebPart life cycle.</summary>
	protected override bool ConnectToDataSourceControl()
	{
		return false;
	}

	/// <summary>Changes the XSL argument list generated by the base class before it is passed to the XSL transformer.</summary>
	/// <param name="argList">An argument list generated by the base class.</param>
	protected override void ModifyXsltArgumentList(ArgumentClassWrapper argList)
	{
		argList.AddParameter("slw_iseditmode", string.Empty, isEditMode);
		argList.RemoveParameter("slw_columnwidth", string.Empty);
		argList.AddParameter("slw_columnwidth", string.Empty, 100 / DisplayColumns);
		string value = string.Format(CultureInfo.CurrentCulture, Resources.GetString("LHWebPartViewEmptyText"), new object[2]
		{
			"<a href=\"#\" onclick=\"" + ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode) + "\">",
			"</a>"
		});
		argList.AddParameter("slw_viewemptytext", string.Empty, value);
		WebPartRuntime value2 = new WebPartRuntime();
		argList.AddExtensionObject("http://schemas.microsoft.com/WebPart/v3/Publishing/runtime", value2);
		base.ModifyXsltArgumentList(argList);
	}

	/// <summary>Creates an XPathNavigator containing the data to be rendered by the XSL template.</summary>
	/// <param name="viewPath">A string that contains the path to the view to be retrieved.</param>
	protected override XPathNavigator GetXPathNavigator(string viewPath)
	{
		try
		{
			if (base.DesignMode)
			{
				ConfigureDataSource();
				ForceTransformRerun();
			}
			if (DataSource is IHierarchicalDataSource hierarchicalDataSource)
			{
				return hierarchicalViewToXPathNavigator(hierarchicalDataSource.GetHierarchicalView(string.Empty));
			}
			return base.GetXPathNavigator(viewPath);
		}
		catch (Exception)
		{
			if (base.DesignMode)
			{
				XmlDocument xmlDocument = new XmlDocument();
				using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(base.SampleData)))
				{
					xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
					xmlDocument.Load(xmlTextReader);
				}
				return xmlDocument.CreateNavigator();
			}
			throw;
		}
	}

	private static XPathNavigator hierarchicalViewToXPathNavigator(HierarchicalDataSourceView hierView)
	{
		StringBuilder stringBuilder = new StringBuilder();
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.OmitXmlDeclaration = true;
		xmlWriterSettings.Indent = false;
		xmlWriterSettings.NewLineHandling = NewLineHandling.None;
		XmlWriter xmlWriter = XmlWriter.Create(stringBuilder, xmlWriterSettings);
		xmlWriter.WriteStartElement("Levels");
		IHierarchicalEnumerable hierarchicalEnumerable = hierView.Select();
		IEnumerator enumerator = hierarchicalEnumerable.GetEnumerator();
		if (enumerator.MoveNext() && hierarchicalEnumerable.GetHierarchyData(enumerator.Current) is RootElementData rootElementData)
		{
			rootElementData.WriteAttributes(xmlWriter);
			IHierarchicalEnumerable children = rootElementData.GetChildren();
			recursiveCreateXmlHierarchyString(xmlWriter, children);
		}
		xmlWriter.WriteEndElement();
		xmlWriter.Flush();
		xmlWriter.Close();
		XmlDocument xmlDocument = new XmlDocument();
		xmlDocument.LoadXml(stringBuilder.ToString());
		return xmlDocument.CreateNavigator();
	}

	private static void recursiveCreateXmlHierarchyString(XmlWriter writer, IHierarchicalEnumerable hierData)
	{
		IEnumerator enumerator = hierData.GetEnumerator();
		while (enumerator.MoveNext())
		{
			LevelElementHierarchyData levelElementHierarchyData = (LevelElementHierarchyData)hierData.GetHierarchyData(enumerator.Current);
			writer.WriteStartElement(levelElementHierarchyData.HasChildren ? "Level" : "Item");
			levelElementHierarchyData.WriteAttributes(writer);
			if (levelElementHierarchyData.HasChildren)
			{
				recursiveCreateXmlHierarchyString(writer, levelElementHierarchyData.GetChildren());
			}
			writer.WriteEndElement();
		}
	}

	/// <summary>Creates a LevelHierarchyDataSource for the associated control.</summary>
	/// <returns>A LevelHierarchyDataSource object.</returns>
	protected abstract LevelHierarchyDataSource CreateDataSource();

	/// <summary>Configures the data source.</summary>
	protected void ConfigureDataSource()
	{
		LevelHierarchyDataSource levelHierarchyDataSource = LevelHierarchyDataSource;
		ConfigureDataSource(levelHierarchyDataSource);
		base.DataSourceID = levelHierarchyDataSource.ID;
		DataSource = levelHierarchyDataSource;
	}

	/// <summary>Enables derived classes to control configuration of the data source.</summary>
	/// <param name="levelHierarchyDataSource">The LevelHierarchyDataSource to be configured.</param>
	protected virtual void ConfigureDataSource(LevelHierarchyDataSource levelHierarchyDataSource)
	{
		levelHierarchyDataSource.NumLevels = LevelsToShow;
		levelHierarchyDataSource.NumColumns = DisplayColumns;
		levelHierarchyDataSource.Level1StyleTemplate = Level1Style;
		levelHierarchyDataSource.Level2StyleTemplate = Level2Style;
		levelHierarchyDataSource.Level3StyleTemplate = Level3Style;
		levelHierarchyDataSource.HeaderText = Header;
		levelHierarchyDataSource.HeaderTemplate = HeaderTemplate;
	}
}
