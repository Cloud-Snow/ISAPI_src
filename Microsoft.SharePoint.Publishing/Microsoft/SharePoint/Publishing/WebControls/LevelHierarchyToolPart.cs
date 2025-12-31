using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Extends the <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPart" /> class for Web Parts that are hierarchical.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class LevelHierarchyToolPart : ToolPart
{
	/// <summary>Specifies the identifier (ID) of the <see cref="F:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyToolPart.presentationSection" /> field.</summary>
	protected const string PresentationSectionId = "presentationSection";

	/// <summary>Specifies the Presentation section controls for the tool pane.</summary>
	protected HtmlGenericControl presentationSection;

	private TextBox headerTextBox;

	private DropDownList headerTemplateDropDown;

	private DropDownList displayColumnsDropDown;

	private DropDownList level1TemplateDropDown;

	private DropDownList level2TemplateDropDown;

	private DropDownList level3TemplateDropDown;

	private string level1TemplateToolTip = Resources.GetString("Level1TemplateToolTip");

	private string level2TemplateToolTip = Resources.GetString("Level2TemplateToolTip");

	private string level3TemplateToolTip = Resources.GetString("Level3TemplateToolTip");

	private string pickerLevel1LabelText = Resources.GetString("PickerLevel1LabelText");

	private string pickerLevel2LabelText = Resources.GetString("PickerLevel2LabelText");

	private string pickerLevel3LabelText = Resources.GetString("PickerLevel3LabelText");

	private string pickerHeaderLabelText = Resources.GetString("PickerHeaderLabelText");

	private string headerTemplateToolTip = Resources.GetString("HeaderTemplateToolTip");

	private string headerLabelText = Resources.GetString("HeaderLabelText");

	private string headerToolTip = Resources.GetString("HeaderToolTip");

	private string displayColumnsLabelText = Resources.GetString("DisplayColumnsLabelText");

	private XmlDocument xmlDocXsl;

	private XmlNamespaceManager xslNSMgr;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected int xslVersion = 1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected abstract string ToolPartQualifier { get; }

	/// <summary>Gets or sets the <see cref="T:System.Xml.XmlDocument" /> object where the XSLT property is loaded.</summary>
	protected XmlDocument XmlDocXsl
	{
		get
		{
			return xmlDocXsl;
		}
		set
		{
			xmlDocXsl = value;
		}
	}

	/// <summary>Gets or sets the namespace manager for use with the <see cref="M:System.Xml.XmlNode.SelectNodes" /> method.</summary>
	protected XmlNamespaceManager XslNSMgr
	{
		get
		{
			return xslNSMgr;
		}
		set
		{
			xslNSMgr = value;
		}
	}

	/// <summary>Gets the title for this tool part.</summary>
	protected abstract string ToolPartTitle { get; }

	/// <summary>Gets the Web Part to which this tool part is related.</summary>
	protected LevelHierarchyWebPart RelatedWebPart => base.ParentToolPane.SelectedWebPart as LevelHierarchyWebPart;

	/// <summary>Gets the full URL for the site collection of the current Web site.</summary>
	/// <returns>The full URL for the site collection of the current Web site.</returns>
	protected string SiteCollectionUrl
	{
		get
		{
			SPWeb contextWeb = SPControl.GetContextWeb(Context);
			if (contextWeb != null)
			{
				return contextWeb.Site.Url;
			}
			return "/";
		}
	}

	/// <summary>Gets the maximum number of columns that the presentation section of the tool pane can accommodate.</summary>
	protected virtual int MaxColumns => 5;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LevelHierarchyToolPart" /> class.</summary>
	protected LevelHierarchyToolPart()
	{
		base.Init += Init_Handler;
	}

	private void Init_Handler(object sender, EventArgs e)
	{
		Title = ToolPartTitle;
		if (RelatedWebPart == null)
		{
			throw new SummaryLinkWebPartException(Resources.GetString("WrongWebpartTypeError"));
		}
		LoadXslProperty();
	}

	private void LoadXslProperty()
	{
		XmlDocXsl = new XmlDocument();
		XmlDocXsl.PreserveWhitespace = true;
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(RelatedWebPart.Xsl)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			XmlDocXsl.Load(xmlTextReader);
		}
		if (XmlDocXsl == null)
		{
			return;
		}
		XslNSMgr = new XmlNamespaceManager(XmlDocXsl.NameTable);
		if (XslNSMgr != null)
		{
			XslNSMgr.AddNamespace("xsl", "http://www.w3.org/1999/XSL/Transform");
			XslNSMgr.AddNamespace("x", "http://www.w3.org/2001/XMLSchema");
			XmlNode xmlNode = XmlDocXsl.DocumentElement.SelectSingleNode("/xsl:stylesheet/xsl:variable[@name='TocXslVersion']", XslNSMgr);
			if (xmlNode != null && !int.TryParse(xmlNode.Attributes.GetNamedItem("select").Value, out xslVersion))
			{
				xslVersion = 1;
			}
		}
	}

	/// <summary>Sets the appropriate expand or collapse state of the control.</summary>
	/// <param name="sectionContainerControl">A System.Web.UI.Control object that represents the container control. </param>
	/// <param name="id">A string that represents the container control identifier.</param>
	protected void ApplyStateField(Control sectionContainerControl, string id)
	{
		string text = Page.Request.Form[sectionContainerControl.ClientID + "_STATEFIELD"];
		if ("1" == text)
		{
			SPPageContentManager.RegisterStartupScript(Page, typeof(LevelHierarchyToolPart), "stateFieldClick" + id, "mso_onclick" + id + "();");
		}
		SPPageContentManager.RegisterHiddenField(Page, sectionContainerControl.ClientID + "_STATEFIELD", text);
	}

	/// <summary>Creates the Presentation section controls for the tool pane.</summary>
	protected void CreatePresentationSection()
	{
		Table table = new Table();
		table.CellPadding = 2;
		table.CellSpacing = 2;
		table.Style["border-collapse"] = "collapse";
		Label label = new Label();
		label.Text = SPHttpUtility.HtmlEncode(headerLabelText);
		TableRow tableRow = new TableRow();
		TableCell tableCell = new TableCell();
		tableCell.Controls.Add(label);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		headerTextBox = new TextBox();
		headerTextBox.Style["width"] = "200px";
		headerTextBox.ToolTip = headerToolTip;
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(headerTextBox);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		headerTemplateDropDown = new DropDownList();
		headerTemplateDropDown.ID = ToolPartQualifier + "headerTemplate";
		headerTemplateDropDown.ToolTip = headerTemplateToolTip;
		Label label2 = new Label();
		label2.Text = SPHttpUtility.HtmlEncode(pickerHeaderLabelText);
		label2.AssociatedControlID = headerTemplateDropDown.ID;
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(label2);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(headerTemplateDropDown);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		displayColumnsDropDown = new DropDownList();
		displayColumnsDropDown.ID = ToolPartQualifier + "displayColumns";
		Label label3 = new Label();
		label3.Text = SPHttpUtility.HtmlEncode(displayColumnsLabelText);
		label3.AssociatedControlID = displayColumnsDropDown.ID;
		bool visible = SPContext.Current.Site.CompatibilityLevel == 14;
		TableRow tableRow2 = new TableRow();
		tableRow2.Visible = visible;
		tableRow = tableRow2;
		tableCell = new TableCell();
		tableCell.Controls.Add(label3);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		TableRow tableRow3 = new TableRow();
		tableRow3.Visible = visible;
		tableRow = tableRow3;
		tableCell = new TableCell();
		tableCell.Controls.Add(displayColumnsDropDown);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		level1TemplateDropDown = new DropDownList();
		level1TemplateDropDown.ID = ToolPartQualifier + "level1Template";
		level1TemplateDropDown.ToolTip = level1TemplateToolTip;
		Label label4 = new Label();
		label4.Text = SPHttpUtility.HtmlEncode(pickerLevel1LabelText);
		label4.AssociatedControlID = level1TemplateDropDown.ID;
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(label4);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(level1TemplateDropDown);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		level2TemplateDropDown = new DropDownList();
		level2TemplateDropDown.ID = ToolPartQualifier + "level2Template";
		level2TemplateDropDown.ToolTip = level2TemplateToolTip;
		level2TemplateDropDown.Text = SPHttpUtility.HtmlEncode(RelatedWebPart.Level2Style);
		Label label5 = new Label();
		label5.Text = SPHttpUtility.HtmlEncode(pickerLevel2LabelText);
		label5.AssociatedControlID = level2TemplateDropDown.ID;
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(label5);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(level2TemplateDropDown);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		level3TemplateDropDown = new DropDownList();
		level3TemplateDropDown.ID = ToolPartQualifier + "level3Template";
		level3TemplateDropDown.ToolTip = level3TemplateToolTip;
		level3TemplateDropDown.Text = SPHttpUtility.HtmlEncode(RelatedWebPart.Level3Style);
		Label label6 = new Label();
		label6.Text = SPHttpUtility.HtmlEncode(pickerLevel3LabelText);
		label6.AssociatedControlID = level3TemplateDropDown.ID;
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(label6);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		tableRow = new TableRow();
		tableCell = new TableCell();
		tableCell.Controls.Add(level3TemplateDropDown);
		tableRow.Cells.Add(tableCell);
		table.Rows.Add(tableRow);
		presentationSection = CmsDataFormWebPart.CreateToolPartToggleSwitch(this, Resources.GetString("ExpandCategoryPresentation"), Resources.GetString("CollapseCategoryPresentation"), Resources.GetString("CategoryPresentation"), "presentationSection", string.Empty, removeUserSectionTitleBorder: false);
		presentationSection.Controls.Add(table);
	}

	/// <summary>Applies the settings from the Presentation section of the tool part.</summary>
	protected void ApplyPresentationSectionChanges()
	{
		RelatedWebPart.Header = headerTextBox.Text;
		if (displayColumnsDropDown != null)
		{
			int num = 1;
			try
			{
				num = int.Parse(displayColumnsDropDown.SelectedValue, CultureInfo.InvariantCulture);
			}
			catch (ArgumentNullException ex)
			{
				ULS.SendTraceTag(943289653u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Unable to parse display columns: {0}", ex.Message);
				num = 1;
			}
			catch (FormatException ex2)
			{
				ULS.SendTraceTag(943289654u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Unable to parse display columns: {0}", ex2.Message);
				num = 1;
			}
			catch (OverflowException ex3)
			{
				ULS.SendTraceTag(943289655u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "Unable to parse display columns: {0}", ex3.Message);
				num = 1;
			}
			RelatedWebPart.DisplayColumns = num;
		}
		RelatedWebPart.HeaderTemplate = headerTemplateDropDown.SelectedValue;
		RelatedWebPart.Level1Style = level1TemplateDropDown.SelectedValue;
		RelatedWebPart.Level2Style = level2TemplateDropDown.SelectedValue;
		RelatedWebPart.Level3Style = level3TemplateDropDown.SelectedValue;
	}

	/// <summary>Sets up the control identifiers (IDs) for the tool part controls.</summary>
	protected virtual void InitializeControlIDs()
	{
		headerTextBox.ID = ToolPartQualifier + "headerText";
	}

	/// <summary>Populates the Presentation section controls in the tool pane.</summary>
	protected void PopulatePresentationSection()
	{
		headerTextBox.Text = RelatedWebPart.Header;
		populateHeaderStyleDropDown();
		populateDisplayColumnsDropDown();
		populateLevelStyleDropDownControls();
	}

	private void populateHeaderStyleDropDown()
	{
		RelatedWebPart.PopulateHeaderDropDown(headerTemplateDropDown, RelatedWebPart.HeaderTemplate);
	}

	private void populateLevelStyleDropDownControls()
	{
		RelatedWebPart.PopulateItemDropDown(level1TemplateDropDown, RelatedWebPart.Level1Style);
		RelatedWebPart.PopulateItemDropDown(level2TemplateDropDown, RelatedWebPart.Level2Style);
		RelatedWebPart.PopulateItemDropDown(level3TemplateDropDown, RelatedWebPart.Level3Style);
	}

	private void populateDisplayColumnsDropDown()
	{
		displayColumnsDropDown.Items.Clear();
		for (int i = 1; i <= MaxColumns; i = checked(i + 1))
		{
			string text = i.ToString(CultureInfo.InvariantCulture);
			ListItem listItem = new ListItem(text, text);
			if (i == RelatedWebPart.DisplayColumns)
			{
				listItem.Selected = true;
			}
			displayColumnsDropDown.Items.Add(listItem);
		}
	}
}
