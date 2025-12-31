using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Providers the control that is customized to display the metadata for the document set.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:DocumentSetPropertiesWebPart")]
public class DocumentSetPropertiesWebPart : DocumentSetBaseWebPart
{
	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Init" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		AllowClose = false;
		AllowConnect = false;
	}

	/// <summary>Raises the <see cref="E:System.Web.UI.Control.Load" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (base.DocumentSetItem == null)
		{
			_ = base.DocumentSetParentList;
		}
	}

	/// <summary>Raise the <see cref="E:System.Web.UI.Control.PreRender" /> event.</summary>
	/// <param name="e">The <see cref="T:System.EventArgs" /> object that contains the event data.</param>
	protected override void OnPreRender(EventArgs e)
	{
		EnsureChildControls();
	}

	/// <summary>Renders the web part control to the client and writes the HTML to the <see cref="T:System.Web.UI.HtmlTextWriter" /> output stream.</summary>
	/// <param name="writer">The <see cref="T:System.Web.UI.HtmlTextWriter" /> object to which to write the HTML.</param>
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (base.DocumentSetFolder == null)
		{
			writer.Write("<div style=\"width:100%\">");
			writer.Write("<h2>");
			writer.Write(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_PropertiesWP_DocumentSet, CultureInfo.CurrentUICulture));
			writer.Write("</h2>");
			writer.Write("<div style=\"width:75%\">");
			writer.Write(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_PropertiesWP_Usage, CultureInfo.CurrentUICulture));
			writer.Write("</div>");
			writer.Write("<br/>");
			writer.Write("<table style=\"width:100%\">");
			for (int i = 0; i < 3; i++)
			{
				writer.Write("<tr><td valign=\"top\"><span class=\"ms-standardheader\">");
				writer.Write(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_PropertiesWP_Property, CultureInfo.CurrentUICulture));
				writer.Write("</span></td><td style=\"width:10px\" /><td valign=\"top\">");
				writer.Write(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_PropertiesWP_PropertyValue, CultureInfo.CurrentUICulture));
				writer.Write("</td><td style=\"width:10%\" /></tr>");
			}
			writer.Write("</table>");
			writer.Write("<br/>");
			writer.Write("</div>");
			return;
		}
		writer.Write("<div style=\"width:100%\" ");
		if (!string.IsNullOrEmpty(ID))
		{
			writer.Write("id=\"{0}\"", ID);
		}
		writer.Write('>');
		writer.Write("<h2>");
		writer.Write(SPHttpUtility.HtmlEncode(base.DocumentSetFolder.Name));
		writer.Write("</h2>");
		if (!string.IsNullOrEmpty((string)base.DocumentSetItem["DocumentSetDescription"]))
		{
			writer.Write("<div style=\"width:75%\">");
			writer.Write(SPHttpUtility.HtmlEncode((string)base.DocumentSetItem["DocumentSetDescription"]));
			writer.Write("</div>");
			writer.Write("<br/>");
		}
		writer.Write("<table style=\"width:75%\">");
		DocumentSetTemplate documentSetTemplate = DocumentSetTemplate.GetDocumentSetTemplate(base.DocumentSetItem.ContentType);
		WelcomePageFieldCollection welcomePageFields = documentSetTemplate.WelcomePageFields;
		foreach (SPField item in welcomePageFields)
		{
			writer.Write("<tr><td valign=\"top\" nowrap><h3 class=\"ms-standardheader\">");
			writer.Write(SPHttpUtility.HtmlEncode(item.Title));
			writer.Write("</h3></td><td style=\"width:10px\" /><td valign=\"top\">");
			if (base.DocumentSetItem[item.Id] != null)
			{
				if (item is SPFieldDateTime)
				{
					DateTime date = (DateTime)base.DocumentSetItem[item.Id];
					DateTime dateTime = SPContext.Current.RegionalSettings.TimeZone.LocalTimeToUTC(date);
					writer.Write(item.GetFieldValueAsHtml(dateTime));
				}
				else
				{
					writer.Write(item.GetFieldValueAsHtml(base.DocumentSetItem[item.Id]));
				}
			}
			writer.Write("</td><td width=\"10%\" /></tr>");
		}
		writer.Write("</table>");
		writer.Write("<br/>");
		writer.Write("<a id=\"ViewPropsLink\" href=\"javascript:ViewAllProps();\">");
		writer.Write(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_PropertiesWP_ViewProperties, CultureInfo.CurrentUICulture));
		writer.Write("</a>");
		writer.Write("<br/>");
		writer.Write(GetEditPropertiesLinkHtml());
		writer.Write("<br/><p/>");
		writer.Write("</div>");
	}

	internal static string GetEditPropertiesLinkHtml()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<a id=\"EditPropsLink\" href=\"javascript:EditAllProps();\">");
		stringBuilder.Append(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocSet_PropertiesWP_EditProperties, CultureInfo.CurrentUICulture));
		stringBuilder.Append("</a>");
		return stringBuilder.ToString();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.DocumentSetPropertiesWebPart" /> class.</summary>
	public DocumentSetPropertiesWebPart()
	{
	}
}
