using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.Server.Search.Discovery.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Discovery.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:CaseContentWebPart")]
public sealed class CaseContentWebPart : WebPart
{
	[DefaultValue(false)]
	[WebPartStorage(Storage.Shared)]
	public bool IsHideCannotHold { get; set; }

	[WebPartStorage(Storage.Shared)]
	public bool IsSourceStatistics { get; set; }

	private void WriteTableRow(HtmlTextWriter writer, int count, string label, string listAddress)
	{
		writer.Write("<tr>");
		writer.Write("<td class=\"ms-comm-statsNumber\">");
		if (count > 0)
		{
			writer.Write("<a href='");
			writer.Write(listAddress);
			writer.Write("?FilterField1=");
			if (IsSourceStatistics)
			{
				writer.Write(SPHttpUtility.UrlKeyValueEncode(DlcFieldInternalNames.EDiscoveryPreservationStatus));
			}
			else
			{
				writer.Write(SPHttpUtility.UrlKeyValueEncode(DlcFieldInternalNames.EDiscoveryExportStatus));
			}
			writer.Write("&FilterValue1=");
			writer.Write(SPHttpUtility.UrlKeyValueEncode(label));
			writer.Write("'>");
		}
		writer.Write(count.ToString(SPContext.Current.Web.UICulture));
		if (count > 0)
		{
			writer.Write("</a>");
		}
		writer.Write("</td>");
		writer.Write("<td>");
		writer.Write(label);
		writer.Write("</td>");
		writer.Write("</tr>");
	}

	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		Case obj = null;
		try
		{
			obj = Case.Current;
		}
		catch (ArgumentException)
		{
			writer.Write(SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCaseContentNoCase;", null, (uint)CultureInfo.CurrentUICulture.LCID));
			return;
		}
		string url;
		string localizedString;
		if (IsSourceStatistics)
		{
			url = EcmCommonUrls.GetUrl(SPContext.Current.Web, EcmCommonUrls.Id.EDiscoverySourcesList);
			localizedString = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoverySourceStatus;", null, (uint)CultureInfo.CurrentUICulture.LCID);
		}
		else
		{
			url = EcmCommonUrls.GetUrl(SPContext.Current.Web, EcmCommonUrls.Id.EDiscoveryExportsList);
			localizedString = SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryExportStatus;", null, (uint)CultureInfo.CurrentUICulture.LCID);
		}
		writer.Write("<h2 class='ns-textLarge ms-webpart-titleText'><a href=\"");
		writer.Write(url);
		writer.Write("\"><span class='ms-accentText2'>");
		writer.Write(localizedString);
		writer.Write("</span></a></h2><table>");
		if (IsSourceStatistics)
		{
			if (!IsHideCannotHold)
			{
				WriteTableRow(writer, obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.CannotHold), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryCannotPreserve;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			}
			WriteTableRow(writer, obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.NotOnHold), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryNotPreserved;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.InProgress) + obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.Pending), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryInProgress;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.OnFilteredHold), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryFilteredPreserved;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.PartiallyOnHold) + obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.OnHold), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryPreserved;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetSourceStatusCount(DiscoveryStatus.Failed), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryFailedPreserve;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
		}
		else
		{
			WriteTableRow(writer, obj.CaseStatistics.GetExportStatusCount(ExportStatus.NotStarted), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryDownloadNotStarted;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetExportStatusCount(ExportStatus.Started), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryDownloadStarted;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetExportStatusCount(ExportStatus.Complete), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryDownloadComplete;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
			WriteTableRow(writer, obj.CaseStatistics.GetExportStatusCount(ExportStatus.Failed), SPUtility.GetLocalizedString("$Resources:dlccore,EDiscoveryDownloadFailed;", null, (uint)CultureInfo.CurrentUICulture.LCID), url);
		}
		writer.WriteLine("</table>");
	}
}
