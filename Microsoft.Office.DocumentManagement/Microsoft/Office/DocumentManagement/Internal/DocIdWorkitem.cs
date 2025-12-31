using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint;

namespace Microsoft.Office.DocumentManagement.Internal;

public class DocIdWorkitem
{
	internal const string sitePropLastScheduled = "docid_diwi_ls";

	internal const string sitePropLastFinished = "docid_diwi_lf";

	public bool fOverwriteExisting;

	public long Cookie;

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	public static void StartWorkitem(SPSite site, bool OverwriteExistingIds)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site == null || site.RootWeb == null || site.RootWeb.CurrentUser == null)
		{
			throw new ArgumentException(DocumentManagementResourceManager.GetString(DocumentManagementResourceManager.Ids.DocId_MissingProps));
		}
		long result = 0L;
		string text = site.RootWeb.Properties["docid_diwi_ls"];
		if (!string.IsNullOrEmpty(text))
		{
			long.TryParse(text, out result);
		}
		result++;
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(DocIdWorkitem));
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		DocIdWorkitem docIdWorkitem = new DocIdWorkitem();
		docIdWorkitem.fOverwriteExisting = OverwriteExistingIds;
		docIdWorkitem.Cookie = result;
		xmlSerializer.Serialize(stringWriter, docIdWorkitem);
		string strTextPayload = stringWriter.ToString();
		stringWriter.Dispose();
		site.AddWorkItem(Guid.Empty, DateTime.Now.ToUniversalTime(), DocIdWorkItemJobDefinition.DocIdWIType, site.RootWeb.ID, site.ID, 1, fSetWebId: false, Guid.Empty, Guid.Empty, site.RootWeb.CurrentUser.ID, null, strTextPayload, Guid.Empty);
		site.RootWeb.Properties["docid_diwi_ls"] = result.ToString(CultureInfo.InvariantCulture);
		site.RootWeb.Properties.Update();
	}
}
