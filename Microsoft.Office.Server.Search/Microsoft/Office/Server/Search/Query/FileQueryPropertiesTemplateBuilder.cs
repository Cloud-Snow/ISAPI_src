using System;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.Query;

internal class FileQueryPropertiesTemplateBuilder : Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder
{
	private Uri uri;

	private bool? hasAccess;

	private Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate queryPropertiesTemplate;

	public static readonly string UriScheme = "spfile";

	private string ListLocation = "/QueryPropertiesTemplate";

	public FileQueryPropertiesTemplateBuilder(Uri uri)
	{
		this.uri = uri;
	}

	private void init()
	{
		if (!hasAccess.HasValue)
		{
			hasAccess = false;
			SPWeb web = SPContext.Current.Web;
			SPListItem listItem = web.GetListItem(web.Url + ListLocation + uri.AbsolutePath);
			if (listItem != null && listItem.DoesUserHavePermissions(SPBasePermissions.Open))
			{
				Stream stream = listItem.File.OpenBinaryStream();
				DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate));
				queryPropertiesTemplate = (Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate)dataContractSerializer.ReadObject(stream);
				hasAccess = true;
			}
		}
	}

	void Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder.CheckPermissions()
	{
		init();
		if (!hasAccess.Value)
		{
			throw new SearchQueryException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Query_NoRightsToCreateQueryPropertiesTemplateFromUrlFormat), new object[2] { "The current user does not have permissions to create a QueryProperties template from &quot;{0}&quot;.", uri }));
		}
	}

	Microsoft.Office.Server.Search.Query.QueryPropertiesTemplate Microsoft.Office.Server.Search.Query.IQueryPropertiesTemplateBuilder.BuildTemplate()
	{
		init();
		return queryPropertiesTemplate;
	}
}
