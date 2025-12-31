using System;
using System.Globalization;
using System.IO;
using System.Net;
using System.Xml;
using System.Xml.XPath;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.IdentityModel.OAuth2;

namespace Microsoft.Office.Server.UserProfiles.Hybrid;

internal sealed class SPO365LinkSettingsValidator
{
	private const string WebTemplateQueryTemplate = "/_api/web/webtemplate";

	private const string MySiteHostWebTemplateName = "SPSMSITEHOST";

	private const string ResponseOdataXmlNamespaceUri = "http://schemas.microsoft.com/ado/2007/08/dataservices";

	private const string WebTemplateXPathQuery = "//_dq:WebTemplate/text()";

	private const string ResponseOdataXmlNamespacePrefix = "_dq";

	internal void ValidateSite(Uri baseSiteUri)
	{
		ULS.SendTraceTag(8446933u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Validating remote site host URI {0}", baseSiteUri);
		if (null == baseSiteUri)
		{
			throw new ArgumentNullException("baseSiteUri");
		}
		Microsoft.Office.Server.UserProfiles.Hybrid.SPMinimalRestClient client = new Microsoft.Office.Server.UserProfiles.Hybrid.SPMinimalRestClient(baseSiteUri);
		ValidateSiteInternal(client);
	}

	private static void ValidateSiteInternal(Microsoft.Office.Server.UserProfiles.Hybrid.SPMinimalRestClient client)
	{
		if (client == null)
		{
			throw new ArgumentNullException("client");
		}
		try
		{
			IXPathNavigable iXPathNavigable = client.QueryXml("/_api/web/webtemplate");
			if (iXPathNavigable == null)
			{
				throw new InvalidDataException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_ErrorRetrievingRemoteSiteHostWebTemplate), new object[1] { client.Host }));
			}
			XPathNavigator xPathNavigator = iXPathNavigable.CreateNavigator();
			XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(xPathNavigator.NameTable);
			xmlNamespaceManager.AddNamespace("_dq", "http://schemas.microsoft.com/ado/2007/08/dataservices");
			ULS.SendTraceTag(8446934u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Received response {0} for web template query against remote site host {1}", iXPathNavigable, client.Host);
			ULS.SendTraceTag(8446935u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Executing XPath expression {0} over response {1}", "//_dq:WebTemplate/text()", iXPathNavigable);
			XPathNavigator xPathNavigator2 = xPathNavigator.SelectSingleNode("//_dq:WebTemplate/text()", xmlNamespaceManager);
			if (xPathNavigator2 == null)
			{
				throw new InvalidDataException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_ErrorRetrievingRemoteSiteHostWebTemplate), new object[1] { client.Host }));
			}
			string b = xPathNavigator2?.Value;
			if (!string.Equals("SPSMSITEHOST", b, StringComparison.OrdinalIgnoreCase))
			{
				throw new InvalidDataException(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.Exception_Hybrid_InvalidRemoteSiteHostWebTemplate), new object[1] { client.Host }));
			}
			ULS.SendTraceTag(8446936u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "Verified that the remote site {0} is valid and uses the {1} template as expected.", client.Host, "SPSMSITEHOST");
		}
		catch (WebException ex)
		{
			if (ex.InnerException != null && typeof(SPOAuth2ErrorResponseException).IsAssignableFrom(ex.InnerException.GetType()))
			{
				throw ex.InnerException;
			}
			throw;
		}
	}
}
