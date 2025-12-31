using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Xml;

namespace Microsoft.SharePoint.Client;

internal static class SPClientUtility
{
	private static XmlNamespaceManager s_nsmgr;

	internal static XmlNamespaceManager ODataNamespaceManager
	{
		get
		{
			if (s_nsmgr == null)
			{
				XmlNameTable nameTable = new NameTable();
				XmlNamespaceManager xmlNamespaceManager = new XmlNamespaceManager(nameTable);
				xmlNamespaceManager.AddNamespace("m", "http://schemas.microsoft.com/ado/2007/08/dataservices/metadata");
				xmlNamespaceManager.AddNamespace("d", "http://schemas.microsoft.com/ado/2007/08/dataservices");
				s_nsmgr = xmlNamespaceManager;
			}
			return s_nsmgr;
		}
	}

	internal static XmlDocument LoadXml(TextReader reader)
	{
		XmlDocument xmlDocument = new XmlDocument();
		XmlSecureResolver xmlResolver = new XmlSecureResolver(new XmlUrlResolver(), new PermissionSet(PermissionState.None));
		xmlDocument.XmlResolver = xmlResolver;
		XmlReader reader2 = XmlReader.Create(reader);
		xmlDocument.Load(reader2);
		return xmlDocument;
	}
}
