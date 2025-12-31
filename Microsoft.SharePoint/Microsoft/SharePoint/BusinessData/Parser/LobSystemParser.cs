using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Constants;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Parser;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class LobSystemParser
{
	internal delegate TLobSystem CreateLobSystem<TLobSystem>(string name, string displayName, bool isCached, SystemType type);

	internal delegate bool ReadLobSystemResources<TLobSystem>(TLobSystem lobSystem, string originalLobSystemName);

	internal delegate ILobSystemStruct GetApplicationServerLobSystemStructDelegate<TLobSystem>(TLobSystem lobSystem);

	internal static TLobSystem ReadXml<TLobSystem, TLobSystemInstance, TEntity>(XmlReader xmlReader, ParseContext context, PackageContents packageContents, CreateLobSystem<TLobSystem> creationDelegate, ReadLobSystemResources<TLobSystem> postCreationDelegate, FindMetadataObject<TLobSystem> findOldDuplicateLobSystem, ReadChildData<TLobSystem, TLobSystemInstance> readLobSystemInstancesDelegate, ReadChildData<TLobSystem, TEntity> readEntitiesDelegate, GetApplicationServerLobSystemStructDelegate<TLobSystem> getAppServerLob, bool sliced, out bool duplicateLobDetected)
	{
		TLobSystem val = default(TLobSystem);
		duplicateLobDetected = false;
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name != null && xmlReader.Name.Equals("LobSystem") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals(MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents)))
		{
			string text = MetadataObjectParser.ReadXmlName(xmlReader, context);
			string displayName = MetadataObjectParser.ReadXmlDisplayName(xmlReader, context);
			bool isCached = MetadataObjectParser.ReadXmlIsCached(xmlReader, context);
			string attribute = xmlReader.GetAttribute("Type");
			SystemType systemType = (SystemType)0;
			try
			{
				systemType = (SystemType)Enum.Parse(typeof(SystemType), attribute);
			}
			catch (ArgumentException)
			{
				MetadataObjectParser.ResolveInvalidAttribute("Type", attribute, xmlReader, context);
			}
			switch (systemType)
			{
			case (SystemType)0:
				throw new PackageFormatException(Resources.ResourceManager.GetString("ApplicationRegistry_ModelParser_ModelInsteadOfResource"), context);
			case SystemType.WebService:
				context.AddError(Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_WebServiceTypeDeprecated"));
				break;
			}
			val = creationDelegate(text, displayName, isCached, systemType);
			xmlReader.Read();
			if (!postCreationDelegate(val, text))
			{
				val = findOldDuplicateLobSystem(text);
				if (val != null)
				{
					duplicateLobDetected = true;
					ILobSystemStruct lobSystem = getAppServerLob(val);
					ProxyAssemblyCache.Value.RemoveAssembly(lobSystem);
				}
				if (xmlReader.Name.Equals("Proxy"))
				{
					xmlReader.Skip();
				}
				if (xmlReader.Name.Equals("LobSystemInstances"))
				{
					xmlReader.Skip();
				}
			}
			if ((packageContents & (PackageContents.Model | PackageContents.InlineProxies)) == (PackageContents.Model | PackageContents.InlineProxies))
			{
				if (xmlReader.Name.Equals("Proxy"))
				{
					if (!sliced)
					{
						throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_AppRegistry_NoInlineProxies"), "packageContents");
					}
					if (!xmlReader.IsEmptyElement)
					{
						if (!BdcAccessControlList.IsFarmAdministrator(SPFarm.Local, allowContentApplicationAccess: false))
						{
							throw new AccessDeniedException(ExceptionHelper.Instance.GetLocalizedMessage(StandardExceptionMessageTags.AccessDeniedException));
						}
						byte[] array = Convert.FromBase64String(xmlReader.ReadElementString());
						MemoryStream memoryStream = new MemoryStream(array);
						int num = memoryStream.ReadByte() + memoryStream.ReadByte() * 256;
						byte[] array2 = new byte[num];
						memoryStream.Read(array2, 0, num);
						byte[] array3 = new byte[array.Length - 2 - num];
						memoryStream.Read(array3, 0, array3.Length);
						memoryStream.Close();
						ProxyGenerationResult proxyGenerationResult = new ProxyGenerationResult();
						proxyGenerationResult.CompiledBytes = array3;
						proxyGenerationResult.Fingerprint = array2;
						ILobSystemStruct lobSystem2 = getAppServerLob(val);
						if (!ProxyAssemblyCache.Value.SetProxyAssembly(lobSystem2, proxyGenerationResult))
						{
							context.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_LobSystemAdmin_IgnoringProxy"), new object[1] { text }));
						}
					}
					else
					{
						xmlReader.ReadElementString();
					}
				}
			}
			else if (xmlReader.Name.Equals("Proxy"))
			{
				xmlReader.Skip();
			}
			while (!xmlReader.Name.Equals("LobSystemInstances") && !xmlReader.Name.Equals("Entities") && xmlReader.Name.Equals("LobSystem") && xmlReader.NodeType == XmlNodeType.EndElement && !xmlReader.EOF)
			{
				xmlReader.Read();
			}
			ReadChildren(xmlReader, val, context, packageContents, readLobSystemInstancesDelegate, readEntitiesDelegate);
			if (xmlReader.NodeType != XmlNodeType.Element && xmlReader.NodeType != XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			return val;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UnexpectedNameOrNamespace"), "LobSystem", MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents), (xmlReader.Name != null) ? xmlReader.Name : "<null>", (xmlReader.NamespaceURI != null) ? xmlReader.NamespaceURI : "<null>"));
	}

	private static void ReadChildren<TLobSystem, TLobSystemInstance, TEntity>(XmlReader xmlReader, TLobSystem lobSystem, ParseContext context, PackageContents packageContents, ReadChildData<TLobSystem, TLobSystemInstance> readLobSystemInstancesDelegate, ReadChildData<TLobSystem, TEntity> readEntitiesDelegate)
	{
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name.Equals("LobSystemInstances"))
		{
			xmlReader.Read();
			do
			{
				readLobSystemInstancesDelegate(lobSystem);
			}
			while (xmlReader.Name.Equals("LobSystemInstance") && xmlReader.NodeType == XmlNodeType.Element);
			if (xmlReader.Name.Equals("LobSystemInstances") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
		}
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name.Equals("Entities"))
		{
			xmlReader.Read();
			do
			{
				readEntitiesDelegate(lobSystem);
			}
			while (xmlReader.Name.Equals("Entity") && xmlReader.NodeType == XmlNodeType.Element);
			if (xmlReader.Name.Equals("Entities") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
				xmlReader.Read();
			}
		}
	}

	internal static TLobSystem MergeXml<TLobSystem, TLobSystemInstance, TEntity>(XmlReader xmlReader, ParseContext context, PackageContents packageContents, FindMetadataObject<TLobSystem> findLobSystemDelegate, ReadResources<TLobSystem> postMergeDelegate, ReadChildData<TLobSystem, TLobSystemInstance> readLobSystemInstancesDelegate, ReadChildData<TLobSystem, TEntity> readEntitiesDelegate) where TLobSystem : IParseContextLobSystem
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_MergeXml_CannotHaveModel"), "packageContents");
		}
		TLobSystem val = default(TLobSystem);
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name != null && xmlReader.Name.Equals("LobSystem") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals(MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents)))
		{
			string text = MetadataObjectParser.ReadXmlName(xmlReader, context);
			val = findLobSystemDelegate(text);
			if (val == null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObject_ModelMismatch"), new object[2]
				{
					typeof(TLobSystem).Name,
					text
				}));
			}
			xmlReader.Read();
			postMergeDelegate(val);
			ReadChildren(xmlReader, val, context, packageContents, readLobSystemInstancesDelegate, readEntitiesDelegate);
			return val;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_ApplicationRegistry_PackageRootInvalid"), "LobSystem", MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents), xmlReader.Name, xmlReader.NamespaceURI));
	}
}
