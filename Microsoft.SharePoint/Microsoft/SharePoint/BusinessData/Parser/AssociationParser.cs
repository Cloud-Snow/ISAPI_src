using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Constants;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Parser;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class AssociationParser
{
	internal delegate TEntity FindEntity<TEntity>(string name, string @namespace);

	internal delegate TAssociation CreateAssociation<TAssociation, TTypeDescriptor, TEntity>(string name, string displayName, bool isCached, MethodInstanceType miType, TTypeDescriptor returnTypeDescriptor, TEntity destination, TEntity[] sources);

	internal delegate void AppendLocalizedDisplayNamesPropertiesAndSecurity<TAssociation>(TAssociation association, IDictionary locNames, IDictionary properties, IAccessControlList acl);

	internal static TAssociation ReadXml<TAssociation, TTypeDescriptor, TEntity2, TEntity, TParameter>(XmlReader xmlReader, ParseContext context, PackageContents packageContents, FindEntity<TEntity> findEntity, FindMetadataObject<TParameter> findReturnParameterDelegate, FindMetadataObjectFromSource<TParameter, TTypeDescriptor> findReturnTypeDescriptorDelegate, CreateAssociation<TAssociation, TTypeDescriptor, TEntity> creationDelegate, AppendLocalizedDisplayNamesPropertiesAndSecurity<TAssociation> postCreationDelegate) where TEntity2 : IParseContextMetadataObject
	{
		TAssociation val = default(TAssociation);
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name != null && xmlReader.Name.Equals("Association") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals(MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents)))
		{
			string text = MetadataObjectParser.ReadXmlName(xmlReader, context);
			string displayName = MetadataObjectParser.ReadXmlDisplayName(xmlReader, context);
			bool isCached = MetadataObjectParser.ReadXmlIsCached(xmlReader, context);
			string attribute = xmlReader.GetAttribute("Type");
			if (attribute == null)
			{
				MetadataObjectParser.ResolveMissingAttribute("Type", xmlReader, context);
			}
			MethodInstanceType methodInstanceType = (MethodInstanceType)Enum.Parse(typeof(MethodInstanceType), attribute);
			if (methodInstanceType != MethodInstanceType.AssociationNavigator && methodInstanceType != MethodInstanceType.Associator && methodInstanceType != MethodInstanceType.Disassociator && methodInstanceType != MethodInstanceType.BulkAssociatedIdEnumerator && methodInstanceType != MethodInstanceType.BulkAssociationNavigator)
			{
				throw new PackageFormatException(Resources.ResourceManager.GetString("ApplicationRegistry_AssociationAdmin_BadStereotype"), context);
			}
			string attribute2 = xmlReader.GetAttribute("ReturnParameterName");
			if (attribute2 == null && methodInstanceType == MethodInstanceType.AssociationNavigator)
			{
				MetadataObjectParser.ResolveMissingAttribute("ReturnParameterName", xmlReader, context);
			}
			string attribute3 = xmlReader.GetAttribute("ReturnTypeDescriptorName");
			string text2 = xmlReader.GetAttribute("ReturnTypeDescriptorPath");
			xmlReader.Read();
			IDictionary dictionary = new HybridDictionary();
			MetadataObjectParser.ReadXmlLocalizedNames(xmlReader, context, (packageContents & PackageContents.LocalizedNames) == PackageContents.LocalizedNames, dictionary);
			IDictionary dictionary2 = new HybridDictionary();
			MetadataObjectParser.ReadXmlProperties(xmlReader, context, (packageContents & PackageContents.Properties) == PackageContents.Properties, dictionary2, text, typeof(TAssociation));
			IAccessControlList acl = AccessControlListParser.ReadXml(xmlReader, context, (packageContents & PackageContents.Permissions) != PackageContents.Permissions);
			IList<TEntity> sources = GetSources(xmlReader, context, findEntity);
			TEntity destination = GetDestination(xmlReader, context, findEntity);
			TParameter val2 = findReturnParameterDelegate(attribute2);
			TTypeDescriptor returnTypeDescriptor = default(TTypeDescriptor);
			if (val2 != null)
			{
				if (!string.IsNullOrEmpty(attribute3))
				{
					context.AddError(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceParser_ReturnTypeDescriptorNameDeprecated"));
				}
				if (string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(attribute3))
				{
					text2 = string.Format(CultureInfo.InvariantCulture, "\0{0}", new object[1] { attribute3 });
				}
				returnTypeDescriptor = findReturnTypeDescriptorDelegate(text2, val2);
			}
			TEntity[] array = new TEntity[sources.Count];
			sources.CopyTo(array, 0);
			val = creationDelegate(text, displayName, isCached, methodInstanceType, returnTypeDescriptor, destination, array);
			postCreationDelegate(val, dictionary, dictionary2, acl);
			xmlReader.Read();
			if (xmlReader.NodeType != XmlNodeType.Element && xmlReader.NodeType != XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			return val;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UnexpectedNameOrNamespace"), "Association", MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents), (xmlReader.Name != null) ? xmlReader.Name : "<null>", (xmlReader.NamespaceURI != null) ? xmlReader.NamespaceURI : "<null>"));
	}

	private static TEntity GetDestination<TEntity>(XmlReader xmlReader, ParseContext context, FindEntity<TEntity> findEntity)
	{
		TEntity result = default(TEntity);
		if (xmlReader.Name.Equals("DestinationEntity"))
		{
			string attribute = xmlReader.GetAttribute("Name");
			if (attribute == null)
			{
				MetadataObjectParser.ResolveMissingAttribute("Name", xmlReader, context);
			}
			string attribute2 = xmlReader.GetAttribute("Namespace");
			if (attribute2 == null)
			{
				MetadataObjectParser.ResolveMissingAttribute("Namespace", xmlReader, context);
			}
			result = findEntity(attribute, attribute2);
			xmlReader.Read();
			if (xmlReader.Name.Equals("DestinationEntity") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
		}
		return result;
	}

	private static IList<TEntity> GetSources<TEntity>(XmlReader xmlReader, ParseContext context, FindEntity<TEntity> findEntity)
	{
		IList<TEntity> list = new List<TEntity>();
		while (xmlReader.Name.Equals("SourceEntity"))
		{
			string attribute = xmlReader.GetAttribute("Name");
			if (attribute == null)
			{
				MetadataObjectParser.ResolveMissingAttribute("Name", xmlReader, context);
			}
			string attribute2 = xmlReader.GetAttribute("Namespace");
			if (attribute2 == null)
			{
				MetadataObjectParser.ResolveMissingAttribute("Namespace", xmlReader, context);
			}
			list.Add(findEntity(attribute, attribute2));
			xmlReader.Read();
			if (xmlReader.Name.Equals("SourceEntity") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
		}
		return list;
	}

	public static TAssociation MergeXml<TAssociation>(XmlReader xmlReader, ParseContext context, PackageContents packageContents, FindMetadataObject<TAssociation> findAssociationDelegate, ReadResources<TAssociation> postMergeDelegate)
	{
		TAssociation val = default(TAssociation);
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name != null && xmlReader.Name.Equals("Association") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals(MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents)))
		{
			string text = MetadataObjectParser.ReadXmlName(xmlReader, context);
			val = findAssociationDelegate(text);
			if (val == null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObject_ModelMismatch"), new object[2]
				{
					typeof(TAssociation).Name,
					text
				}));
			}
			xmlReader.Read();
			postMergeDelegate(val);
			if (xmlReader.Name.Equals("Association") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			return val;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UnexpectedNameOrNamespace"), "Association", MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents), (xmlReader.Name != null) ? xmlReader.Name : "<null>", (xmlReader.NamespaceURI != null) ? xmlReader.NamespaceURI : "<null>"));
	}
}
