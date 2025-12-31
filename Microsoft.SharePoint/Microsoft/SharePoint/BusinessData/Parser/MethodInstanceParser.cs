using System;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Constants;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Parser;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class MethodInstanceParser
{
	internal delegate TMethodInstance CreateMethodInstance<TMethodInstance, TTypeDescriptor>(string name, string displayName, bool isCached, TTypeDescriptor returnTypeDescriptor, MethodInstanceType methodInstanceType, bool isDefault);

	internal delegate bool ContainsLimitFilter<TMethodInstance>();

	internal static TMethodInstance ReadXml<TMethodInstance, TParameter, TTypeDescriptor>(XmlReader xmlReader, ParseContext context, PackageContents packageContents, FindMetadataObject<TParameter> findReturnParameterDelegate, FindMetadataObjectFromSource<TParameter, TTypeDescriptor> findReturnTypeDescriptorDelegate, CreateMethodInstance<TMethodInstance, TTypeDescriptor> creationDelegate, ReadResources<TMethodInstance> postCreationDelegate, ContainsLimitFilter<TMethodInstance> limitFilterCheckDelegate)
	{
		TMethodInstance val = default(TMethodInstance);
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name != null && xmlReader.Name.Equals("MethodInstance") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals(MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents)))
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
			if (methodInstanceType == MethodInstanceType.AssociationNavigator || methodInstanceType == MethodInstanceType.Associator || methodInstanceType == MethodInstanceType.Disassociator || methodInstanceType == MethodInstanceType.BulkAssociatedIdEnumerator || methodInstanceType == MethodInstanceType.BulkAssociationNavigator)
			{
				throw new PackageFormatException(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceCollectionAdmin_AssociationRequiresSourcesAndDestination"), context);
			}
			string attribute2 = xmlReader.GetAttribute("Default");
			bool isDefault = !string.IsNullOrEmpty(attribute2) && XmlConvert.ToBoolean(attribute2);
			string attribute3 = xmlReader.GetAttribute("ReturnParameterName");
			TParameter val2 = findReturnParameterDelegate(attribute3);
			if (attribute3 != null && val2 == null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_MethodInstance_csI0"), new object[2] { attribute3, text }));
			}
			TTypeDescriptor returnTypeDescriptor = default(TTypeDescriptor);
			if (val2 != null)
			{
				string attribute4 = xmlReader.GetAttribute("ReturnTypeDescriptorName");
				string text2 = xmlReader.GetAttribute("ReturnTypeDescriptorPath");
				if (!string.IsNullOrEmpty(attribute4))
				{
					context.AddError(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceParser_ReturnTypeDescriptorNameDeprecated"));
				}
				if (string.IsNullOrEmpty(text2) && !string.IsNullOrEmpty(attribute4))
				{
					text2 = string.Format(CultureInfo.InvariantCulture, "\0{0}", new object[1] { attribute4 });
				}
				returnTypeDescriptor = findReturnTypeDescriptorDelegate(text2, val2);
			}
			val = creationDelegate(text, displayName, isCached, returnTypeDescriptor, methodInstanceType, isDefault);
			xmlReader.Read();
			if (methodInstanceType == MethodInstanceType.Finder && (packageContents & PackageContents.Model) == PackageContents.Model && !limitFilterCheckDelegate())
			{
				context.AddError(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceParser_NoLimitFilterForFinder"), new object[2]
				{
					methodInstanceType.ToString(),
					text
				}));
			}
			postCreationDelegate(val);
			if (xmlReader.Name.Equals("MethodInstance") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			if (xmlReader.NodeType != XmlNodeType.Element && xmlReader.NodeType != XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			return val;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UnexpectedNameOrNamespace"), "MethodInstance", MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents), (xmlReader.Name != null) ? xmlReader.Name : "<null>", (xmlReader.NamespaceURI != null) ? xmlReader.NamespaceURI : "<null>"));
	}

	public static TMethodInstance MergeXml<TMethodInstance>(XmlReader xmlReader, ParseContext context, PackageContents packageContents, FindMetadataObject<TMethodInstance> findMethodInstanceDelegate, ReadResources<TMethodInstance> postMergeDelegate)
	{
		TMethodInstance val = default(TMethodInstance);
		while (xmlReader.NodeType != XmlNodeType.Element && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.Name != null && xmlReader.Name.Equals("MethodInstance") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals(MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents)))
		{
			string text = MetadataObjectParser.ReadXmlName(xmlReader, context);
			val = findMethodInstanceDelegate(text);
			if (val == null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObject_ModelMismatch"), new object[2]
				{
					typeof(TMethodInstance).Name,
					text
				}));
			}
			xmlReader.Read();
			postMergeDelegate(val);
			if (xmlReader.Name.Equals("MethodInstance") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			if (xmlReader.NodeType != XmlNodeType.Element && xmlReader.NodeType != XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
			return val;
		}
		throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_UnexpectedNameOrNamespace"), "MethodInstance", MetadataCatalogConstants.GetElementNamespaceForPackageContents(packageContents), (xmlReader.Name != null) ? xmlReader.Name : "<null>", (xmlReader.NamespaceURI != null) ? xmlReader.NamespaceURI : "<null>"));
	}
}
