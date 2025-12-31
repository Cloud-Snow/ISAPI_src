using System;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class MethodInstance : AccessControlledMetadataObject, IMethodInstance, IAccessControlledMetadataObject, IMetadataObject, IMetadataStruct, IParseContextMethodInstance, IParseContextMetadataObject
{
	private Method method;

	private MethodInstanceType stereotype;

	private TypeDescriptor returnTypeDescriptor;

	private bool isDefault;

	public MethodInstanceType MethodInstanceType => stereotype;

	public bool HasReturnTypeDescriptor => returnTypeDescriptor != null;

	public bool IsDefault => isDefault;

	internal MethodInstance(string name, IDynamicMetadataProvider provider, MethodInstanceType stereotype, Method method, TypeDescriptor returnTypeDescriptor, bool isDefault)
		: base(name, provider)
	{
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		this.method = method;
		this.returnTypeDescriptor = returnTypeDescriptor;
		this.stereotype = stereotype;
		this.isDefault = isDefault;
	}

	public IMethod GetMethod()
	{
		return method;
	}

	public ITypeDescriptor GetReturnTypeDescriptor()
	{
		if (returnTypeDescriptor == null && base.DynamicMetadataProvider != null)
		{
			returnTypeDescriptor = base.DynamicMetadataProvider.GetReturnTypeDescriptor(this);
		}
		return returnTypeDescriptor;
	}

	internal void SetReturnTypeDescriptor(TypeDescriptor returnTD)
	{
		returnTypeDescriptor = returnTD;
	}

	public IFilterCollection GetFilters()
	{
		return GetMethod().GetFilters(this);
	}

	internal static MethodInstance ReadXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_ReadXml_NeedsModel"), "packageContents");
		}
		return MethodInstanceParser.ReadXml(xmlReader, parseContext, packageContents, delegate(string returnParameterName)
		{
			foreach (IParameter parameter in method.GetParameters())
			{
				if (parameter.Name.Equals(returnParameterName))
				{
					return (Parameter)parameter;
				}
			}
			return (Parameter)null;
		}, delegate(string returnTypeDescriptorName, Parameter returnParameter)
		{
			if (string.IsNullOrEmpty(returnTypeDescriptorName))
			{
				return (TypeDescriptor)returnParameter.GetRootTypeDescriptor();
			}
			if (returnTypeDescriptorName[0] == '\0')
			{
				returnTypeDescriptorName = returnTypeDescriptorName.Substring(1);
				ITypeDescriptorCollection typeDescriptorsRecursive = ((ITypeDescriptorInternal)returnParameter.GetRootTypeDescriptor()).GetTypeDescriptorsRecursive((ITypeDescriptor td) => td.Name.Equals(returnTypeDescriptorName));
				if (typeDescriptorsRecursive.Count != 1)
				{
					throw new MetadataObjectNotFoundException(typeof(TypeDescriptor), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptorAdmin_NotFoundByNameAndLevel"), new object[2] { "?", returnTypeDescriptorName }), ExceptionHelper.Instance);
				}
				return (TypeDescriptor)typeDescriptorsRecursive[0];
			}
			ITypeDescriptor typeDescriptorByDotNotation = FieldValueHelpers.GetTypeDescriptorByDotNotation(returnParameter.GetRootTypeDescriptor(), returnTypeDescriptorName, null);
			return typeDescriptorByDotNotation as TypeDescriptor;
		}, delegate(string name, string displayName, bool isCached, TypeDescriptor returnTypeDescriptor, MethodInstanceType miType, bool isDefault)
		{
			MethodInstance methodInstance = new MethodInstance(name, null, miType, method, returnTypeDescriptor, isDefault);
			methodInstance.SetDefaultDisplayName((displayName != null) ? displayName : name);
			return methodInstance;
		}, delegate(MethodInstance methodInstance)
		{
			methodInstance.ReadResources(xmlReader, parseContext, packageContents);
		}, delegate
		{
			IFilterDescriptorCollection filterDescriptors = method.GetFilterDescriptors();
			foreach (FilterDescriptor item in filterDescriptors)
			{
				if (item.Type == FilterType.Limit)
				{
					return true;
				}
			}
			return false;
		});
	}

	internal static MethodInstance MergeXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_MergeXml_CannotHaveModel"), "packageContents");
		}
		return MethodInstanceParser.MergeXml(xmlReader, parseContext, packageContents, delegate(string name)
		{
			IMethodInstance value = null;
			method.GetMethodInstances().TryGetValue(name, out value);
			return (MethodInstance)value;
		}, delegate(MethodInstance methodInstance)
		{
			methodInstance.ReadResources(xmlReader, parseContext, packageContents);
		});
	}
}
