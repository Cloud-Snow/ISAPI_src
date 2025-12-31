using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class FilterDescriptor : MetadataObject, IFilterDescriptor, IMetadataObject, IMetadataStruct, IFilterDescriptorInternal
{
	private FilterType filterType;

	private Type filterImplType;

	private Method method;

	private Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection typeDescriptors;

	private string filterField;

	public FilterType Type => filterType;

	public Type FilterType
	{
		get
		{
			if (filterImplType == null)
			{
				switch (Type)
				{
				case Microsoft.BusinessData.MetadataModel.FilterType.Comparison:
					filterImplType = typeof(ComparisonFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.LastId:
					filterImplType = typeof(LastIdFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Limit:
					filterImplType = typeof(LimitFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.PageNumber:
					filterImplType = typeof(PageNumberFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Password:
					filterImplType = typeof(PasswordCredentialFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.SsoTicket:
					filterImplType = typeof(SsoTicketFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.UserContext:
					filterImplType = typeof(UserContextFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Username:
					filterImplType = typeof(UsernameCredentialFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.UserProfile:
					filterImplType = typeof(UserProfileFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Wildcard:
					filterImplType = typeof(WildcardFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Input:
					filterImplType = typeof(InputFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.InputOutput:
					filterImplType = typeof(InputOutputFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Output:
					filterImplType = typeof(OutputFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Batching:
					filterImplType = typeof(BatchingFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.BatchingTermination:
					filterImplType = typeof(BatchingTerminationFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Timestamp:
					filterImplType = typeof(TimestampFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.UserCulture:
					filterImplType = typeof(UserCultureFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.ActivityId:
					filterImplType = typeof(ActivityIdFilter);
					break;
				case Microsoft.BusinessData.MetadataModel.FilterType.Sorting:
					filterImplType = typeof(SortingFilter);
					break;
				}
			}
			return filterImplType;
		}
	}

	public string FilterField => filterField;

	internal FilterDescriptor(string name, IDynamicMetadataProvider provider, FilterType filterType, string filterField, Method method)
		: base(name, provider)
	{
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		this.filterType = filterType;
		this.method = method;
		this.filterField = filterField;
	}

	public IMethod GetMethod()
	{
		return method;
	}

	public ITypeDescriptorCollection GetTypeDescriptors()
	{
		if (typeDescriptors == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				typeDescriptors = base.DynamicMetadataProvider.GetFilterDescriptorTypeDescriptors(this);
			}
			else
			{
				typeDescriptors = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection();
			}
		}
		return typeDescriptors;
	}

	internal void AddTypeDescriptor(ITypeDescriptor typeDescriptor)
	{
		Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection typeDescriptorCollection = GetTypeDescriptors() as Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection;
		if (typeDescriptorCollection == null)
		{
			typeDescriptorCollection = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection();
			if (typeDescriptors != null)
			{
				foreach (ITypeDescriptor typeDescriptor2 in typeDescriptors)
				{
					typeDescriptorCollection.Add(typeDescriptor2);
				}
			}
			typeDescriptors = typeDescriptorCollection;
		}
		typeDescriptorCollection.Add(typeDescriptor);
	}

	string IFilterDescriptorInternal.GetSystemWildcardCharacter()
	{
		string result = "*";
		INamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
		if (namedPropertyDictionary.ContainsKey("WildcardCharacter"))
		{
			result = namedPropertyDictionary["WildcardCharacter"] as string;
			result = result.Trim();
		}
		return result;
	}

	string IFilterDescriptorInternal.GetSystemWildcardCharacterEscapeFormat()
	{
		string result = "\\{0}";
		INamedPropertyDictionary namedPropertyDictionary = GetMethod().GetDataClass().GetLobSystem().GetProperties();
		if (namedPropertyDictionary.ContainsKey("WildcardCharacterEscapeFormat"))
		{
			result = namedPropertyDictionary["WildcardCharacterEscapeFormat"] as string;
			result = result.Trim();
		}
		return result;
	}

	internal static FilterDescriptor ReadXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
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
		return FilterDescriptorParser.ReadXml(xmlReader, parseContext, packageContents, delegate(string name, string displayName, bool isCached, FilterType type, string filterField)
		{
			FilterDescriptor filterDescriptor = new FilterDescriptor(name, null, type, filterField, method);
			filterDescriptor.SetDefaultDisplayName((displayName != null) ? displayName : name);
			return filterDescriptor;
		}, delegate(FilterDescriptor filterDescriptor)
		{
			filterDescriptor.ReadResources(xmlReader, parseContext, packageContents);
		});
	}

	internal static FilterDescriptor MergeXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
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
		return FilterDescriptorParser.MergeXml(xmlReader, parseContext, packageContents, delegate(string name)
		{
			foreach (IFilterDescriptor filterDescriptor in method.GetFilterDescriptors())
			{
				if (filterDescriptor.Name.Equals(name))
				{
					return (FilterDescriptor)filterDescriptor;
				}
			}
			return (FilterDescriptor)null;
		}, delegate(FilterDescriptor filterDescriptor)
		{
			filterDescriptor.ReadResources(xmlReader, parseContext, packageContents);
		});
	}
}
