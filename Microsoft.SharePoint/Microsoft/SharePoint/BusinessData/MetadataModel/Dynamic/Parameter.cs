using System;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class Parameter : MetadataObject, IParameterInternal, IParameter, IMetadataObject, IMetadataStruct
{
	private DirectionType direction;

	private byte ordinalNumber;

	private ITypeReflector typeReflector;

	private Method method;

	private TypeDescriptor rootTypeDescriptor;

	public DirectionType Direction => direction;

	public byte OrdinalNumber => ordinalNumber;

	public ITypeReflector TypeReflector => typeReflector;

	internal Parameter(string name, IDynamicMetadataProvider provider, DirectionType direction, ITypeReflector typeReflector, Method method)
		: base(name, provider)
	{
		if (typeReflector == null)
		{
			throw new ArgumentNullException("typeReflector");
		}
		if (method == null)
		{
			throw new ArgumentNullException("method");
		}
		this.direction = direction;
		ordinalNumber = Convert.ToByte(method.GetParameters().Count);
		this.typeReflector = typeReflector;
		this.method = method;
		_ = 4;
	}

	public IMethod GetMethod()
	{
		return method;
	}

	public ITypeDescriptor GetRootTypeDescriptor()
	{
		return rootTypeDescriptor;
	}

	internal void SetRootTypeDescriptor(TypeDescriptor root)
	{
		rootTypeDescriptor = root;
		ILobSystem lobSystem = method.GetDataClass().GetLobSystem();
		if (((ITypeDescriptorInternal)root).DoesChildrenContainRules || ((ITypeDescriptorInternal)root).Rules != null || RuleInterpretingTypeReflector.HasRulesForSystem(lobSystem, lobSystem.GetProperties()))
		{
			typeReflector = new RuleInterpretingTypeReflector(typeReflector, lobSystem, lobSystem.GetProperties());
		}
	}

	public object CreateDefaultInstance(IMethodInstance forMethodInstance)
	{
		return ParameterRuntime.Instance.CreateDefaultInstance(this, forMethodInstance);
	}

	object IParameterInternal.CreateDefaultInstanceInternal(IMethodInstance forMethodInstance)
	{
		return ParameterRuntime.Instance.CreateDefaultInstanceInternal(this, forMethodInstance);
	}

	internal static Parameter ReadXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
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
		return ParameterParser.ReadXml(xmlReader, parseContext, packageContents, delegate(string name, string displayName, bool isCached, DirectionType directionType)
		{
			ITypeReflector typeReflector = DataClassRuntime.Instance.GetSystemUtility(method.GetDataClass().GetLobSystem()).DefaultTypeReflector;
			if (typeReflector == null)
			{
				typeReflector = DotNetTypeReflector.Instance;
			}
			Parameter parameter = new Parameter(name, null, directionType, typeReflector, method);
			parameter.SetDefaultDisplayName((displayName != null) ? displayName : name);
			return parameter;
		}, delegate(Parameter parameter)
		{
			parameter.ReadResources(xmlReader, parseContext, packageContents);
		}, delegate(Parameter parameter3)
		{
			TypeDescriptor result = TypeDescriptor.ReadXml(xmlReader, parseContext, parameter3, null, packageContents, metadataCatalog);
			parameter3.SetRootTypeDescriptor(result);
			return result;
		});
	}

	protected override void ReadResources(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents)
	{
		base.ReadResources(xmlReader, parseContext, packageContents);
	}

	internal static Parameter MergeXml(XmlReader xmlReader, ParseContext parseContext, Method method, PackageContents packageContents, IMetadataCatalog metadataCatalog)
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
		return ParameterParser.MergeXml(xmlReader, parseContext, packageContents, delegate(string name)
		{
			foreach (IParameter parameter in method.GetParameters())
			{
				if (parameter.Name.Equals(name))
				{
					return (Parameter)parameter;
				}
			}
			return (Parameter)null;
		}, delegate(Parameter parameter)
		{
			parameter.ReadResources(xmlReader, parseContext, packageContents);
		}, (Parameter parameter3) => TypeDescriptor.MergeXml(xmlReader, parseContext, parameter3, null, packageContents, metadataCatalog));
	}
}
