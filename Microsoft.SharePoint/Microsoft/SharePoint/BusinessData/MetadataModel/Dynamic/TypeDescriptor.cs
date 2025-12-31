using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Parser;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Dynamic;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class TypeDescriptor : MetadataObject, ITypeDescriptor, IMetadataObject, IMetadataStruct, ITypeDescriptorInternal, IParseContextTypeDescriptor, IParseContextMetadataObject
{
	private string typeName;

	private string lobName;

	private short flags;

	private Parameter parameter;

	private TypeDescriptor parent;

	private FilterDescriptor filterDescriptor;

	private IIdentifierReference identifierUnion;

	private IAssociationReference associationUnion;

	private Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection childTypeDescriptors;

	private IDictionary<long, object> defaultValuesByMethodInstanceId;

	private MemberInfo memberInfo;

	private Type resolvedType;

	private InterpretedRule[] rules;

	private object syncRoot = new object();

	public string TypeName => typeName;

	public string InterpretedTypeName => typeName;

	public string LobName => lobName;

	public bool IsReadOnly => (Flags & TypeDescriptorFlags.ReadOnly) == TypeDescriptorFlags.ReadOnly;

	public bool ContainsReadOnly => (short)(flags & 0x1000) == 4096;

	public TypeDescriptorFlags Flags => (TypeDescriptorFlags)flags;

	public bool IsCollection => (short)(flags & 8) == 8;

	public bool IsSortInput => (short)(flags & 0x40) == 64;

	public bool ContainsIdentifier => (short)(flags & 0x4000) == 16384;

	public bool ContainsFilterDescriptor => (short)(flags & 0x2000) == 8192;

	public bool IsIdentifierSet
	{
		get
		{
			if (identifierUnion != null)
			{
				if (associationUnion != null && !IsAssociationSet)
				{
					return false;
				}
				if (identifierUnion is IIdentifier)
				{
					return true;
				}
				lock (syncRoot)
				{
					if (identifierUnion is UnboundIdentifierReference unboundIdentifierReference)
					{
						if (unboundIdentifierReference.TryBind(GetParameter().GetMethod().GetDataClass().Catalog, out var identifier))
						{
							CheckIdentifierType(identifier);
							identifierUnion = (IIdentifierReference)identifier;
							return true;
						}
						return false;
					}
				}
				return identifierUnion is IIdentifier;
			}
			return false;
		}
	}

	public bool IsFilterDescriptorSet => filterDescriptor != null;

	public bool IsAssociationSet
	{
		get
		{
			if (associationUnion != null)
			{
				if (associationUnion is IAssociation)
				{
					return true;
				}
				lock (syncRoot)
				{
					if (associationUnion is UnboundAssociationReference unboundAssociationReference)
					{
						if (unboundAssociationReference.TryBind(GetParameter().GetMethod().GetDataClass().Catalog, out var association))
						{
							associationUnion = (IAssociationReference)association;
							return true;
						}
						return false;
					}
				}
				return associationUnion is IAssociation;
			}
			return false;
		}
	}

	MemberInfo ITypeDescriptorInternal.ReflectionMemberInfo
	{
		get
		{
			return memberInfo;
		}
		set
		{
			memberInfo = value;
		}
	}

	Type ITypeDescriptorInternal.ResolvedType
	{
		get
		{
			return resolvedType;
		}
		set
		{
			resolvedType = value;
		}
	}

	InterpretedRule[] ITypeDescriptorInternal.Rules
	{
		get
		{
			return rules;
		}
		set
		{
			rules = value;
		}
	}

	bool ITypeDescriptorInternal.DoesChildrenContainRules => (short)(flags & 0x800) == 2048;

	internal TypeDescriptor(string name, IDynamicMetadataProvider provider, string typeName, string lobName, TypeDescriptorFlags flags, Parameter parameter, TypeDescriptor parent, FilterDescriptor filterDescriptor, IIdentifierReference unboundIdentifierReference, IAssociationReference associationUnion)
		: base(name, provider)
	{
		if (parameter == null)
		{
			throw new ArgumentNullException("parameter");
		}
		if (string.IsNullOrEmpty(typeName))
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_BadTypeName"), "typeName");
		}
		if ((int)((uint)flags & 0xFC00u) > 0)
		{
			throw new ArgumentOutOfRangeException("flags");
		}
		if (associationUnion != null && !(associationUnion is IAssociation) && !(associationUnion is UnboundAssociationReference))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_BadAssociationUnion")), "associationUnion");
		}
		this.typeName = string.Intern(typeName);
		if (lobName != null)
		{
			this.lobName = string.Intern(lobName);
		}
		else
		{
			this.lobName = string.Intern(name);
		}
		this.flags = (short)flags;
		this.parameter = parameter;
		this.parent = parent;
		this.filterDescriptor = filterDescriptor;
		identifierUnion = unboundIdentifierReference;
		this.associationUnion = associationUnion;
		Initialize(parameter);
	}

	public IParameter GetParameter()
	{
		return parameter;
	}

	public ITypeDescriptorCollection GetChildTypeDescriptors()
	{
		if (childTypeDescriptors == null)
		{
			if (base.DynamicMetadataProvider != null)
			{
				childTypeDescriptors = base.DynamicMetadataProvider.GetChildTypeDescriptors(this);
			}
			else
			{
				childTypeDescriptors = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection();
			}
		}
		return childTypeDescriptors;
	}

	public IIdentifier GetIdentifier()
	{
		if (identifierUnion != null)
		{
			if (identifierUnion is IIdentifier result)
			{
				return result;
			}
			lock (syncRoot)
			{
				if (identifierUnion is UnboundIdentifierReference unboundIdentifierReference)
				{
					IIdentifier identifier = unboundIdentifierReference.Bind(GetParameter().GetMethod().GetDataClass().Catalog);
					CheckIdentifierType(identifier);
					identifierUnion = (IIdentifierReference)identifier;
					return identifier;
				}
				if (identifierUnion is IIdentifier result2)
				{
					return result2;
				}
			}
			throw new InvalidProgramException();
		}
		throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_TypeDescriptor_cs0"));
	}

	private void CheckIdentifierType(IIdentifier resolvedId)
	{
		Type dotNetType = parameter.TypeReflector.GetDotNetType(this);
		if (!resolvedId.IdentifierType.IsAssignableFrom(dotNetType) && (!dotNetType.IsGenericType || !dotNetType.GetGenericTypeDefinition().Equals(typeof(Nullable<>)) || !resolvedId.IdentifierType.IsAssignableFrom(dotNetType.GetGenericArguments()[0])))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_IdentifierTypeDoesNotMatchTypeDescriptorType2"), base.Name, parameter.Name, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name, parameter.GetMethod().GetDataClass().Namespace, resolvedId.IdentifierType.FullName, dotNetType.FullName), "typeName");
		}
	}

	public IFilterDescriptor GetFilterDescriptor()
	{
		if (filterDescriptor != null)
		{
			return filterDescriptor;
		}
		throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_TypeDescriptor_cs1"));
	}

	public IAssociation GetAssociation()
	{
		if (associationUnion != null)
		{
			if (associationUnion is IAssociation result)
			{
				return result;
			}
			lock (syncRoot)
			{
				if (associationUnion is UnboundAssociationReference unboundAssociationReference)
				{
					IAssociation association = unboundAssociationReference.Bind(GetParameter().GetMethod().GetDataClass().Catalog);
					associationUnion = (IAssociationReference)association;
					return association;
				}
				if (associationUnion is IAssociation result2)
				{
					return result2;
				}
			}
			throw new InvalidProgramException();
		}
		throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_NoAssociation"), new object[3]
		{
			base.Name,
			GetParameter().Name,
			GetParameter().GetMethod().Name
		}));
	}

	public ITypeDescriptor GetParentTypeDescriptor()
	{
		if (parent != null)
		{
			return parent;
		}
		throw new MetadataObjectNotFoundException(typeof(TypeDescriptor), "ParentTypeDescriptor", ExceptionHelper.Instance);
	}

	public bool IsRoot()
	{
		return parent == null;
	}

	public bool IsLeaf()
	{
		if (childTypeDescriptors != null)
		{
			return childTypeDescriptors.Count == 0;
		}
		return true;
	}

	public bool TryGetDefaultValue(IMethodInstance forMethodInstance, out object value)
	{
		if (forMethodInstance == null)
		{
			throw new ArgumentNullException("forMethodInstance");
		}
		if (defaultValuesByMethodInstanceId == null && base.DynamicMetadataProvider != null)
		{
			defaultValuesByMethodInstanceId = base.DynamicMetadataProvider.GetDefaultValues(this);
		}
		if (defaultValuesByMethodInstanceId != null)
		{
			return defaultValuesByMethodInstanceId.TryGetValue((uint)forMethodInstance.Id, out value);
		}
		value = null;
		return false;
	}

	internal void SetDefaultValue(IMethodInstance forMethodInstance, object value)
	{
		if (defaultValuesByMethodInstanceId == null && base.DynamicMetadataProvider != null)
		{
			defaultValuesByMethodInstanceId = base.DynamicMetadataProvider.GetDefaultValues(this);
		}
		if (defaultValuesByMethodInstanceId == null)
		{
			defaultValuesByMethodInstanceId = new Dictionary<long, object>();
		}
		defaultValuesByMethodInstanceId[(uint)forMethodInstance.Id] = value;
	}

	ITypeDescriptorCollection ITypeDescriptorInternal.GetTypeDescriptorsWithIdentifiers()
	{
		return TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(this);
	}

	ITypeDescriptorCollection ITypeDescriptorInternal.GetTypeDescriptorsRecursive()
	{
		return TypeDescriptorRuntime.Instance.GetTypeDescriptorsRecursive(this);
	}

	ITypeDescriptorCollection ITypeDescriptorInternal.GetTypeDescriptorsRecursive(Filter filterDelegate)
	{
		return TypeDescriptorRuntime.Instance.GetTypeDescriptorsRecursive(this, filterDelegate);
	}

	ITypeDescriptorCollection ITypeDescriptorInternal.GetLeaves()
	{
		return TypeDescriptorRuntime.Instance.GetTypeDescriptorsRecursive(this, (ITypeDescriptor candidate) => base.Id == candidate.Id || candidate.IsLeaf());
	}

	internal void SetDefaultValue(uint methodInstanceId, object value)
	{
		if (defaultValuesByMethodInstanceId == null && base.DynamicMetadataProvider != null)
		{
			defaultValuesByMethodInstanceId = base.DynamicMetadataProvider.GetDefaultValues(this);
		}
		if (defaultValuesByMethodInstanceId == null)
		{
			defaultValuesByMethodInstanceId = new Dictionary<long, object>();
		}
		defaultValuesByMethodInstanceId[methodInstanceId] = value;
	}

	internal static TypeDescriptor ReadXml(XmlReader xmlReader, ParseContext parseContext, Parameter parameter, TypeDescriptor parent, PackageContents packageContents, IMetadataCatalog metadataCatalog)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (parseContext == null)
		{
			throw new ArgumentNullException("parseContext");
		}
		if (parameter == null)
		{
			throw new ArgumentNullException("parameter");
		}
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_ReadXml_NeedsModel"), "packageContents");
		}
		return TypeDescriptorParser.ReadXml(xmlReader, parseContext, packageContents, parameter, parent, (string identifierEntityNamespace, string identifierEntityName) => BuildEntityReference(identifierEntityNamespace, identifierEntityName, parameter), delegate(string identifierName, IEntityReference entity)
		{
			if (entity is Entity entity2)
			{
				return new UnboundIdentifierReference(identifierName, entity2);
			}
			if (entity is UnboundEntityReference identifierEntityReference)
			{
				return new UnboundIdentifierReference(identifierName, identifierEntityReference);
			}
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_BadIdentifierName"), identifierName, parameter.Name, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name, parameter.GetMethod().GetDataClass().Namespace));
		}, delegate(string filterDescriptorName, Parameter parameter2)
		{
			IMethodInternal methodInternal = parameter2.GetMethod() as IMethodInternal;
			foreach (IFilterDescriptor allFilterDescriptor in methodInternal.GetAllFilterDescriptors())
			{
				if (allFilterDescriptor.Name.Equals(filterDescriptorName))
				{
					return (FilterDescriptor)allFilterDescriptor;
				}
			}
			throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_BadFilterDescriptorName"), filterDescriptorName, parameter2.Name, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name));
		}, (string associationEntityNamespace, string associationEntityName) => BuildEntityReference(associationEntityNamespace, associationEntityName, parameter), delegate(string foreignIdentifierAssociationName, IEntityReference associationEntity)
		{
			if (associationEntity is IEntity entity)
			{
				return new UnboundAssociationReference(foreignIdentifierAssociationName, new UnboundEntityReference(entity.Namespace, entity.Name));
			}
			UnboundEntityReference entityReference = associationEntity as UnboundEntityReference;
			return new UnboundAssociationReference(foreignIdentifierAssociationName, entityReference);
		}, delegate(string name, string displayName, bool isCached, string typeName, string accessorName, TypeDescriptorFlags flags, UnboundIdentifierReference identifier, FilterDescriptor filterDescriptor, IAssociationReference association)
		{
			TypeDescriptor typeDescriptor = new TypeDescriptor(name, null, typeName, accessorName, flags, parameter, parent, filterDescriptor, identifier, association);
			typeDescriptor.SetDefaultDisplayName((displayName != null) ? displayName : name);
			return typeDescriptor;
		}, delegate(TypeDescriptor typeDescriptor, IList<InterpretedRule> rules)
		{
			typeDescriptor.ReadResources(xmlReader, parseContext, packageContents);
			typeDescriptor.ReadXmlInterpreation(xmlReader, parseContext, packageContents, rules);
			typeDescriptor.ReadXmlDefaultValues(xmlReader, parseContext, packageContents);
		}, delegate(Parameter parameter2, TypeDescriptor typeDescriptor2)
		{
			TypeDescriptor typeDescriptor = ReadXml(xmlReader, parseContext, parameter2, typeDescriptor2, packageContents, metadataCatalog);
			typeDescriptor2.AddTypeDescriptor(typeDescriptor);
			return typeDescriptor;
		}, delegate(IList<InterpretedRule> rules, TypeDescriptor td)
		{
			Type type = null;
			type = td.GetParameter().TypeReflector.ResolveDotNetType(td.TypeName, td.GetParameter().GetMethod().GetDataClass()
				.GetLobSystem());
			if (type != null)
			{
				Type type2 = type;
				int num = 0;
				bool flag = false;
				bool flag2 = true;
				do
				{
					if (flag2 && (type == typeof(DateTime) || type == typeof(DateTime?)))
					{
						if (rules.Count <= num || rules[num].GetType() != typeof(DateTimeNormalize))
						{
							rules.Insert(num, new DateTimeNormalize(DateTimeKind.Utc));
							flag = true;
						}
						flag2 = false;
					}
					if (num < rules.Count)
					{
						type2 = type;
						if (!rules[num].CanApplyToType(type))
						{
							parseContext.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_RuleTypeMismatch"), td.Name, td.GetParameter().Name, td.GetParameter().GetMethod().Name, td.GetParameter().GetMethod().GetDataClass()
								.Name, td.GetParameter().GetMethod().GetDataClass()
									.Namespace, num, type.FullName));
								}
								rules[num].ApplyToType(ref type);
								if (type2 != type)
								{
									flag2 = true;
								}
							}
						}
						while (num++ < rules.Count);
						if (flag)
						{
							parseContext.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_DateTimeHasNoRules"), td.Name, td.GetParameter().Name, td.GetParameter().GetMethod().Name, td.GetParameter().GetMethod().GetDataClass()
								.Name, td.GetParameter().GetMethod().GetDataClass()
									.Namespace));
								}
							}
							if (rules.Count > 0)
							{
								InterpretedRule[] array = new InterpretedRule[rules.Count];
								rules.CopyTo(array, 0);
								((ITypeDescriptorInternal)td).Rules = array;
								td.InitializeRules();
							}
							return td;
						});
					}

					internal static TypeDescriptor MergeXml(XmlReader xmlReader, ParseContext parseContext, Parameter parameter, TypeDescriptor parent, PackageContents packageContents, IMetadataCatalog metadataCatalog)
					{
						if (xmlReader == null)
						{
							throw new ArgumentNullException("xmlReader");
						}
						if (parseContext == null)
						{
							throw new ArgumentNullException("parseContext");
						}
						if (parameter == null)
						{
							throw new ArgumentNullException("parameter");
						}
						if (metadataCatalog == null)
						{
							throw new ArgumentNullException("metadataCatalog");
						}
						if ((packageContents & PackageContents.Model) == PackageContents.Model)
						{
							throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_MergeXml_CannotHaveModel"), "packageContents");
						}
						return TypeDescriptorParser.MergeXml(xmlReader, parseContext, packageContents, parameter, parent, (string name) => (TypeDescriptor)parameter.GetRootTypeDescriptor(), delegate(string name)
						{
							foreach (ITypeDescriptor childTypeDescriptor in parent.GetChildTypeDescriptors())
							{
								if (childTypeDescriptor.Name.Equals(name))
								{
									return (TypeDescriptor)childTypeDescriptor;
								}
							}
							return (TypeDescriptor)null;
						}, delegate(TypeDescriptor typeDescriptor, IList<InterpretedRule> rules)
						{
							typeDescriptor.ReadResources(xmlReader, parseContext, packageContents);
							typeDescriptor.ReadXmlDefaultValues(xmlReader, parseContext, packageContents);
						}, (Parameter parameter2, TypeDescriptor typeDescriptor) => MergeXml(xmlReader, parseContext, parameter2, typeDescriptor, packageContents, metadataCatalog));
					}

					internal void ReadXmlDefaultValues(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents)
					{
						TypeDescriptorParser.ReadXmlDefaultValues(xmlReader, parseContext, this, (string typeName, TypeDescriptor typeDescriptor) => typeDescriptor.GetParameter().TypeReflector.ResolveDotNetType(typeName, typeDescriptor.GetParameter().GetMethod().GetDataClass()
							.GetLobSystem()), packageContents);
					}

					internal void ReadXmlInterpreation(XmlReader xmlReader, ParseContext parseContext, PackageContents packageContents, IList<InterpretedRule> inputRules)
					{
						TypeDescriptorParser.ReadXmlInterpretation(xmlReader, parseContext, this, GetParameter().GetMethod().GetDataClass().GetLobSystem(), inputRules, packageContents);
					}

					internal override void ReadXmlProperties(XmlReader xmlReader, ParseContext context, bool commit)
					{
						base.ReadXmlProperties(xmlReader, context, commit);
						if (identifierUnion == null)
						{
							return;
						}
						ITypeDescriptor typeDescriptor = this;
						while (typeDescriptor != null && (typeDescriptor.Flags & TypeDescriptorFlags.IsCollection) != TypeDescriptorFlags.IsCollection)
						{
							foreach (KeyValuePair<string, object> property in typeDescriptor.GetProperties())
							{
								if (property.Key.Equals("FormatString", StringComparison.Ordinal) || property.Key.Equals("RendererDefinition", StringComparison.Ordinal))
								{
									context.AddError(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_IdTdWithComplexFormatting"), base.Name, GetParameter().Name, GetParameter().GetMethod().Name, GetParameter().GetMethod().GetDataClass().Name));
								}
							}
							if (typeDescriptor.IsRoot())
							{
								break;
							}
							typeDescriptor = typeDescriptor.GetParentTypeDescriptor();
						}
					}

					private void AddTypeDescriptor(TypeDescriptor typeDescriptor)
					{
						Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection typeDescriptorCollection = GetChildTypeDescriptors() as Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection;
						if (typeDescriptorCollection == null)
						{
							if (childTypeDescriptors != null)
							{
								typeDescriptorCollection = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection(childTypeDescriptors.Count);
								foreach (TypeDescriptor childTypeDescriptor in childTypeDescriptors)
								{
									typeDescriptorCollection.Add(childTypeDescriptor);
								}
							}
							else
							{
								typeDescriptorCollection = new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.TypeDescriptorCollection(5);
							}
							childTypeDescriptors = typeDescriptorCollection;
						}
						typeDescriptorCollection.Add(typeDescriptor);
					}

					private static IEntityReference BuildEntityReference(string @namespace, string name, IParameter parameter)
					{
						if (name != null && @namespace != null)
						{
							return new UnboundEntityReference(@namespace, name);
						}
						return (Entity)parameter.GetMethod().GetDataClass();
					}

					private void Initialize(IParameter parameterInput)
					{
						TypeDescriptor typeDescriptor = this;
						TypeDescriptor typeDescriptor2 = this;
						while (typeDescriptor2 != null)
						{
							typeDescriptor2.flags |= (short)((typeDescriptor.filterDescriptor != null || typeDescriptor.ContainsFilterDescriptor) ? 8192 : 0);
							typeDescriptor2.flags |= (short)((typeDescriptor.identifierUnion != null || typeDescriptor.ContainsIdentifier) ? 16384 : 0);
							typeDescriptor2.flags |= (short)(((short)(typeDescriptor.flags & 0x10) == 16 || (short)(typeDescriptor.flags & 0x1000) == 4096) ? 4096 : 0);
							if (typeDescriptor2.IsRoot())
							{
								break;
							}
							typeDescriptor = typeDescriptor2;
							typeDescriptor2 = typeDescriptor2.GetParentTypeDescriptor() as TypeDescriptor;
							if (typeDescriptor2 == null)
							{
								ULS.SendTraceTag(2471649u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "The parent of TypeDescriptor '{0}', for Parameter '{1}' of  Method '{2}' for Entity '{3}' in Namespace '{4}', has a foreign implementation. Implementations cannot be mixed.", base.Name, parameterInput.Name, parameterInput.GetMethod().Name, parameterInput.GetMethod().GetDataClass().Name, parameterInput.GetMethod().GetDataClass().Namespace));
								throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityParentWithForeignImplementation"), base.Name, parameterInput.Name, parameterInput.GetMethod().Name, parameterInput.GetMethod().GetDataClass().Name, parameterInput.GetMethod().GetDataClass().Namespace), typeDescriptor, "Parent", ExceptionHelper.Instance);
							}
						}
						if (IsFilterDescriptorSet && GetFilterDescriptor() is FilterDescriptor filterDescriptor)
						{
							filterDescriptor.AddTypeDescriptor(this);
						}
					}

					private void InitializeRules()
					{
						TypeDescriptor typeDescriptor = this;
						TypeDescriptor typeDescriptor2 = this;
						while (typeDescriptor2 != null)
						{
							typeDescriptor2.flags |= (short)((((ITypeDescriptorInternal)typeDescriptor).Rules != null || (short)(typeDescriptor.flags & 0x800) == 2048) ? 2048 : 0);
							if (typeDescriptor2.IsRoot())
							{
								break;
							}
							typeDescriptor = typeDescriptor2;
							typeDescriptor2 = typeDescriptor2.GetParentTypeDescriptor() as TypeDescriptor;
							if (typeDescriptor2 == null)
							{
								ULS.SendTraceTag(2471650u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "The parent of TypeDescriptor '{0}', for Parameter '{1}' of  Method '{2}' for Entity '{3}' in Namespace '{4}', has a foreign implementation. Implementations cannot be mixed.", base.Name, parameter.Name, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name, parameter.GetMethod().GetDataClass().Namespace));
								throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityParentWithForeignImplementation"), base.Name, parameter.Name, parameter.GetMethod().Name, parameter.GetMethod().GetDataClass().Name, parameter.GetMethod().GetDataClass().Namespace), typeDescriptor, "Parent", ExceptionHelper.Instance);
							}
						}
					}
				}
