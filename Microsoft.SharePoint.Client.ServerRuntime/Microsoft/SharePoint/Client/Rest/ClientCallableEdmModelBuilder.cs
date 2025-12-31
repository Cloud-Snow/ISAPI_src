using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.Data.Edm;
using Microsoft.Data.Edm.Library;
using Microsoft.Data.Edm.Library.Annotations;
using Microsoft.Data.Edm.Library.Expressions;
using Microsoft.Data.Edm.Library.Values;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Client.Rest;

internal class ClientCallableEdmModelBuilder
{
	private class ReferenceEqualityComparer<T> : IEqualityComparer<T> where T : class
	{
		public bool Equals(T x, T y)
		{
			return object.ReferenceEquals(x, y);
		}

		public int GetHashCode(T obj)
		{
			return obj.GetHashCode();
		}
	}

	private const string FakeKeyPropertyName = "Id4a81de82eeb94d6080ea5bf63e27023a";

	private EdmModel m_model;

	private EdmEntityContainer m_entityContainer;

	private EdmComplexType m_complexTypeKeyValue;

	private EdmComplexType m_complexTypeDataRow;

	private EdmComplexType m_complexTypeDataTable;

	private bool m_complexTypeKeyValueUsed;

	private bool m_complexTypeDataRowUsed;

	private bool m_complexTypeDataTableUsed;

	private Dictionary<string, EdmComplexType> m_complexTypes;

	private Dictionary<string, EdmEntityType> m_entityTypes;

	private HashSet<string> m_entitySetNames = new HashSet<string>();

	private Dictionary<IEdmEntityType, EdmEntitySet> m_entityTypeToEntitySetMap = new Dictionary<IEdmEntityType, EdmEntitySet>(new ReferenceEqualityComparer<IEdmEntityType>());

	private static ConcurrentDictionary<string, ClientCallableEdmModelBuilder> s_builders = new ConcurrentDictionary<string, ClientCallableEdmModelBuilder>(StringComparer.OrdinalIgnoreCase);

	internal IEnumerable<EdmEntityType> EntityTypes => m_entityTypes.Values;

	internal IEnumerable<EdmComplexType> ComplexTypes => m_complexTypes.Values;

	public IEdmModel EdmModel => m_model;

	public EdmEntityContainer EntityContainer => m_entityContainer;

	private ClientCallableEdmModelBuilder(ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		m_model = new EdmModel();
		m_entityContainer = CreateEntityContainer(proxyContext);
		m_complexTypes = new Dictionary<string, EdmComplexType>();
		m_entityTypes = new Dictionary<string, EdmEntityType>();
		BuildBuiltinTypes(proxyContext);
		foreach (ValueTypeConverter valueTypeConverter in ProxyMap.GetValueTypeConverters(proxyContext.ServiceHost))
		{
			if ((valueTypeConverter.ClientLibraryTargets & ClientLibraryTargets.RESTful) != ClientLibraryTargets.None)
			{
				GetOrCreateComplexType(valueTypeConverter, proxyContext);
			}
		}
		foreach (ServerStub serverStub in ProxyMap.GetServerStubs(proxyContext.ServiceHost))
		{
			if ((serverStub.ClientLibraryTargets & ClientLibraryTargets.RESTful) != ClientLibraryTargets.None)
			{
				ServerStub serverStubEntity = GetServerStubEntity(serverStub, proxyContext);
				GetOrCreateEntityType(serverStubEntity, proxyContext);
			}
		}
		BuildEntitySets(m_entityContainer, proxyContext);
		BuildFunctions(m_entityContainer, proxyContext);
		BuildEntitySets(m_entityContainer, proxyContext);
		BuildNavigationAssociationSets(m_entityContainer);
		RemoveUnusedBuiltinTypes(proxyContext);
		foreach (EdmComplexType value in m_complexTypes.Values)
		{
			m_model.AddElement(value);
		}
		foreach (EdmEntityType value2 in m_entityTypes.Values)
		{
			m_model.AddElement(value2);
		}
		m_model.AddElement(m_entityContainer);
	}

	private ServerStub GetServerStubEntity(ServerStub serverStub, ProxyContext proxyContext)
	{
		if (serverStub.IsFeed)
		{
			return ProxyMap.GetServerStub(serverStub.CollectionChildItemType, proxyContext.ServiceHost);
		}
		return serverStub;
	}

	private void BuildBuiltinTypes(ProxyContext proxyContext)
	{
		BuildDictionaryEntryType(proxyContext);
		BuildDataRowType();
		BuildDataTableType();
	}

	private void RemoveUnusedBuiltinTypes(ProxyContext proxyContext)
	{
		string urlPathPartitionOrDefault = proxyContext.UrlPathPartitionOrDefault;
		if (!string.IsNullOrEmpty(urlPathPartitionOrDefault))
		{
			if (!m_complexTypeKeyValueUsed)
			{
				m_complexTypes.Remove("SP.KeyValue");
			}
			if (!m_complexTypeDataRowUsed)
			{
				m_complexTypes.Remove("SP.SimpleDataRow");
			}
			if (!m_complexTypeDataTableUsed)
			{
				m_complexTypes.Remove("SP.SimpleDataTable");
			}
		}
	}

	private void BuildDictionaryEntryType(ProxyContext proxyContext)
	{
		EdmComplexType edmComplexType = new EdmComplexType("SP", "KeyValue");
		edmComplexType.AddStructuralProperty("Key", GetEdmTypeReference(typeof(string), proxyContext));
		edmComplexType.AddStructuralProperty("Value", GetEdmTypeReference(typeof(string), proxyContext));
		edmComplexType.AddStructuralProperty("ValueType", GetEdmTypeReference(typeof(string), proxyContext));
		m_complexTypes.Add("SP.KeyValue", edmComplexType);
		m_complexTypeKeyValue = edmComplexType;
	}

	private void BuildDataRowType()
	{
		SplitName("SP.SimpleDataRow", out var namespaceName, out var name);
		EdmComplexType edmComplexType = new EdmComplexType(namespaceName, name);
		IEdmTypeReference elementType = new EdmComplexTypeReference(m_complexTypeKeyValue, isNullable: true);
		EdmCollectionTypeReference type = new EdmCollectionTypeReference(new EdmCollectionType(elementType), isNullable: true);
		edmComplexType.AddStructuralProperty("Cells", type);
		m_complexTypes.Add("SP.SimpleDataRow", edmComplexType);
		m_complexTypeDataRow = edmComplexType;
	}

	private void BuildDataTableType()
	{
		SplitName("SP.SimpleDataTable", out var namespaceName, out var name);
		EdmComplexType edmComplexType = new EdmComplexType(namespaceName, name);
		IEdmTypeReference elementType = new EdmComplexTypeReference(m_complexTypeDataRow, isNullable: true);
		EdmCollectionTypeReference type = new EdmCollectionTypeReference(new EdmCollectionType(elementType), isNullable: true);
		edmComplexType.AddStructuralProperty("Rows", type);
		m_complexTypes.Add("SP.SimpleDataTable", edmComplexType);
		m_complexTypeDataTable = edmComplexType;
	}

	private void BuildEntitySets(EdmEntityContainer entityContainer, ProxyContext proxyContext)
	{
		IDictionary<string, UrlSegmentAliasInfo> urlSegmentAliasMap = ProxyMap.GetUrlSegmentAliasMap(proxyContext.ServiceHost);
		foreach (string item in urlSegmentAliasMap.Keys.OrderBy((string alias) => alias))
		{
			Type resourceType = urlSegmentAliasMap[item].ResourceType;
			if (resourceType != null)
			{
				ServerStub serverStub = ProxyMap.GetServerStub(resourceType, proxyContext.ServiceHost);
				if (serverStub != null)
				{
					serverStub = GetServerStubEntity(serverStub, proxyContext);
					EdmEntityType orCreateEntityType = GetOrCreateEntityType(serverStub, proxyContext);
					string name = EntitySetNameFromAlias(item);
					GetOrCreateEntitySet(entityContainer, orCreateEntityType, name);
				}
			}
		}
		foreach (EdmEntityType item2 in m_entityTypes.Values.OrderBy((EdmEntityType et) => et.FullName()))
		{
			GetOrCreateEntitySet(entityContainer, item2);
		}
	}

	private void BuildNavigationAssociationSets(EdmEntityContainer entityContainer)
	{
		HashSet<string> hashSet = new HashSet<string>();
		foreach (EdmEntityType item in m_entityTypes.Values.OrderBy((EdmEntityType et) => et.FullName()))
		{
			EdmEntitySet orCreateEntitySet = GetOrCreateEntitySet(entityContainer, item);
			if (hashSet.Contains(orCreateEntitySet.Name))
			{
				continue;
			}
			foreach (IEdmNavigationProperty item2 in item.DeclaredNavigationProperties())
			{
				EdmEntitySet edmEntitySet = null;
				edmEntitySet = GetOrCreateEntitySet(entityContainer, item2.ToEntityType());
				orCreateEntitySet.AddNavigationTarget(item2, edmEntitySet);
			}
			hashSet.Add(orCreateEntitySet.Name);
		}
	}

	private string EntitySetNameFromAlias(string alias)
	{
		if (!alias.EndsWith("s", StringComparison.OrdinalIgnoreCase))
		{
			alias += "s";
		}
		return alias.Substring(0, 1).ToUpperInvariant() + alias.Substring(1);
	}

	private IEdmEntityType GetLowestBaseNonAbstractEntityType(IEdmEntityType entityType)
	{
		IEdmEntityType edmEntityType = entityType;
		while (edmEntityType.BaseEntityType() != null && !edmEntityType.BaseEntityType().IsAbstract)
		{
			edmEntityType = edmEntityType.BaseEntityType();
		}
		return edmEntityType;
	}

	private void BuildFunctions(EdmEntityContainer entityContainer, ProxyContext proxyContext)
	{
		IDictionary<string, UrlSegmentAliasInfo> urlSegmentAliasMap = ProxyMap.GetUrlSegmentAliasMap(proxyContext.ServiceHost);
		foreach (string item in urlSegmentAliasMap.Keys.OrderBy((string alias) => alias))
		{
			Type resourceType = urlSegmentAliasMap[item].ResourceType;
			if (resourceType != null && !item.StartsWith("$", StringComparison.OrdinalIgnoreCase))
			{
				IEdmTypeReference edmTypeReference = GetEdmTypeReference(resourceType, proxyContext);
				EdmFunctionImport element = new EdmFunctionImport(entityContainer, item, edmTypeReference, GetEdmEntitySetReferenceExpression(resourceType, entityContainer, proxyContext), isSideEffecting: false, isComposable: true, isBindable: false);
				entityContainer.AddElement(element);
			}
		}
		foreach (ServerStub serverStub in ProxyMap.GetServerStubs(proxyContext.ServiceHost))
		{
			if ((serverStub.ClientLibraryTargets & ClientLibraryTargets.RESTful) != ClientLibraryTargets.None && serverStub.TryGetMethodInfo(".ctor", proxyContext, out var method) && (method.ClientLibraryTargets & ClientLibraryTargets.RESTful) != ClientLibraryTargets.None)
			{
				IEdmTypeReference edmTypeReference2 = GetEdmTypeReference(serverStub.TargetType, proxyContext);
				EdmFunctionImport edmFunctionImport = new EdmFunctionImport(entityContainer, ODataUtility.GetGlobalFunctionImportName(serverStub.TargetTypeScriptClientFullName), edmTypeReference2, GetEdmEntitySetReferenceExpression(serverStub.TargetType, entityContainer, proxyContext), isSideEffecting: false, isComposable: true, isBindable: false);
				if (AddFunctionParameters(edmFunctionImport, method, proxyContext))
				{
					if (method.IsBeta)
					{
						AddIsBetaValueAnnotation(edmFunctionImport);
					}
					entityContainer.AddElement(edmFunctionImport);
				}
			}
			foreach (PropertyInformation value in serverStub.GetAllPropertyInfos(proxyContext).Values)
			{
				if (value.IsStatic)
				{
					IEdmTypeReference edmTypeReference3 = GetEdmTypeReference(value.PropertyType, proxyContext);
					if (edmTypeReference3 != null)
					{
						EdmEntitySetReferenceExpression edmEntitySetReferenceExpression = GetEdmEntitySetReferenceExpression(value.PropertyType, entityContainer, proxyContext);
						EdmFunctionImport element2 = new EdmFunctionImport(entityContainer, ODataUtility.GetGlobalFunctionImportName(serverStub.TargetTypeScriptClientFullName + "." + value.Name), edmTypeReference3, edmEntitySetReferenceExpression, isSideEffecting: false, isComposable: true, isBindable: false);
						entityContainer.AddElement(element2);
					}
				}
			}
			foreach (MethodInformation value2 in serverStub.GetAllMethodInfos(proxyContext).Values)
			{
				MethodInformation methodInformation = value2;
				if ((!methodInformation.IsStatic && (serverStub.ClientLibraryTargets & ClientLibraryTargets.RESTful) == 0) || !(methodInformation.Name != ".ctor") || (methodInformation.ClientLibraryTargets & ClientLibraryTargets.RESTful) == 0 || !IsValidReturnType(methodInformation, proxyContext, out var returnType))
				{
					continue;
				}
				EdmEntitySetReferenceExpression edmEntitySetReferenceExpression2 = null;
				if (methodInformation.ReturnType != null && methodInformation.ReturnType != typeof(void))
				{
					edmEntitySetReferenceExpression2 = GetEdmEntitySetReferenceExpression(methodInformation.ReturnType, entityContainer, proxyContext);
				}
				bool flag = methodInformation.OperationType != OperationType.Read;
				bool isBindable;
				string name;
				if (methodInformation.IsStatic)
				{
					if (methodInformation.RESTfulExtensionMethod)
					{
						isBindable = true;
						name = methodInformation.Name;
					}
					else
					{
						isBindable = false;
						name = ODataUtility.GetGlobalFunctionImportName(serverStub.TargetTypeScriptClientFullName + "." + methodInformation.Name);
					}
				}
				else
				{
					isBindable = true;
					name = methodInformation.Name;
				}
				bool isComposable = !flag && edmEntitySetReferenceExpression2 != null;
				EdmFunctionImport edmFunctionImport2 = new EdmFunctionImport(entityContainer, name, returnType, edmEntitySetReferenceExpression2, flag, isComposable, isBindable);
				if (!methodInformation.IsStatic)
				{
					edmFunctionImport2.AddParameter("this", GetEdmTypeReference(serverStub.TargetType, proxyContext));
				}
				if (AddFunctionParameters(edmFunctionImport2, methodInformation, proxyContext))
				{
					if (methodInformation.IsBeta)
					{
						AddIsBetaValueAnnotation(edmFunctionImport2);
					}
					entityContainer.AddElement(edmFunctionImport2);
				}
			}
		}
	}

	private void AddIsBetaValueAnnotation(IEdmVocabularyAnnotatable target)
	{
		EdmValueAnnotation annotation = new EdmValueAnnotation(target, new EdmValueTerm("Com.Microsoft.VisualStudio.CodeGen", "IsBeta", EdmPrimitiveTypeKind.Boolean), new EdmBooleanConstant(value: true));
		m_model.AddVocabularyAnnotation(annotation);
	}

	private bool IsValidReturnType(MethodInformation methodInfo, ProxyContext proxyContext, out IEdmTypeReference returnType)
	{
		if (methodInfo.ReturnType == null || methodInfo.ReturnType == typeof(void))
		{
			returnType = null;
			return true;
		}
		if (methodInfo.ReturnType == typeof(Stream) || methodInfo.ReturnODataType != ODataType.Invalid)
		{
			returnType = GetEdmTypeReference(methodInfo.ReturnType, proxyContext);
			return returnType != null;
		}
		returnType = null;
		return false;
	}

	private EdmEntitySetReferenceExpression GetEdmEntitySetReferenceExpression(Type type, EdmEntityContainer entityContainer, ProxyContext proxyContext)
	{
		EdmEntitySetReferenceExpression result = null;
		ServerStub serverStub = ProxyMap.GetServerStub(type, proxyContext.ServiceHost);
		if (serverStub != null)
		{
			serverStub = GetServerStubEntity(serverStub, proxyContext);
			result = new EdmEntitySetReferenceExpression(GetOrCreateEntitySet(entityContainer, GetOrCreateEntityType(serverStub, proxyContext)));
		}
		return result;
	}

	private bool AddFunctionParameters(EdmFunctionBase func, MethodInformation methodInfo, ProxyContext proxyContext)
	{
		foreach (ParameterInformation parameter in methodInfo.Parameters)
		{
			if (!ODataUtility.IsSupportedParameter(parameter, allowStream: true))
			{
				proxyContext.ServiceHost.SendTraceTag(6411805u, TraceLevel.Warning, "The type of parameter {0}, {1} is not supported", parameter.Name, parameter.ParameterType.FullName);
				return false;
			}
			IEdmTypeReference edmTypeReference = GetEdmTypeReference(parameter.ParameterType, proxyContext);
			if (edmTypeReference == null)
			{
				proxyContext.ServiceHost.SendTraceTag(6411806u, TraceLevel.Warning, "The type of parameter {0}, {1} is not supported", parameter.Name, parameter.ParameterType.FullName);
				return false;
			}
			if (parameter.ParameterODataType == ODataType.ComplexType && parameter.RESTfulParameterSource == RESTfulParameterSource.Path && edmTypeReference.IsComplex())
			{
				IEdmComplexType type = edmTypeReference.AsComplex().ComplexDefinition();
				foreach (IEdmProperty item in type.Properties())
				{
					func.AddParameter(item.Name, item.Type);
				}
			}
			else
			{
				func.AddParameter(parameter.Name, edmTypeReference);
			}
		}
		return true;
	}

	internal EdmEntitySet GetOrCreateEntitySet(EdmEntityContainer entityContainer, IEdmEntityType edmEntityType)
	{
		return GetOrCreateEntitySet(entityContainer, edmEntityType, null);
	}

	private EdmEntitySet GetOrCreateEntitySet(EdmEntityContainer entityContainer, IEdmEntityType edmEntityType, string name)
	{
		edmEntityType = GetLowestBaseNonAbstractEntityType(edmEntityType);
		if (m_entityTypeToEntitySetMap.TryGetValue(edmEntityType, out var value))
		{
			return value;
		}
		if (name == null)
		{
			name = edmEntityType.Name;
			name += "s";
		}
		if (!m_entitySetNames.Contains(name))
		{
			m_entitySetNames.Add(name);
		}
		else
		{
			int num = 1;
			do
			{
				name += num.ToString(CultureInfo.InvariantCulture);
				num++;
			}
			while (m_entitySetNames.Contains(name));
			m_entitySetNames.Add(name);
		}
		EdmEntitySet edmEntitySet = new EdmEntitySet(entityContainer, name, edmEntityType);
		m_entityTypeToEntitySetMap[edmEntityType] = edmEntitySet;
		entityContainer.AddElement(edmEntitySet);
		return edmEntitySet;
	}

	private EdmComplexType GetOrCreateComplexType(ValueTypeConverter valueTypeConverter, ProxyContext proxyContext)
	{
		EdmComplexType value = null;
		if (m_complexTypes.TryGetValue(valueTypeConverter.TargetTypeScriptClientFullName, out value))
		{
			return value;
		}
		ValueTypeConverter valueTypeConverter2 = null;
		EdmComplexType baseType = null;
		if (valueTypeConverter.TargetBaseType != null)
		{
			valueTypeConverter2 = ProxyMap.GetValueTypeConverter(valueTypeConverter.TargetBaseType, proxyContext.ServiceHost);
			if (valueTypeConverter2 != null)
			{
				baseType = GetOrCreateComplexType(valueTypeConverter2, proxyContext);
			}
		}
		string targetTypeScriptClientFullName = valueTypeConverter.TargetTypeScriptClientFullName;
		SplitName(targetTypeScriptClientFullName, out var namespaceName, out var name);
		value = new EdmComplexType(namespaceName, name, baseType, isAbstract: false);
		m_complexTypes[targetTypeScriptClientFullName] = value;
		if (valueTypeConverter.IsBeta)
		{
			AddIsBetaValueAnnotation(value);
		}
		foreach (PropertyInformation value2 in valueTypeConverter.GetAllPropertyInfos(proxyContext).Values)
		{
			bool flag = false;
			if (valueTypeConverter2 != null && valueTypeConverter2.GetAllPropertyInfos(proxyContext).ContainsKey(value2.Name))
			{
				flag = true;
			}
			if (!flag && ODataUtility.IsScalarProperty(value2))
			{
				EdmProperty edmProperty = CreateEdmProperty(value, value2, isKey: false, proxyContext);
				if (edmProperty != null && value2.IsBeta)
				{
					AddIsBetaValueAnnotation(edmProperty);
				}
			}
		}
		CreateChildItemsProperty(value, valueTypeConverter, valueTypeConverter2, proxyContext);
		return value;
	}

	private EdmProperty CreateChildItemsProperty(EdmComplexType declaringType, ValueTypeConverter valueTypeConverter, ValueTypeConverter baseTypeConverter, ProxyContext proxyContext)
	{
		if (valueTypeConverter.CollectionChildItemType != null && (baseTypeConverter == null || baseTypeConverter.CollectionChildItemType == null))
		{
			string text = valueTypeConverter.ChildItemsName;
			if (text == null)
			{
				text = "Items";
			}
			IEdmTypeReference edmTypeReference = GetEdmTypeReference(valueTypeConverter.CollectionChildItemType, proxyContext);
			if (edmTypeReference != null)
			{
				EdmCollectionTypeReference type = new EdmCollectionTypeReference(new EdmCollectionType(edmTypeReference), isNullable: true);
				return declaringType.AddStructuralProperty(text, type);
			}
		}
		return null;
	}

	private EdmEntityType GetOrCreateEntityType(ServerStub serverStub, ProxyContext proxyContext)
	{
		EdmEntityType value = null;
		if (m_entityTypes.TryGetValue(serverStub.TargetTypeScriptClientFullName, out value))
		{
			return value;
		}
		EdmEntityType edmEntityType = null;
		ServerStub serverStub2 = null;
		if (serverStub.TargetBaseType != null)
		{
			serverStub2 = ProxyMap.GetServerStub(serverStub.TargetBaseType, proxyContext.ServiceHost);
			if (serverStub2 != null)
			{
				edmEntityType = GetOrCreateEntityType(serverStub2, proxyContext);
			}
		}
		string targetTypeScriptClientFullName = serverStub.TargetTypeScriptClientFullName;
		SplitName(targetTypeScriptClientFullName, out var namespaceName, out var name);
		bool isAbstract = serverStub.TargetType.IsAbstract;
		value = new EdmEntityType(namespaceName, name, edmEntityType, isAbstract, serverStub.HasExpandoFields);
		m_entityTypes[targetTypeScriptClientFullName] = value;
		if (serverStub.IsBeta)
		{
			AddIsBetaValueAnnotation(value);
		}
		IEnumerable<string> enumerable = null;
		List<IEdmStructuralProperty> list = new List<IEdmStructuralProperty>();
		if (edmEntityType == null)
		{
			enumerable = serverStub.EntityKeyPropertyNames;
			if (enumerable == null || enumerable.Count() == 0)
			{
				enumerable = GuessKeyPropertyNames(serverStub, value, proxyContext, out var fakeProp);
				if (fakeProp != null)
				{
					list.Add(fakeProp);
				}
			}
		}
		foreach (PropertyInformation value2 in serverStub.GetAllPropertyInfos(proxyContext).Values)
		{
			if (!ODataUtility.IsScalarProperty(value2) && value2.PropertyODataType != ODataType.Entity && value2.PropertyODataType != ODataType.Feed)
			{
				continue;
			}
			bool flag = false;
			if (edmEntityType != null && serverStub2 != null && serverStub2.GetAllPropertyInfos(proxyContext).ContainsKey(value2.Name))
			{
				flag = true;
			}
			if (!flag)
			{
				bool flag2 = false;
				if (value2.PropertyODataType == ODataType.Primitive && enumerable != null && enumerable.Contains(value2.Name))
				{
					flag2 = true;
				}
				EdmProperty edmProperty = CreateEdmProperty(value, value2, flag2, proxyContext);
				if (edmProperty != null && flag2)
				{
					EdmStructuralProperty item = (EdmStructuralProperty)edmProperty;
					list.Add(item);
				}
				if (edmProperty != null && value2.IsBeta)
				{
					AddIsBetaValueAnnotation(edmProperty);
				}
			}
		}
		CreateChildItemsProperty(value, serverStub, serverStub2, proxyContext);
		if (edmEntityType == null)
		{
			value.AddKeys(list);
		}
		return value;
	}

	private string[] GuessKeyPropertyNames(ServerStub serverStub, EdmEntityType entityType, ProxyContext proxyContext, out EdmStructuralProperty fakeProp)
	{
		string[] result = null;
		fakeProp = null;
		if (serverStub.GetAllPropertyInfos(proxyContext).TryGetValue("Id", out var value) && value.PropertyODataType == ODataType.Primitive)
		{
			result = new string[1] { value.Name };
		}
		else if (serverStub.GetAllPropertyInfos(proxyContext).TryGetValue("Name", out value) && value.PropertyODataType == ODataType.Primitive)
		{
			result = new string[1] { value.Name };
		}
		else if (serverStub.GetAllPropertyInfos(proxyContext).TryGetValue(entityType.Name + "Id", out value) && value.PropertyODataType == ODataType.Primitive)
		{
			result = new string[1] { value.Name };
		}
		else
		{
			bool flag = false;
			foreach (PropertyInformation item in serverStub.GetAllPropertyInfos(proxyContext).Values.OrderBy((PropertyInformation p) => p.Name))
			{
				if (item.PropertyODataType == ODataType.Primitive)
				{
					result = new string[1] { item.Name };
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				fakeProp = entityType.AddStructuralProperty("Id4a81de82eeb94d6080ea5bf63e27023a", EdmPrimitiveTypeKind.String, isNullable: false);
				result = new string[1] { "Id4a81de82eeb94d6080ea5bf63e27023a" };
			}
		}
		return result;
	}

	private EdmProperty CreateChildItemsProperty(EdmEntityType declaringType, ServerStub serverStub, ServerStub baseServerStub, ProxyContext proxyContext)
	{
		if (serverStub.CollectionChildItemType != null && (baseServerStub == null || baseServerStub.CollectionChildItemType == null))
		{
			string name = "Items";
			IEdmTypeReference edmTypeReference = GetEdmTypeReference(serverStub.CollectionChildItemType, proxyContext);
			if (edmTypeReference != null)
			{
				return declaringType.AddStructuralProperty(name, new EdmCollectionTypeReference(new EdmCollectionType(edmTypeReference), isNullable: true));
			}
		}
		return null;
	}

	private static IEdmEntityType GetEntityType(IEdmTypeReference type)
	{
		IEdmEntityType result = null;
		if (type.IsEntity())
		{
			return (IEdmEntityType)type.Definition;
		}
		if (type.IsCollection())
		{
			type = ((IEdmCollectionType)type.Definition).ElementType;
			if (type.IsEntity())
			{
				result = (IEdmEntityType)type.Definition;
			}
		}
		return result;
	}

	private EdmProperty CreateEdmProperty(EdmStructuredType declaringType, PropertyInformation prop, bool isKey, ProxyContext proxyContext)
	{
		EdmProperty result = null;
		EdmEntityType edmEntityType = declaringType as EdmEntityType;
		switch (prop.PropertyODataType)
		{
		case ODataType.Primitive:
		{
			Type type = prop.PropertyType;
			if (prop.RESTfulPropertyType != null)
			{
				type = prop.RESTfulPropertyType;
			}
			IEdmTypeReference edmTypeReference3 = GetEdmTypeReference(type, proxyContext);
			if (isKey)
			{
				IEdmPrimitiveTypeReference type2 = (IEdmPrimitiveTypeReference)edmTypeReference3;
				result = declaringType.AddStructuralProperty(prop.Name, type2.PrimitiveKind(), isNullable: false);
			}
			else
			{
				result = declaringType.AddStructuralProperty(prop.Name, edmTypeReference3);
			}
			break;
		}
		case ODataType.ComplexType:
		{
			IEdmTypeReference edmTypeReference4 = GetEdmTypeReference(prop.PropertyType, proxyContext);
			if (edmTypeReference4 != null)
			{
				result = declaringType.AddStructuralProperty(prop.Name, edmTypeReference4);
			}
			break;
		}
		case ODataType.MultiValue:
		{
			IEdmTypeReference edmTypeReference2 = GetEdmTypeReference(prop.PropertyType, proxyContext);
			if (edmTypeReference2 != null)
			{
				result = declaringType.AddStructuralProperty(prop.Name, edmTypeReference2);
			}
			break;
		}
		case ODataType.Entity:
		{
			if (edmEntityType == null)
			{
				break;
			}
			IEdmTypeReference edmTypeReference5 = GetEdmTypeReference(prop.PropertyType, proxyContext);
			if (edmTypeReference5 != null)
			{
				IEdmEntityType entityType2 = GetEntityType(edmTypeReference5);
				if (entityType2 != null)
				{
					EdmNavigationPropertyInfo edmNavigationPropertyInfo2 = new EdmNavigationPropertyInfo();
					edmNavigationPropertyInfo2.ContainsTarget = false;
					edmNavigationPropertyInfo2.Name = prop.Name;
					edmNavigationPropertyInfo2.Target = entityType2;
					edmNavigationPropertyInfo2.TargetMultiplicity = EdmMultiplicity.ZeroOrOne;
					result = edmEntityType.AddUnidirectionalNavigation(edmNavigationPropertyInfo2);
				}
			}
			break;
		}
		case ODataType.Feed:
		{
			if (edmEntityType == null)
			{
				break;
			}
			IEdmTypeReference edmTypeReference = GetEdmTypeReference(prop.PropertyType, proxyContext);
			if (edmTypeReference != null)
			{
				IEdmEntityType entityType = GetEntityType(edmTypeReference);
				if (entityType != null)
				{
					EdmNavigationPropertyInfo edmNavigationPropertyInfo = new EdmNavigationPropertyInfo();
					edmNavigationPropertyInfo.ContainsTarget = false;
					edmNavigationPropertyInfo.Name = prop.Name;
					edmNavigationPropertyInfo.Target = entityType;
					edmNavigationPropertyInfo.TargetMultiplicity = EdmMultiplicity.Many;
					result = edmEntityType.AddUnidirectionalNavigation(edmNavigationPropertyInfo);
				}
			}
			break;
		}
		}
		return result;
	}

	internal IEdmTypeReference GetEdmTypeReference(Type type, ProxyContext proxyContext)
	{
		if (EdmTypeUtility.TryGetEdmPrimitiveTypeReference(type, out var primitiveTypeReference))
		{
			return primitiveTypeReference;
		}
		IEdmTypeReference edmTypeReference = null;
		if (type == typeof(StringCollection))
		{
			IEdmTypeReference edmPrimitiveTypeReference = EdmTypeUtility.GetEdmPrimitiveTypeReference(typeof(string));
			return BuildCollectionTypeReference(edmPrimitiveTypeReference);
		}
		if (Utility.IsStringKeyDictionary(type, out var _))
		{
			EdmComplexTypeReference elementEdmTypeRef = new EdmComplexTypeReference(m_complexTypeKeyValue, isNullable: true);
			m_complexTypeKeyValueUsed = true;
			return BuildCollectionTypeReference(elementEdmTypeRef);
		}
		if (type == typeof(DataRow))
		{
			edmTypeReference = new EdmComplexTypeReference(m_complexTypeDataRow, isNullable: true);
			m_complexTypeKeyValueUsed = true;
			m_complexTypeDataRowUsed = true;
			return edmTypeReference;
		}
		if (type == typeof(DataTable))
		{
			edmTypeReference = new EdmComplexTypeReference(m_complexTypeDataTable, isNullable: true);
			m_complexTypeKeyValueUsed = true;
			m_complexTypeDataRowUsed = true;
			m_complexTypeDataTableUsed = true;
			return edmTypeReference;
		}
		ValueTypeConverter valueTypeConverter = ProxyMap.GetValueTypeConverter(type, proxyContext.ServiceHost);
		if (valueTypeConverter != null)
		{
			EdmComplexType orCreateComplexType = GetOrCreateComplexType(valueTypeConverter, proxyContext);
			return new EdmComplexTypeReference(orCreateComplexType, isNullable: true);
		}
		ServerStub serverStub = ProxyMap.GetServerStub(type, proxyContext.ServiceHost);
		if (serverStub != null)
		{
			if (serverStub.IsFeed)
			{
				ServerStub serverStub2 = ProxyMap.GetServerStub(serverStub.CollectionChildItemType, proxyContext.ServiceHost);
				if (serverStub2 == null)
				{
					throw new ServerProxyNotFoundException(serverStub.CollectionChildItemType);
				}
				EdmEntityType orCreateEntityType = GetOrCreateEntityType(serverStub2, proxyContext);
				return BuildCollectionTypeReference(new EdmEntityTypeReference(orCreateEntityType, isNullable: true));
			}
			EdmEntityType orCreateEntityType2 = GetOrCreateEntityType(serverStub, proxyContext);
			return new EdmEntityTypeReference(orCreateEntityType2, isNullable: true);
		}
		Type elementType = ExpressionUtility.GetElementType(type);
		if (elementType != null)
		{
			IEdmTypeReference edmTypeReference2 = GetEdmTypeReference(elementType, proxyContext);
			if (edmTypeReference2 != null)
			{
				if (edmTypeReference2.IsEntity())
				{
					return BuildCollectionTypeReference(edmTypeReference2);
				}
				if (edmTypeReference2.IsPrimitive() || edmTypeReference2.IsComplex())
				{
					return BuildCollectionTypeReference(edmTypeReference2);
				}
			}
		}
		proxyContext.ServiceHost.SendTraceTag(6411807u, TraceLevel.Warning, "Cannot get EdmTypeReference for type {0}", type.FullName);
		return null;
	}

	internal IEdmSchemaType GetEdmSchemaType(string typeName)
	{
		if (m_complexTypes.TryGetValue(typeName, out var value))
		{
			return value;
		}
		if (m_entityTypes.TryGetValue(typeName, out var value2))
		{
			return value2;
		}
		return null;
	}

	internal IEdmTypeReference GetEdmTypeReference(string typeName, ProxyContext proxyContext)
	{
		if (Utility.TryGetCollectionElementTypeName(typeName, out var elementTypeName))
		{
			IEdmTypeReference edmTypeReference = GetEdmTypeReference(elementTypeName, proxyContext);
			if (edmTypeReference == null)
			{
				return null;
			}
			return BuildCollectionTypeReference(edmTypeReference);
		}
		if (EdmTypeUtility.TryGetEdmPrimitiveTypeReference(typeName, out var primitiveTypeReference))
		{
			return primitiveTypeReference;
		}
		if (m_complexTypes.TryGetValue(typeName, out var value))
		{
			return new EdmComplexTypeReference(value, isNullable: true);
		}
		if (m_entityTypes.TryGetValue(typeName, out var value2))
		{
			return new EdmEntityTypeReference(value2, isNullable: true);
		}
		return null;
	}

	private void SplitName(string fullName, out string namespaceName, out string name)
	{
		Utility.SplitName(fullName, out namespaceName, out name);
	}

	internal IEdmFunctionImport CreateFunctionImportForMethodBodyParser(MethodInformation clientMethod, List<string> parameterNames, ProxyContext proxyContext)
	{
		if (clientMethod == null)
		{
			throw new ArgumentNullException("clientMethod");
		}
		if (parameterNames == null)
		{
			throw new ArgumentNullException("parameterNames");
		}
		IEdmTypeReference edmTypeReference = null;
		if (clientMethod.ReturnType != null && clientMethod.ReturnType != typeof(void))
		{
			edmTypeReference = GetEdmTypeReference(clientMethod.ReturnType, proxyContext);
			if (edmTypeReference == null && clientMethod.ReturnType != typeof(Stream))
			{
				throw new InvalidClientQueryException(Resources.GetString("NotSupportedReturnTypeInMethod", clientMethod.Name));
			}
		}
		EdmEntityContainer container = CreateEntityContainer(proxyContext);
		EdmFunctionImport edmFunctionImport = new EdmFunctionImport(container, clientMethod.Name, edmTypeReference);
		foreach (string parameterName in parameterNames)
		{
			ParameterInformation parameter = clientMethod.GetParameter(parameterName);
			IEdmTypeReference edmTypeReference2 = GetEdmTypeReference(parameter.ParameterType, proxyContext);
			if (edmTypeReference2 == null)
			{
				throw new InvalidClientQueryException(Resources.GetString("NotSupportedParameterInMethod", clientMethod.Name, parameter.Name));
			}
			edmFunctionImport.AddParameter(parameter.Name, edmTypeReference2);
		}
		return edmFunctionImport;
	}

	internal static EdmCollectionTypeReference BuildCollectionTypeReference(IEdmTypeReference elementEdmTypeRef)
	{
		return new EdmCollectionTypeReference(new EdmCollectionType(elementEdmTypeRef), isNullable: true);
	}

	internal static ClientCallableEdmModelBuilder GetInstance(ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		string urlPathPartitionOrDefault = proxyContext.UrlPathPartitionOrDefault;
		return s_builders.GetOrAdd(urlPathPartitionOrDefault, (string key) => CreateClientCallableEdmModelBuilder(proxyContext));
	}

	internal static EdmEntityContainer CreateEntityContainer(ProxyContext proxyContext)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		string entityContainerFullName = ProxyMap.GetEntityContainerFullName(proxyContext.ServiceHost);
		string namespaceName;
		string name;
		if (!string.IsNullOrEmpty(entityContainerFullName))
		{
			Utility.SplitName(entityContainerFullName, out namespaceName, out name);
		}
		else
		{
			namespaceName = "SP";
			name = "ApiData";
		}
		return new EdmEntityContainer(namespaceName, name);
	}

	private static ClientCallableEdmModelBuilder CreateClientCallableEdmModelBuilder(ProxyContext proxyContext)
	{
		using (proxyContext.ServiceHost.CreateSuppressBlockedServerStubAssemblyCheckScope())
		{
			return new ClientCallableEdmModelBuilder(proxyContext);
		}
	}
}
