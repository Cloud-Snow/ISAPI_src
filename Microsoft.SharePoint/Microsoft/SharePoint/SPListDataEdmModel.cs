using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using Microsoft.Data.Edm;
using Microsoft.Data.Edm.Annotations;
using Microsoft.Data.Edm.Library;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Rest;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPListDataEdmModel : IEdmModel, IEdmElement
{
	private ProxyContext m_proxyContext;

	private EdmModelUsage m_edmModelUsage;

	private object m_target;

	private SPList m_list;

	private Dictionary<string, SPList> m_typeNameToListMap;

	private Dictionary<Guid, SPList> m_listIdToListMap;

	private Dictionary<string, EdmEntityType> m_typeNameToEntityTypeMap;

	private Dictionary<string, TypeInformation> m_typeNameToTypeInformationMap;

	private EdmModel m_model;

	public IEdmDirectValueAnnotationsManager DirectValueAnnotationsManager
	{
		get
		{
			EnsureInit();
			return m_model.DirectValueAnnotationsManager;
		}
	}

	public IEnumerable<IEdmSchemaElement> SchemaElements
	{
		get
		{
			EnsureInit();
			return m_model.SchemaElements;
		}
	}

	public IEnumerable<IEdmModel> ReferencedModels => Enumerable.Empty<IEdmModel>();

	public IEnumerable<IEdmVocabularyAnnotation> VocabularyAnnotations => Enumerable.Empty<IEdmVocabularyAnnotation>();

	public SPListDataEdmModel(ProxyContext proxyContext, EdmModelUsage usage, object target)
	{
		m_proxyContext = proxyContext;
		m_edmModelUsage = usage;
		m_target = target;
	}

	internal IEnumerable<TypeInformation> GetTypes()
	{
		EnsureInit();
		return m_typeNameToTypeInformationMap.Values;
	}

	public IEdmEntityContainer FindDeclaredEntityContainer(string name)
	{
		if (name == "SP.ListData" || name == "ListData")
		{
			EnsureInit();
			return m_model.FindDeclaredEntityContainer(name);
		}
		return null;
	}

	public IEnumerable<IEdmFunction> FindDeclaredFunctions(string qualifiedName)
	{
		return Enumerable.Empty<IEdmFunction>();
	}

	public IEdmSchemaType FindDeclaredType(string qualifiedName)
	{
		if (qualifiedName != null && qualifiedName.StartsWith("SP.Data", StringComparison.Ordinal))
		{
			EnsureInit();
			return m_model.FindDeclaredType(qualifiedName);
		}
		return null;
	}

	public IEnumerable<IEdmStructuredType> FindDirectlyDerivedTypes(IEdmStructuredType baseType)
	{
		return Enumerable.Empty<IEdmStructuredType>();
	}

	public IEnumerable<IEdmVocabularyAnnotation> FindDeclaredVocabularyAnnotations(IEdmVocabularyAnnotatable element)
	{
		return Enumerable.Empty<IEdmVocabularyAnnotation>();
	}

	public IEdmValueTerm FindDeclaredValueTerm(string qualifiedName)
	{
		return null;
	}

	private void EnsureInit()
	{
		if (m_typeNameToListMap != null)
		{
			return;
		}
		m_typeNameToListMap = new Dictionary<string, SPList>(StringComparer.OrdinalIgnoreCase);
		m_listIdToListMap = new Dictionary<Guid, SPList>();
		m_typeNameToEntityTypeMap = new Dictionary<string, EdmEntityType>(StringComparer.OrdinalIgnoreCase);
		m_typeNameToTypeInformationMap = new Dictionary<string, TypeInformation>(StringComparer.OrdinalIgnoreCase);
		m_model = new EdmModel();
		if (m_edmModelUsage == EdmModelUsage.Default && m_target != null)
		{
			if (m_target is SPListItemEntityCollection sPListItemEntityCollection)
			{
				m_list = sPListItemEntityCollection.List;
			}
			if (m_target is SPListItem sPListItem)
			{
				m_list = sPListItem.ParentList;
			}
		}
		if (SPContext.Current != null && SPContext.Current.Web != null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.Open))
		{
			SPList sPList = null;
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					foreach (SPList list in SPContext.Current.Web.Lists)
					{
						string listItemEntityTypeName = SPListItemEntityMetadata.GetListItemEntityTypeName(list);
						m_typeNameToListMap[listItemEntityTypeName] = list;
						if (list.IsUserInformationList)
						{
							sPList = list;
						}
						m_listIdToListMap[list.ID] = list;
					}
				}
				catch (UnauthorizedAccessException ex)
				{
					ULS.SendTraceTag(2365444u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "Cannot get list collection. Exception={0}", ex.ToString());
				}
			}
			if (sPList == null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.BrowseUserInfo))
			{
				sPList = SPContext.Current.Web.SiteUserInfoList;
				string listItemEntityTypeName2 = SPListItemEntityMetadata.GetListItemEntityTypeName(sPList);
				m_typeNameToListMap[listItemEntityTypeName2] = sPList;
				m_listIdToListMap[sPList.ID] = sPList;
			}
		}
		if (m_list == null)
		{
			InitEdmModelForAllLists();
		}
		else
		{
			InitEdmModelForOneList();
		}
	}

	private void InitEdmModelForAllLists()
	{
		List<string> list = new List<string>(m_typeNameToListMap.Keys);
		foreach (string item in list)
		{
			try
			{
				GetResourceType(item, useStrongTypedLookupField: true);
			}
			catch (Exception ex)
			{
				if (SPUtility.FIsFatalException(ex))
				{
					throw;
				}
				ULS.SendTraceTag(2433545u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "Cannot get resource type for the type {0}. The list may not be accessible or corrupted. Ignore error and continue. Exception Detail: {1}", item, ex.ToString());
			}
		}
		foreach (EdmEntityType value in m_typeNameToEntityTypeMap.Values)
		{
			m_model.AddElement(value);
		}
		if (m_typeNameToEntityTypeMap.Count <= 0)
		{
			return;
		}
		EdmEntityContainer edmEntityContainer = new EdmEntityContainer("SP", "ListData");
		Dictionary<string, EdmEntitySet> dictionary = new Dictionary<string, EdmEntitySet>();
		foreach (string key in m_typeNameToEntityTypeMap.Keys)
		{
			string entitySetNameFromListItemEntityTypeName = SPListItemEntityMetadata.GetEntitySetNameFromListItemEntityTypeName(key);
			EdmEntitySet element = (dictionary[key] = new EdmEntitySet(edmEntityContainer, entitySetNameFromListItemEntityTypeName, m_typeNameToEntityTypeMap[key]));
			edmEntityContainer.AddElement(element);
		}
		foreach (string key2 in m_typeNameToEntityTypeMap.Keys)
		{
			EdmEntitySet edmEntitySet2 = dictionary[key2];
			EdmEntityType type = m_typeNameToEntityTypeMap[key2];
			foreach (IEdmNavigationProperty item2 in type.DeclaredNavigationProperties())
			{
				string name = item2.ToEntityType().Name;
				EdmEntitySet target = dictionary[name];
				edmEntitySet2.AddNavigationTarget(item2, target);
			}
		}
		m_model.AddElement(edmEntityContainer);
	}

	private void InitEdmModelForOneList()
	{
		m_listIdToListMap[m_list.ID] = m_list;
		string listItemEntityTypeName = SPListItemEntityMetadata.GetListItemEntityTypeName(m_list);
		m_typeNameToListMap[listItemEntityTypeName] = m_list;
		GetResourceType(listItemEntityTypeName, useStrongTypedLookupField: false);
		foreach (EdmEntityType value in m_typeNameToEntityTypeMap.Values)
		{
			m_model.AddElement(value);
		}
	}

	private EdmEntityType GetResourceType(string typeName, bool useStrongTypedLookupField)
	{
		if (m_typeNameToEntityTypeMap.TryGetValue(typeName, out var value))
		{
			return value;
		}
		if (!m_typeNameToListMap.TryGetValue(typeName, out var value2))
		{
			ULS.SendTraceTag(2365445u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "The requested type {0} does not exists in the current web.", typeName);
			throw new ArgumentOutOfRangeException("typeName");
		}
		SPListItemEntityMetadata sPListItemEntityMetadata = new SPListItemEntityMetadata(value2);
		if (!EdmModelProvider.TryResolveResourceTypeFromDefaultProvider(m_proxyContext, typeof(SPListItem), out var edmType) || edmType == null)
		{
			ULS.SendTraceTag(2402499u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "Cannot find EdmType for SPListItem.");
			throw new InvalidOperationException();
		}
		IEdmEntityType edmEntityType = (IEdmEntityType)edmType;
		value = new EdmEntityType("SP.Data", typeName, edmEntityType);
		TypeInformation typeInformation = new TypeInformation();
		typeInformation.IsValueObject = false;
		typeInformation.BaseTypeFullName = "SP.ListItem";
		typeInformation.FullName = "SP.Data." + typeName;
		m_typeNameToEntityTypeMap[typeName] = value;
		m_typeNameToTypeInformationMap[typeName] = typeInformation;
		List<IEdmStructuralProperty> list = new List<IEdmStructuralProperty>();
		foreach (SPListItemEntityScalarPropertyInfo scalarFieldPropInfo in sPListItemEntityMetadata.ScalarFieldPropInfos)
		{
			if (edmEntityType.FindProperty(scalarFieldPropInfo.PropertyInfo.Name) != null)
			{
				continue;
			}
			IEdmType edmType3;
			if (scalarFieldPropInfo.PropertyInfo.PropertyODataType == ODataType.Primitive)
			{
				if (!EdmTypeUtility.TryGetEdmPrimitiveTypeReference(scalarFieldPropInfo.PropertyInfo.PropertyType, out var primitiveTypeReference))
				{
					ULS.SendTraceTag(2365446u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "Cannot get EDM type for {0}", scalarFieldPropInfo.PropertyInfo.PropertyType.FullName);
					throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "REST_CannotHandleType", scalarFieldPropInfo.PropertyInfo.PropertyType.FullName));
				}
				EdmStructuralProperty item = value.AddStructuralProperty(scalarFieldPropInfo.PropertyInfo.Name, primitiveTypeReference.PrimitiveKind(), isNullable: true);
				if (scalarFieldPropInfo.PropertyInfo.Name == "ID")
				{
					list.Add(item);
				}
				scalarFieldPropInfo.PropertyInfo.PropertyTypeFullName = primitiveTypeReference.FullName();
				PropertyInformation propertyInformation = new PropertyInformation();
				propertyInformation.Name = scalarFieldPropInfo.PropertyInfo.Name;
				propertyInformation.PropertyType = scalarFieldPropInfo.PropertyInfo.PropertyType;
				if (propertyInformation.PropertyType.IsValueType)
				{
					propertyInformation.PropertyType = typeof(Nullable<>).MakeGenericType(propertyInformation.PropertyType);
				}
				typeInformation.Properties.Add(propertyInformation);
			}
			else if (scalarFieldPropInfo.PropertyInfo.PropertyODataType == ODataType.MultiValue)
			{
				IEdmTypeReference edmTypeReference = null;
				Type elementType = Microsoft.SharePoint.Utilities.ExpressionUtility.GetElementType(scalarFieldPropInfo.PropertyInfo.PropertyType);
				if (elementType == null)
				{
					ULS.SendTraceTag(2365447u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "Cannot handle type {0}", scalarFieldPropInfo.PropertyInfo.PropertyType.FullName);
					throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "REST_CannotHandleType", scalarFieldPropInfo.PropertyInfo.PropertyType.FullName));
				}
				IEdmPrimitiveTypeReference primitiveTypeReference2 = null;
				IEdmType edmType2;
				if (EdmTypeUtility.TryGetEdmPrimitiveTypeReference(elementType, out primitiveTypeReference2))
				{
					edmTypeReference = primitiveTypeReference2;
				}
				else if (EdmModelProvider.TryResolveResourceTypeFromDefaultProvider(m_proxyContext, elementType, out edmType2) && edmType2.TypeKind == EdmTypeKind.Complex)
				{
					edmTypeReference = new EdmComplexTypeReference((IEdmComplexType)edmType2, isNullable: true);
				}
				if (edmTypeReference == null)
				{
					ULS.SendTraceTag(2365448u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.High, "Cannot get EDM type for {0}", elementType.FullName);
					throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "REST_CannotHandleType", elementType.FullName));
				}
				EdmCollectionTypeReference type = new EdmCollectionTypeReference(new EdmCollectionType(edmTypeReference), isNullable: true);
				value.AddStructuralProperty(scalarFieldPropInfo.PropertyInfo.Name, type);
				scalarFieldPropInfo.PropertyInfo.PropertyTypeFullName = Utility.GetCollectionTypeName(edmTypeReference.FullName());
				typeInformation.Properties.Add(scalarFieldPropInfo.PropertyInfo);
			}
			else if (scalarFieldPropInfo.PropertyInfo.PropertyODataType == ODataType.ComplexType && RESTfulOperationContext.Current != null && EdmModelProvider.TryResolveResourceTypeFromDefaultProvider(m_proxyContext, scalarFieldPropInfo.PropertyInfo.PropertyType, out edmType3))
			{
				IEdmComplexType edmComplexType = edmType3 as IEdmComplexType;
				value.AddStructuralProperty(scalarFieldPropInfo.PropertyInfo.Name, new EdmComplexTypeReference(edmComplexType, isNullable: true));
				scalarFieldPropInfo.PropertyInfo.PropertyTypeFullName = edmComplexType.FullName();
				typeInformation.Properties.Add(scalarFieldPropInfo.PropertyInfo);
			}
		}
		foreach (SPFieldLookup navigationField in sPListItemEntityMetadata.NavigationFields)
		{
			string entityPropertyName = SPListItemEntityMetadata.GetEntityPropertyName(navigationField);
			if (edmEntityType.FindProperty(entityPropertyName) != null)
			{
				continue;
			}
			SPList value3 = null;
			Guid key = ((!(navigationField is SPFieldUser)) ? new Guid(navigationField.LookupList) : SPContext.Current.Web.UserInfoListId);
			if (m_listIdToListMap.TryGetValue(key, out value3))
			{
				string listItemEntityTypeName = SPListItemEntityMetadata.GetListItemEntityTypeName(value3);
				if (!m_typeNameToListMap.ContainsKey(listItemEntityTypeName))
				{
					m_typeNameToListMap[listItemEntityTypeName] = value2;
				}
				IEdmEntityType edmEntityType2 = ((!useStrongTypedLookupField) ? edmEntityType : GetResourceType(listItemEntityTypeName, useStrongTypedLookupField));
				EdmNavigationPropertyInfo edmNavigationPropertyInfo = new EdmNavigationPropertyInfo();
				edmNavigationPropertyInfo.Target = edmEntityType2;
				edmNavigationPropertyInfo.Name = entityPropertyName;
				if (navigationField.AllowMultipleValues)
				{
					edmNavigationPropertyInfo.TargetMultiplicity = EdmMultiplicity.Many;
				}
				else
				{
					edmNavigationPropertyInfo.TargetMultiplicity = EdmMultiplicity.ZeroOrOne;
				}
				value.AddUnidirectionalNavigation(edmNavigationPropertyInfo);
				PropertyInformation propertyInformation2 = new PropertyInformation();
				propertyInformation2.Name = entityPropertyName;
				if (navigationField.AllowMultipleValues)
				{
					propertyInformation2.PropertyTypeFullName = Utility.GetCollectionTypeName(edmEntityType2.FullName());
				}
				else
				{
					propertyInformation2.PropertyTypeFullName = edmEntityType2.FullName();
				}
				typeInformation.Properties.Add(propertyInformation2);
			}
			else
			{
				ULS.SendTraceTag(2365449u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "The target list of field {0}, {1}, does not exists in the current web or the current user does not have permissioin to see it. Skip it.", navigationField.Title, navigationField.InternalName);
			}
		}
		AddMembersFromBaseTypeInformation(typeInformation);
		return value;
	}

	private void AddMembersFromBaseTypeInformation(TypeInformation typeInformation)
	{
		if (!EdmModelProvider.TryResolveTypeInformationFromDefaultProvider(m_proxyContext, typeof(SPListItem), out var typeInformation2))
		{
			ULS.SendTraceTag(2365450u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Verbose, "Cannot get type information for {0}", typeof(SPListItem));
			throw new ClientServiceException();
		}
		foreach (PropertyInformation propInfo in typeInformation2.Properties)
		{
			if (!propInfo.IsStatic && !typeInformation.Properties.Any((PropertyInformation p) => p.Name == propInfo.Name))
			{
				typeInformation.Properties.Add(propInfo);
			}
		}
		foreach (MethodInformation methodInfo in typeInformation2.Methods)
		{
			if (!methodInfo.IsStatic && !typeInformation.Methods.Any((MethodInformation m) => m.Name == methodInfo.Name))
			{
				typeInformation.Methods.Add(methodInfo);
			}
		}
	}
}
