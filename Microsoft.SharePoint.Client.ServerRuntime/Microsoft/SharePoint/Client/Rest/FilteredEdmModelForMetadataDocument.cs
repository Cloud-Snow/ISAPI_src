using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using Microsoft.Data.Edm;
using Microsoft.Data.Edm.Annotations;

namespace Microsoft.SharePoint.Client.Rest;

internal class FilteredEdmModelForMetadataDocument : IEdmModel, IEdmElement
{
	private IEdmModel m_model;

	private ISet<string> m_excludedTypeFullNames;

	private ProxyContext m_proxyContext;

	private Dictionary<string, FilteredEdmEntityContainer> m_filteredEdmEntityContainer;

	public IEdmDirectValueAnnotationsManager DirectValueAnnotationsManager => m_model.DirectValueAnnotationsManager;

	public IEnumerable<IEdmModel> ReferencedModels => m_model.ReferencedModels;

	public IEnumerable<IEdmSchemaElement> SchemaElements
	{
		get
		{
			IEnumerable<IEdmSchemaElement> elements = m_model.SchemaElements;
			if (elements == null)
			{
				yield break;
			}
			foreach (IEdmSchemaElement element in elements)
			{
				if (element is IEdmEntityContainer container)
				{
					yield return GetFilteredEdmEntityContainer(container);
				}
				else if (!IsEdmSchemaElementExcluded(element))
				{
					yield return element;
				}
			}
		}
	}

	public IEnumerable<IEdmVocabularyAnnotation> VocabularyAnnotations
	{
		get
		{
			IEnumerable<IEdmVocabularyAnnotation> vocabularyAnnotations = m_model.VocabularyAnnotations;
			if (vocabularyAnnotations == null)
			{
				return vocabularyAnnotations;
			}
			return vocabularyAnnotations.Where((IEdmVocabularyAnnotation annotation) => annotation.Target != null && !IsEdmVocabularyAnnotatableExcluded(annotation.Target));
		}
	}

	public FilteredEdmModelForMetadataDocument(IEdmModel model, ISet<string> excludedTypeFullNames, ProxyContext proxyContext)
	{
		if (model == null)
		{
			throw new ArgumentNullException("model");
		}
		if (excludedTypeFullNames == null)
		{
			throw new ArgumentNullException("excludedTypeFullNames");
		}
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		m_model = model;
		m_excludedTypeFullNames = excludedTypeFullNames;
		m_proxyContext = proxyContext;
		m_filteredEdmEntityContainer = new Dictionary<string, FilteredEdmEntityContainer>();
	}

	public IEdmEntityContainer FindDeclaredEntityContainer(string name)
	{
		IEdmEntityContainer edmEntityContainer = m_model.FindDeclaredEntityContainer(name);
		if (edmEntityContainer == null)
		{
			return edmEntityContainer;
		}
		return GetFilteredEdmEntityContainer(edmEntityContainer);
	}

	public IEnumerable<IEdmFunction> FindDeclaredFunctions(string qualifiedName)
	{
		IEnumerable<IEdmFunction> enumerable = m_model.FindDeclaredFunctions(qualifiedName);
		if (enumerable == null)
		{
			return enumerable;
		}
		return enumerable.Where((IEdmFunction func) => !IsEdmFunctionExcluded(func));
	}

	public IEdmSchemaType FindDeclaredType(string qualifiedName)
	{
		IEdmSchemaType edmSchemaType = m_model.FindDeclaredType(qualifiedName);
		if (IsEdmSchemaElementExcluded(edmSchemaType))
		{
			return null;
		}
		return edmSchemaType;
	}

	public IEdmValueTerm FindDeclaredValueTerm(string qualifiedName)
	{
		return m_model.FindDeclaredValueTerm(qualifiedName);
	}

	public IEnumerable<IEdmVocabularyAnnotation> FindDeclaredVocabularyAnnotations(IEdmVocabularyAnnotatable element)
	{
		return m_model.FindDeclaredVocabularyAnnotations(element);
	}

	public IEnumerable<IEdmStructuredType> FindDirectlyDerivedTypes(IEdmStructuredType baseType)
	{
		IEnumerable<IEdmStructuredType> enumerable = m_model.FindDirectlyDerivedTypes(baseType);
		if (enumerable == null)
		{
			return enumerable;
		}
		return enumerable.Where((IEdmStructuredType type) => !IsEdmStructuredTypeExcluded(type));
	}

	private FilteredEdmEntityContainer GetFilteredEdmEntityContainer(IEdmEntityContainer container)
	{
		if (m_filteredEdmEntityContainer.TryGetValue(container.FullName(), out var value))
		{
			return value;
		}
		value = new FilteredEdmEntityContainer(container, this);
		m_filteredEdmEntityContainer[container.FullName()] = value;
		return value;
	}

	private bool IsEdmComplexTypeExcluded(IEdmComplexType type)
	{
		if (m_excludedTypeFullNames.Contains(type.FullName()))
		{
			m_proxyContext.ServiceHost.SendTraceTag(6625375u, TraceLevel.Verbose, "ComplexType {0} is excluded", type.FullName());
			return true;
		}
		return false;
	}

	private bool IsEdmEntityTypeExcluded(IEdmEntityType type)
	{
		if (m_excludedTypeFullNames.Contains(type.FullName()))
		{
			m_proxyContext.ServiceHost.SendTraceTag(6625376u, TraceLevel.Verbose, "EntityType {0} is excluded", type.FullName());
			return true;
		}
		return false;
	}

	private bool IsTypeDefinitionExcluded(IEdmSchemaElement elem)
	{
		if (m_excludedTypeFullNames.Contains(elem.FullName()))
		{
			m_proxyContext.ServiceHost.SendTraceTag(6625377u, TraceLevel.Verbose, "Type {0} is excluded", elem.FullName());
			return true;
		}
		return false;
	}

	private bool IsEdmSchemaElementExcluded(IEdmSchemaElement elem)
	{
		if (elem.SchemaElementKind == EdmSchemaElementKind.TypeDefinition)
		{
			return IsTypeDefinitionExcluded(elem);
		}
		if (elem.SchemaElementKind == EdmSchemaElementKind.Function && elem is IEdmFunction func)
		{
			return IsEdmFunctionExcluded(func);
		}
		return false;
	}

	private bool IsEdmFunctionExcluded(IEdmFunction func)
	{
		if (func.ReturnType != null && IsEdmTypeReferenceExcluded(func.ReturnType))
		{
			m_proxyContext.ServiceHost.SendTraceTag(6625412u, TraceLevel.Verbose, "Func {0} is excluded", func.FullName());
			return true;
		}
		foreach (IEdmFunctionParameter parameter in func.Parameters)
		{
			if (IsEdmTypeReferenceExcluded(parameter.Type))
			{
				m_proxyContext.ServiceHost.SendTraceTag(6625413u, TraceLevel.Verbose, "Func {0} is excluded", func.FullName());
				return true;
			}
		}
		return false;
	}

	private bool IsEdmVocabularyAnnotatableExcluded(IEdmVocabularyAnnotatable annotatable)
	{
		if (annotatable is IEdmSchemaElement elem)
		{
			return IsEdmSchemaElementExcluded(elem);
		}
		if (annotatable is IEdmFunction func)
		{
			return IsEdmFunctionExcluded(func);
		}
		return false;
	}

	private bool IsEdmStructuredTypeExcluded(IEdmStructuredType type)
	{
		if (type is IEdmComplexType type2)
		{
			return IsEdmComplexTypeExcluded(type2);
		}
		if (type is IEdmEntityType type3)
		{
			return IsEdmEntityTypeExcluded(type3);
		}
		return false;
	}

	private bool IsEdmTypeReferenceExcluded(IEdmTypeReference typeRef)
	{
		if (typeRef is IEdmCollectionTypeReference type)
		{
			return IsEdmTypeReferenceExcluded(type.ElementType());
		}
		return m_excludedTypeFullNames.Contains(typeRef.FullName());
	}

	internal bool IsEdmEntityContainerElementExcluded(IEdmEntityContainerElement element)
	{
		if (element is IEdmEntitySet set)
		{
			return IsEdmEntitySetExcluded(set);
		}
		if (element is IEdmFunctionImport func)
		{
			return IsEdmFunctionImportExcluded(func);
		}
		return false;
	}

	internal bool IsEdmEntitySetExcluded(IEdmEntitySet set)
	{
		return IsEdmEntityTypeExcluded(set.ElementType);
	}

	internal bool IsEdmFunctionImportExcluded(IEdmFunctionImport func)
	{
		if (func.ReturnType != null && IsEdmTypeReferenceExcluded(func.ReturnType))
		{
			m_proxyContext.ServiceHost.SendTraceTag(6625414u, TraceLevel.Verbose, "FuncImport {0} is excluded", func.Name);
			return true;
		}
		if (func.Parameters != null)
		{
			foreach (IEdmFunctionParameter parameter in func.Parameters)
			{
				if (IsEdmTypeReferenceExcluded(parameter.Type))
				{
					m_proxyContext.ServiceHost.SendTraceTag(6625415u, TraceLevel.Verbose, "FuncImport {0} is excluded", func.Name);
					return true;
				}
			}
		}
		string namespaceFromGlobalFunctionImportName = ODataUtility.GetNamespaceFromGlobalFunctionImportName(func.Name);
		if (m_excludedTypeFullNames.Contains(namespaceFromGlobalFunctionImportName))
		{
			m_proxyContext.ServiceHost.SendTraceTag(6625416u, TraceLevel.Verbose, "FuncImport {0} is excluded", func.Name);
			return true;
		}
		return false;
	}
}
