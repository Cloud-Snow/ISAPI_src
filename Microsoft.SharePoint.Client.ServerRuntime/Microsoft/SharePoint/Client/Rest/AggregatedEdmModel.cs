using System;
using System.Collections.Generic;
using Microsoft.Data.Edm;
using Microsoft.Data.Edm.Annotations;
using Microsoft.Data.Edm.Library;
using Microsoft.Data.Edm.Library.Annotations;
using Microsoft.Data.Edm.Library.Values;

namespace Microsoft.SharePoint.Client.Rest;

internal sealed class AggregatedEdmModel : IEdmModel, IEdmElement
{
	internal const string VisualStudioCodeGenNamespace = "Com.Microsoft.VisualStudio.CodeGen";

	internal const string IsBeta = "IsBeta";

	private const string ValueTermGenerateEntitySetProperties = "GenerateEntitySetProperties";

	private List<IEdmModel> m_models;

	private ProxyContext m_proxyContext;

	private EdmModelUsage m_usage;

	private EdmDirectValueAnnotationsManager m_directValueAnnotationsManager;

	private object m_target;

	private IEnumerable<EdmModelProvider> m_edmModelProviders;

	internal object Target => m_target;

	private IEnumerable<EdmModelProvider> EdmModelProviders
	{
		get
		{
			if (m_edmModelProviders == null)
			{
				m_edmModelProviders = ProxyMap.CreateEdmModelProviders(m_proxyContext.ServiceHost);
				foreach (EdmModelProvider edmModelProvider in m_edmModelProviders)
				{
					edmModelProvider.Init(m_proxyContext, m_usage, m_target);
				}
			}
			return m_edmModelProviders;
		}
	}

	private List<IEdmModel> Models
	{
		get
		{
			if (m_models == null)
			{
				m_models = new List<IEdmModel>();
				List<EdmModelProvider> list = new List<EdmModelProvider>();
				list.Add(new ClientCallableEdmModelProvider());
				list.AddRange(EdmModelProviders);
				foreach (EdmModelProvider item in list)
				{
					IEdmModel edmModel = ((m_target == null) ? item.GetEdmModel(m_proxyContext, m_usage) : item.GetEdmModel(m_proxyContext, m_usage, m_target));
					if (edmModel != null)
					{
						m_models.Add(edmModel);
					}
				}
			}
			return m_models;
		}
	}

	public IEnumerable<IEdmSchemaElement> SchemaElements
	{
		get
		{
			foreach (IEdmModel model in Models)
			{
				foreach (IEdmSchemaElement schemaElement in model.SchemaElements)
				{
					yield return schemaElement;
				}
			}
		}
	}

	public IEnumerable<IEdmVocabularyAnnotation> VocabularyAnnotations
	{
		get
		{
			foreach (IEdmModel model in Models)
			{
				if (model.VocabularyAnnotations != null)
				{
					foreach (IEdmVocabularyAnnotation vocabularyAnnotation in model.VocabularyAnnotations)
					{
						yield return vocabularyAnnotation;
					}
				}
				foreach (IEdmEntityContainer container in model.EntityContainers())
				{
					yield return new EdmValueAnnotation(container, new EdmValueTerm("Com.Microsoft.VisualStudio.CodeGen", "GenerateEntitySetProperties", EdmPrimitiveTypeKind.Boolean), new EdmBooleanConstant(value: false));
				}
			}
		}
	}

	public IEnumerable<IEdmModel> ReferencedModels
	{
		get
		{
			foreach (IEdmModel model in Models)
			{
				if (model.ReferencedModels == null)
				{
					continue;
				}
				foreach (IEdmModel referencedModel in model.ReferencedModels)
				{
					yield return referencedModel;
				}
			}
		}
	}

	public IEdmDirectValueAnnotationsManager DirectValueAnnotationsManager
	{
		get
		{
			if (m_directValueAnnotationsManager == null)
			{
				m_directValueAnnotationsManager = new EdmDirectValueAnnotationsManager();
			}
			return m_directValueAnnotationsManager;
		}
	}

	public AggregatedEdmModel(ProxyContext proxyContext, EdmModelUsage usage, object target = null)
	{
		if (proxyContext == null)
		{
			throw new ArgumentNullException("proxyContext");
		}
		m_proxyContext = proxyContext;
		m_usage = usage;
		m_target = target;
	}

	public IEdmEntityContainer FindDeclaredEntityContainer(string name)
	{
		IEdmEntityContainer edmEntityContainer = null;
		foreach (IEdmModel model in Models)
		{
			edmEntityContainer = model.FindDeclaredEntityContainer(name);
			if (edmEntityContainer != null)
			{
				return edmEntityContainer;
			}
		}
		return edmEntityContainer;
	}

	public IEdmSchemaType FindDeclaredType(string qualifiedName)
	{
		IEdmSchemaType edmSchemaType = null;
		foreach (IEdmModel model in Models)
		{
			edmSchemaType = model.FindDeclaredType(qualifiedName);
			if (edmSchemaType != null)
			{
				return edmSchemaType;
			}
		}
		return edmSchemaType;
	}

	public IEnumerable<IEdmFunction> FindDeclaredFunctions(string qualifiedName)
	{
		foreach (IEdmModel model in Models)
		{
			IEnumerable<IEdmFunction> funcs = model.FindDeclaredFunctions(qualifiedName);
			if (funcs == null)
			{
				continue;
			}
			foreach (IEdmFunction item in funcs)
			{
				yield return item;
			}
		}
	}

	public IEdmValueTerm FindDeclaredValueTerm(string qualifiedName)
	{
		IEdmValueTerm edmValueTerm = null;
		foreach (IEdmModel model in Models)
		{
			edmValueTerm = model.FindDeclaredValueTerm(qualifiedName);
			if (edmValueTerm != null)
			{
				return edmValueTerm;
			}
		}
		return edmValueTerm;
	}

	public IEnumerable<IEdmVocabularyAnnotation> FindDeclaredVocabularyAnnotations(IEdmVocabularyAnnotatable element)
	{
		foreach (IEdmModel model in Models)
		{
			IEnumerable<IEdmVocabularyAnnotation> annotations = model.FindDeclaredVocabularyAnnotations(element);
			if (annotations == null)
			{
				continue;
			}
			foreach (IEdmValueAnnotation item in annotations)
			{
				yield return item;
			}
		}
		if (element is IEdmEntityContainer container)
		{
			yield return new EdmValueAnnotation(container, new EdmValueTerm("Com.Microsoft.VisualStudio.CodeGen", "GenerateEntitySetProperties", EdmPrimitiveTypeKind.Boolean), new EdmBooleanConstant(value: false));
		}
	}

	public IEnumerable<IEdmStructuredType> FindDirectlyDerivedTypes(IEdmStructuredType baseType)
	{
		foreach (IEdmModel model in Models)
		{
			IEnumerable<IEdmStructuredType> types = model.FindDirectlyDerivedTypes(baseType);
			if (types == null)
			{
				continue;
			}
			foreach (IEdmStructuredType item in types)
			{
				yield return item;
			}
		}
	}
}
