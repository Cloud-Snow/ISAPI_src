using System;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.MetadataModel;

internal class EntityCommon
{
	private static EntityCommon instance;

	private static object sync = new object();

	public static EntityCommon Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new EntityCommon();
					}
				}
			}
			return instance;
		}
	}

	protected EntityCommon()
	{
	}

	public IView GetCreatorView(IEntity @this, string constructorName)
	{
		if (constructorName == null)
		{
			throw new ArgumentNullException("constructorName");
		}
		IMethodInstance methodInstance = @this.GetMethodInstances()[constructorName];
		if (methodInstance.MethodInstanceType == MethodInstanceType.Creator)
		{
			return new View(methodInstance);
		}
		if (methodInstance.MethodInstanceType == MethodInstanceType.SpecificFinder)
		{
			return new View(methodInstance, ignoreReadOnly: true);
		}
		throw new MetadataObjectNotFoundException(typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CantGetCreatorView"), new object[3] { constructorName, @this.Namespace, @this.Name }), ExceptionHelper.Instance);
	}

	public IView GetUpdaterView(IEntity @this, string updaterName)
	{
		if (updaterName == null)
		{
			throw new ArgumentNullException("updaterName");
		}
		return GetMethodInstanceView(@this, updaterName, MethodInstanceType.Updater);
	}

	public IView GetFinderView(IEntity @this, string finderName)
	{
		if (finderName == null)
		{
			throw new ArgumentNullException("finderName");
		}
		return GetMethodInstanceView(@this, finderName, MethodInstanceType.Finder);
	}

	public IView GetSpecificFinderView(IEntity @this, string specificFinderName)
	{
		if (specificFinderName == null)
		{
			throw new ArgumentNullException("specificFinderName");
		}
		return GetMethodInstanceView(@this, specificFinderName, MethodInstanceType.SpecificFinder);
	}

	public IView GetBulkSpecificFinderView(IEntity @this, string bulkSpecificFinderName)
	{
		if (bulkSpecificFinderName == null)
		{
			throw new ArgumentNullException("bulkSpecificFinderName");
		}
		return GetMethodInstanceView(@this, bulkSpecificFinderName, MethodInstanceType.BulkSpecificFinder);
	}

	public IView GetAssociationView(IEntity @this, IAssociation association)
	{
		if (association == null)
		{
			throw new ArgumentNullException("association");
		}
		if (association.GetDestination().Id != @this.Id)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BadAssociation"), @this.Name, @this.Id, association.Name, association.Id), "association");
		}
		return new View(association);
	}

	public IView GetIdentityEnumeratorView(IEntity @this)
	{
		return GetMethodInstanceView(@this, MethodInstanceType.IdEnumerator);
	}

	public IView GetBulkIdentityEnumeratorView(IEntity @this)
	{
		return GetMethodInstanceView(@this, MethodInstanceType.BulkIdEnumerator);
	}

	public IView GetChangedIdentityEnumeratorView(IEntity @this)
	{
		return GetMethodInstanceView(@this, MethodInstanceType.ChangedIdEnumerator);
	}

	public IView GetDeletedIdentityEnumeratorView(IEntity @this)
	{
		return GetMethodInstanceView(@this, MethodInstanceType.DeletedIdEnumerator);
	}

	public IView GetDefaultSpecificFinderView(IEntity @this)
	{
		return new View(GetDefaultSpecificFinderMethodInstance(@this));
	}

	public IView GetDefaultBulkSpecificFinderView(IEntity @this)
	{
		return new View(GetDefaultBulkSpecificFinderMethodInstance(@this));
	}

	protected virtual IView GetMethodInstanceView(IEntity @this, MethodInstanceType forceType)
	{
		INamedMethodInstanceDictionary methodInstances = @this.GetMethodInstances(forceType);
		if (methodInstances.Count == 1)
		{
			return new View(methodInstances[0].Value);
		}
		throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
		{
			forceType.ToString(),
			@this.Name,
			@this.Namespace
		}), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
		{
			"MethodInstanceType",
			forceType.ToString()
		}), ExceptionHelper.Instance);
	}

	protected virtual IView GetMethodInstanceView(IEntity @this, string methodInstanceName, MethodInstanceType forceType)
	{
		if (methodInstanceName == null)
		{
			throw new ArgumentNullException("methodInstanceName");
		}
		if (!@this.GetMethodInstances(forceType).TryGetValue(methodInstanceName, out var value))
		{
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CantGetMethodInstanceWithName"), forceType.ToString(), methodInstanceName, @this.Name, @this.Namespace), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
			{
				"MethodInstanceType",
				forceType.ToString()
			}), ExceptionHelper.Instance);
		}
		return new View(value);
	}

	public IMethodInstance GetDefaultFinderMethodInstance(IEntity @this)
	{
		return GetDefaultMethodInstance(@this, MethodInstanceType.Finder);
	}

	internal IMethodInstance GetDefaultSpecificFinderMethodInstance(IEntity @this)
	{
		return GetDefaultMethodInstance(@this, MethodInstanceType.SpecificFinder);
	}

	internal IMethodInstance GetDefaultBulkSpecificFinderMethodInstance(IEntity @this)
	{
		return GetDefaultMethodInstance(@this, MethodInstanceType.BulkSpecificFinder);
	}

	internal IMethodInstance GetDefaultAccessCheckerMethodInstance(IEntity @this)
	{
		return GetDefaultMethodInstance(@this, MethodInstanceType.AccessChecker);
	}

	internal IMethodInstance GetDefaultSubscriberMethodInstance(IEntity @this)
	{
		return GetDefaultMethodInstance(@this, MethodInstanceType.EventSubscriber);
	}

	internal IMethodInstance GetDefaultUnsubscriberMethodInstance(IEntity @this)
	{
		return GetDefaultMethodInstance(@this, MethodInstanceType.EventUnsubscriber);
	}

	protected virtual IMethodInstance GetDefaultMethodInstance(IEntity @this, MethodInstanceType type)
	{
		INamedMethodInstanceDictionary methodInstances = @this.GetMethodInstances(type);
		if (methodInstances.Count == 1)
		{
			return methodInstances[0].Value;
		}
		foreach (IMethodInstance value in methodInstances.Values)
		{
			if (value.IsDefault)
			{
				return value;
			}
		}
		throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_CannotFindDefaultMethodInstance"), new object[3] { type, @this.Name, @this.Namespace }), typeof(IMethodInstance), "Default", ExceptionHelper.Instance);
	}

	internal IStreamableFieldDescriptorCollection GetStreamableFields(IDataClass dataClass)
	{
		INamedMethodInstanceDictionary methodInstances = dataClass.GetMethodInstances(MethodInstanceType.StreamAccessor);
		StreamableFieldDescriptorCollection streamableFieldDescriptorCollection = new StreamableFieldDescriptorCollection();
		foreach (IMethodInstance value in methodInstances.Values)
		{
			StreamableFieldDescriptor t = new StreamableFieldDescriptor(value);
			streamableFieldDescriptorCollection.Add(t);
		}
		return streamableFieldDescriptorCollection;
	}
}
