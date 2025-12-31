using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Security;
using System.Security.Permissions;
using System.ServiceModel;
using System.Text;
using System.Threading;
using System.Web;
using System.Web.Configuration;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Offlining;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Offlining;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal class EntityRuntime : DataClassRuntime
{
	private const string LooselyEncodedString = "{0}:{1}";

	private const string IsDeliveryAddressProperty = "IsDeliveryAddress";

	private const string IsEventTypeProperty = "IsEventType";

	private const string SubscriptionIdNameProperty = "SubscriptionIdName";

	private const string IsOnBehalfOfProperty = "IsOnBehalfOfField";

	private static EntityRuntime instance;

	private static object sync = new object();

	private IOfflineController offlineController;

	public new static EntityRuntime Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new EntityRuntime();
					}
				}
			}
			return instance;
		}
	}

	public IOfflineController OfflineController
	{
		get
		{
			return offlineController;
		}
		internal set
		{
			offlineController = value;
		}
	}

	protected EntityRuntime()
	{
	}

	public IEntityInstanceEnumerator EnumerateIdentities(IEntity @this, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		if (filterCollection == null)
		{
			throw new ArgumentNullException("filterCollection");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (@this.GetLobSystem().Id != lobSystemInstance.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		INamedMethodInstanceDictionary methodInstances = @this.GetMethodInstances(MethodInstanceType.IdEnumerator);
		if (methodInstances.Count == 0)
		{
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
			{
				MethodInstanceType.IdEnumerator.ToString(),
				@this.Name,
				@this.Namespace
			}), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
			{
				"MethodInstanceType",
				MethodInstanceType.IdEnumerator.ToString()
			}), ExceptionHelper.Instance);
		}
		IMethodInstance value = methodInstances[0].Value;
		return EntityInstanceEnumeratorFactory.CreateEntityInstanceEnumerator(@this, value, filterCollection, lobSystemInstance, delegate(IEntity e, IMethodInstance mi, IFilterCollection fc, ILobSystemInstance lsi)
		{
			object obj = ExecuteFiltered(e, fc, mi, lsi);
			if (!(obj is IEntityInstanceEnumerator result))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), mi, mi.GetMethod().GetDataClass().Name, mi.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, mi.MethodInstanceType.ToString()));
			}
			return result;
		});
	}

	public IEntityInstanceEnumerator EnumerateChangedIdentities(IEntity @this, DateTime timeStamp, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		if (filterCollection == null)
		{
			throw new ArgumentNullException("filterCollection");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (@this.GetLobSystem().Id != lobSystemInstance.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		INamedMethodInstanceDictionary methodInstances = @this.GetMethodInstances(MethodInstanceType.ChangedIdEnumerator);
		if (methodInstances.Count == 0)
		{
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
			{
				MethodInstanceType.ChangedIdEnumerator.ToString(),
				@this.Name,
				@this.Namespace
			}), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
			{
				"MethodInstanceType",
				MethodInstanceType.ChangedIdEnumerator.ToString()
			}), ExceptionHelper.Instance);
		}
		IMethodInstance value = methodInstances[0].Value;
		FilterCollection filterCollection2 = new FilterCollection();
		foreach (IFilter item in filterCollection)
		{
			filterCollection2.Add(item);
		}
		TimestampFilter timestampFilter = TimestampFilter.GetTimestampFilter(value);
		timestampFilter.SetValue(timeStamp);
		filterCollection2.Add(timestampFilter);
		return EntityInstanceEnumeratorFactory.CreateEntityInstanceEnumerator(@this, value, filterCollection2, lobSystemInstance, delegate(IEntity e, IMethodInstance mi, IFilterCollection filters, ILobSystemInstance lsi)
		{
			object obj = ExecuteFiltered(e, filters, mi, lsi);
			if (!(obj is IEntityInstanceEnumerator result))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), mi, mi.GetMethod().GetDataClass().Name, mi.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, mi.MethodInstanceType.ToString()));
			}
			return result;
		});
	}

	public IEntityInstanceEnumerator EnumerateDeletedIdentities(IEntity @this, DateTime timeStamp, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		if (filterCollection == null)
		{
			throw new ArgumentNullException("filterCollection");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (@this.GetLobSystem().Id != lobSystemInstance.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		INamedMethodInstanceDictionary methodInstances = @this.GetMethodInstances(MethodInstanceType.DeletedIdEnumerator);
		if (methodInstances.Count == 0)
		{
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
			{
				MethodInstanceType.DeletedIdEnumerator.ToString(),
				@this.Name,
				@this.Namespace
			}), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
			{
				"MethodInstanceType",
				MethodInstanceType.DeletedIdEnumerator.ToString()
			}), ExceptionHelper.Instance);
		}
		IMethodInstance value = methodInstances[0].Value;
		FilterCollection filterCollection2 = new FilterCollection();
		foreach (IFilter item in filterCollection)
		{
			filterCollection2.Add(item);
		}
		TimestampFilter timestampFilter = TimestampFilter.GetTimestampFilter(value);
		timestampFilter.SetValue(timeStamp);
		filterCollection2.Add(timestampFilter);
		return EntityInstanceEnumeratorFactory.CreateEntityInstanceEnumerator(@this, value, filterCollection2, lobSystemInstance, delegate(IEntity e, IMethodInstance mi, IFilterCollection filters, ILobSystemInstance lsi)
		{
			object obj = ExecuteFiltered(e, filters, mi, lsi);
			if (!(obj is IEntityInstanceEnumerator result))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), mi, mi.GetMethod().GetDataClass().Name, mi.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, mi.MethodInstanceType.ToString()));
			}
			return result;
		});
	}

	public object ExecuteScalar(IEntity @this, string methodInstanceName, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
	{
		if (methodInstanceName == null)
		{
			throw new ArgumentNullException("methodInstanceName");
		}
		if (filterCollection == null)
		{
			throw new ArgumentNullException("filterCollection");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (lobSystemInstance.GetLobSystem().Id != @this.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		IMethodInstance methodInstance = @this.GetMethodInstance(methodInstanceName, MethodInstanceType.Scalar);
		return ExecuteFiltered(@this, filterCollection, methodInstance, lobSystemInstance);
	}

	public IEntityInstance FindSpecific(IEntity @this, Identity identifierValue, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		return FindSpecific(@this, identifierValue, lobSystemInstance, operationMode, readNow: true);
	}

	public IEntityInstance FindSpecific(IEntity thisEntity, object identifierValue, string specificFinderName, ILobSystemInstance lobSystemInstance)
	{
		if (identifierValue == null)
		{
			throw new ArgumentNullException("identifierValue");
		}
		IIdentifierCollection identifiers = thisEntity.GetIdentifiers();
		if (identifiers.Count != 1)
		{
			throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs4"));
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		return thisEntity.FindSpecific(new Identity(new object[1] { identifierValue }), specificFinderName, lobSystemInstance);
	}

	public IEntityInstance FindSpecific(IEntity thisEntity, Identity entityInstanceIdentity, string specificFinderName, ILobSystemInstance lobSystemInstance)
	{
		if (entityInstanceIdentity == null)
		{
			throw new ArgumentNullException("entityInstanceIdentity");
		}
		if (entityInstanceIdentity.IsTemporary)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineMode"));
		}
		IIdentifierCollection identifiers = thisEntity.GetIdentifiers();
		object[] identifierValues = entityInstanceIdentity.GetIdentifierValues();
		if (identifierValues.Length != identifiers.Count)
		{
			throw new ArgumentOutOfRangeException("subIdentifierValues", string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_IdentifierCountMismatch"), thisEntity.Namespace, thisEntity.Name, thisEntity.GetIdentifierCount(), entityInstanceIdentity.IdentifierCount));
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		if (identifierValues.Length == 0 && thisEntity.GetIdentifierCount() == 0)
		{
			throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs6"), thisEntity, "Identifiers", ExceptionHelper.Instance);
		}
		IMethodInstance methodInstance = thisEntity.GetMethodInstance(specificFinderName, MethodInstanceType.SpecificFinder);
		IMethod method = methodInstance.GetMethod();
		IMethodInternal methodInternal = method as IMethodInternal;
		IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
		object[] overrideArgs = methodInternal.CreateDefaultParameterInstancesInternal(methodInstance, nonReturnParameters);
		IdentifierProvider identifierProvider = new IdentifierProvider(overrideArgs, nonReturnParameters);
		CompositeIdentifier primaryIdentifier = identifierProvider.GetPrimaryIdentifier();
		primaryIdentifier.SetIdentity(entityInstanceIdentity);
		object obj = null;
		IEntityInstance entityInstance = null;
		IEntityInstanceEnumerator entityInstanceEnumerator = null;
		try
		{
			obj = ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstance, method, nonReturnParameters, ref overrideArgs, methodInstance.GetFilters());
			entityInstance = obj as IEntityInstance;
			if (entityInstance == null)
			{
				entityInstanceEnumerator = obj as IEntityInstanceEnumerator;
				if (entityInstanceEnumerator == null)
				{
					throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs10"), methodInstance, "ReturnParameter", ExceptionHelper.Instance);
				}
				if (!entityInstanceEnumerator.MoveNext())
				{
					throw new ObjectNotFoundException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs9"));
				}
				entityInstance = entityInstanceEnumerator.Current;
				if (entityInstanceEnumerator.MoveNext())
				{
					throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs8"));
				}
			}
		}
		catch (BackendNullReturnException inner)
		{
			throw new ObjectNotFoundException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs0"), inner);
		}
		finally
		{
			entityInstanceEnumerator?.Close();
		}
		return entityInstance;
	}

	public IEntityInstance FindSpecific(IEntity thisEntity, Identity entityInstanceIdentity, string specificFinderName, ILobSystemInstance lobSystemInstance, bool readNow)
	{
		return FindSpecific(thisEntity, entityInstanceIdentity, specificFinderName, lobSystemInstance, thisEntity.GetDefaultOperationMode(), readNow);
	}

	public IEntityInstance FindSpecific(IEntity @this, Identity identifierValue, ILobSystemInstance lobSystemInstance, OperationMode operationMode, bool readNow)
	{
		IMethodInstance defaultSpecificFinderMethodInstance = EntityCommon.Instance.GetDefaultSpecificFinderMethodInstance(@this);
		if (operationMode != null)
		{
			return FindSpecific(@this, identifierValue, defaultSpecificFinderMethodInstance.Name, lobSystemInstance, operationMode, readNow);
		}
		return FindSpecific(@this, identifierValue, defaultSpecificFinderMethodInstance.Name, lobSystemInstance, readNow);
	}

	public IFilterCollection GetDefaultFinderFilters(IEntity @this)
	{
		return EntityCommon.Instance.GetDefaultFinderMethodInstance(@this).GetFilters();
	}

	public IEntityInstanceEnumerator FindFiltered(IEntity @this, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		string name = EntityCommon.Instance.GetDefaultFinderMethodInstance(@this).Name;
		if (operationMode != null)
		{
			return FindFiltered(@this, filterCollection, name, lobSystemInstance, operationMode);
		}
		return FindFiltered(@this, filterCollection, name, lobSystemInstance);
	}

	public IEntityInstanceEnumerator FindFiltered(IEntity thisEntity, IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance)
	{
		if (filterCollection == null)
		{
			throw new ArgumentNullException("filterCollection");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		IMethodInstance methodInstance = thisEntity.GetMethodInstance(finderName, MethodInstanceType.Finder);
		return EntityInstanceEnumeratorFactory.CreateEntityInstanceEnumerator(thisEntity, methodInstance, filterCollection, lobSystemInstance, delegate(IEntity e, IMethodInstance mi, IFilterCollection fc, ILobSystemInstance lsi)
		{
			object obj = ExecuteFiltered(e, fc, mi, lsi);
			if (!(obj is IEntityInstanceEnumerator result))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), mi, mi.GetMethod().GetDataClass().Name, mi.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, mi.MethodInstanceType.ToString()));
			}
			return result;
		});
	}

	internal object ExecuteFiltered(IEntity @this, IFilterCollection filterCollection, IMethodInstance methodInstanceToExecute, ILobSystemInstance lobSystemInstance)
	{
		if (filterCollection == null)
		{
			throw new ArgumentNullException("filterCollection");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (lobSystemInstance.GetLobSystem().Id != @this.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
		}
		IMethod method = methodInstanceToExecute.GetMethod();
		IMethodInternal methodInternal = method as IMethodInternal;
		IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
		object[] overrideArgs = methodInternal.CreateDefaultParameterInstancesInternal(methodInstanceToExecute, nonReturnParameters);
		DataClassRuntime.ApplyFilters(overrideArgs, filterCollection, method, nonReturnParameters);
		return ExecuteInternal(@this, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstanceToExecute, method, nonReturnParameters, ref overrideArgs, filterCollection);
	}

	public virtual EntityInstanceReference CreateWithFields(IEntity thisEntity, IFieldValueDictionary fieldValues, Identity identity, AssociationEntityInstancesDictionary associationInfo, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
	{
		if (thisEntity == null)
		{
			throw new ArgumentNullException("thisEntity");
		}
		if (fieldValues == null)
		{
			throw new ArgumentNullException("fieldValues");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (operationMode == null)
		{
			throw new ArgumentNullException("operationMode");
		}
		if (((View)fieldValues.ViewDefinition).MethodInstance.MethodInstanceType != MethodInstanceType.SpecificFinder)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CreateWithFieldsDoesNotAcceptCreatorView"));
		}
		CacheUsage cacheUsage = ((operationMode.CacheUsage != CacheUsage.Default) ? operationMode.CacheUsage : thisEntity.GetDefaultOperationMode().CacheUsage);
		if (cacheUsage == CacheUsage.Online || OfflineController == null)
		{
			return CreateWithFields(thisEntity, fieldValues, identity, associationInfo, lobSystemInstance);
		}
		if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
		}
		if (identity != null)
		{
			RuntimeHelper.Instance.FixIdentity(fieldValues, identity);
		}
		if (associationInfo != null)
		{
			RuntimeHelper.Instance.FixIdentities(fieldValues, associationInfo);
		}
		IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> cacheAssociations = ModelHelper.GetCacheAssociations(associationInfo);
		IList<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>> list = new List<Pair<AssociationInfo, IList<Pair<IEntity, Identity>>>>();
		for (int num = cacheAssociations.Count - 1; num >= 0; num--)
		{
			if (!ModelHelper.DoesStoreFK(cacheAssociations[num].First.Association, fieldValues.ViewDefinition))
			{
				list.Add(cacheAssociations[num]);
				cacheAssociations.RemoveAt(num);
			}
		}
		HashCode combinedHashCode = ModelHelper.GetCombinedHashCode(fieldValues.CalculateHashCode(), cacheAssociations);
		Identity identity2 = OfflineController.Create(identity, fieldValues.ViewDefinition, lobSystemInstance.Name, ModelHelper.GetCacheFields(fieldValues, OfflineController.GetFieldNames(fieldValues.ViewDefinition)), cacheAssociations, combinedHashCode);
		try
		{
			foreach (Pair<AssociationInfo, IList<Pair<IEntity, Identity>>> item in list)
			{
				offlineController.Associate(item.Second, identity2, item.First, lobSystemInstance.Name);
			}
		}
		catch (Exception inner)
		{
			throw new PartialCreateException("One of the association operations with the newly created instance has failed. See Inner exception for details.", inner, identity2);
		}
		string relatedSpecificFinderName = fieldValues.ViewDefinition.RelatedSpecificFinderName;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
		{
			thisEntity.Namespace.Length,
			thisEntity.Namespace
		}));
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
		{
			thisEntity.Name.Length,
			thisEntity.Name
		}));
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2] { relatedSpecificFinderName.Length, relatedSpecificFinderName }));
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
		{
			lobSystemInstance.Name.Length,
			lobSystemInstance.Name
		}));
		stringBuilder.Append(identity2.Serialize());
		return EntityInstanceReference.Deserialize(stringBuilder.ToString(), thisEntity.Catalog);
	}

	private EntityInstanceReference CreateWithFields(IEntity thisEntity, IFieldValueDictionary fieldValues, Identity identity, AssociationEntityInstancesDictionary associationInfo, ILobSystemInstance lobSystemInstance)
	{
		MethodInstanceMatchFlags flags = MethodInstanceMatchFlags.SmallerThan;
		IMethodInstance methodInstance = MatchMethodInstance(fieldValues.ViewDefinition, thisEntity, MethodInstanceType.Creator, ref flags);
		View view = new View(methodInstance);
		IFieldValueDictionary defaultValues = view.GetDefaultValues();
		IDictionary<string, object> dictionary = new Dictionary<string, object>();
		foreach (IField field in fieldValues.ViewDefinition.Fields)
		{
			if (view.FieldDictionary.TryGetValue(field.Name, out var value))
			{
				defaultValues[value] = fieldValues[field];
			}
			else
			{
				dictionary.Add(Microsoft.BusinessData.Infrastructure.Util.EscapeDotNotationPath(field.Name), fieldValues[field]);
			}
		}
		IExecutionContextInternal current2 = ExecutionContext.Current;
		if (current2 != null && flags != MethodInstanceMatchFlags.EqualTo)
		{
			MethodInstanceMatchFlags flags2 = MethodInstanceMatchFlags.EqualTo;
			current2.FollowingMethodInstance = MatchMethodInstance(fieldValues.ViewDefinition, thisEntity, MethodInstanceType.Updater, ref flags2);
		}
		Identity identity2 = Create(thisEntity, defaultValues, identity, associationInfo, lobSystemInstance);
		if (current2 != null)
		{
			current2.FollowingMethodInstance = null;
		}
		EntityInstanceReference result;
		if (flags != MethodInstanceMatchFlags.EqualTo)
		{
			Exception ex = null;
			result = null;
			try
			{
				OperationMode operationMode = new OperationMode(CacheUsage.Online);
				operationMode.DoNotDetectConflicts = true;
				string relatedSpecificFinderName = fieldValues.ViewDefinition.RelatedSpecificFinderName;
				IEntityInstance entityInstance = FindSpecific(thisEntity, identity2, relatedSpecificFinderName, lobSystemInstance, operationMode);
				bool flag = false;
				foreach (string key in dictionary.Keys)
				{
					if (!FieldValueHelpers.GetTypeDescriptorByDotNotation(entityInstance.ViewDefinition, key).ContainsReadOnly)
					{
						entityInstance[key] = dictionary[key];
						flag = true;
					}
				}
				if (flag)
				{
					entityInstance.Update();
				}
				result = new EntityInstanceReference(entityInstance);
			}
			catch (BdcException ex2)
			{
				ex = ex2;
			}
			catch (InvalidOperationException ex3)
			{
				ex = ex3;
			}
			if (ex != null)
			{
				throw new PartialCreateException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CreateWithFieldsUpdateFail"), new object[3] { thisEntity.Name, thisEntity.Namespace, ex.Message }), ex, identity2);
			}
		}
		else
		{
			string relatedSpecificFinderName2 = fieldValues.ViewDefinition.RelatedSpecificFinderName;
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
			{
				thisEntity.Namespace.Length,
				thisEntity.Namespace
			}));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
			{
				thisEntity.Name.Length,
				thisEntity.Name
			}));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2] { relatedSpecificFinderName2.Length, relatedSpecificFinderName2 }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2]
			{
				lobSystemInstance.Name.Length,
				lobSystemInstance.Name
			}));
			stringBuilder.Append(identity2.Serialize());
			result = EntityInstanceReference.Deserialize(stringBuilder.ToString(), thisEntity.Catalog);
		}
		return result;
	}

	public virtual Identity Create(IEntity thisEntity, IFieldValueDictionary fieldValues, Identity identity, AssociationEntityInstancesDictionary associationInfo, ILobSystemInstance lobSystemInstance)
	{
		if (thisEntity == null)
		{
			throw new ArgumentNullException("thisEntity");
		}
		if (fieldValues == null)
		{
			throw new ArgumentNullException("fieldValues");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		if (identity != null && identity.IsTemporary)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineMode"));
		}
		if (associationInfo != null)
		{
			foreach (IAssociation key in associationInfo.Keys)
			{
				foreach (IEntityInstance item in associationInfo[key])
				{
					if (item.GetIdentity().IsTemporary)
					{
						throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineModeForAssociations"));
					}
				}
			}
		}
		IMethodInstance methodInstance = ((View)fieldValues.ViewDefinition).MethodInstance;
		IMethodInternal methodInternal = methodInstance.GetMethod() as IMethodInternal;
		if (methodInstance.HasReturnTypeDescriptor)
		{
			ITypeDescriptor returnTypeDescriptor = methodInstance.GetReturnTypeDescriptor();
			if (returnTypeDescriptor.IsCollection)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_CreatorHasCollectionReturn"), new object[3] { methodInstance.Name, thisEntity.Name, thisEntity.Namespace }), methodInstance, "ReturnTypeDescriptor", ExceptionHelper.Instance);
			}
		}
		else if (identity == null)
		{
			identity = RuntimeHelper.Instance.TryExtractIdentity(fieldValues);
			if (identity == null)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_CreatorDoesNotHaveReturnAndNoIdentityPassedIn"), new object[3] { methodInstance.Name, thisEntity.Name, thisEntity.Namespace }));
			}
		}
		IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
		object[] args = methodInternal.CreateDefaultParameterInstancesInternal(methodInstance, nonReturnParameters);
		FillInFields(ref args, nonReturnParameters, fieldValues);
		IList<KeyValuePair<IAssociation, Microsoft.BusinessData.Runtime.EntityInstanceCollection>> list = null;
		if (nonReturnParameters.Count > 0)
		{
			IdentifierProvider identifierProvider = new IdentifierProvider(args, nonReturnParameters);
			if (associationInfo != null)
			{
				IDictionary<IAssociation, IDictionary<IEntity, CompositeIdentifier>> foreignCompositeIdentifiers = identifierProvider.GetForeignCompositeIdentifiers(associationInfo);
				foreach (KeyValuePair<IAssociation, Microsoft.BusinessData.Runtime.EntityInstanceCollection> item2 in associationInfo)
				{
					foreach (IEntityInstance item3 in item2.Value)
					{
						if (ModelHelper.DoesStoreFK(item2.Key, fieldValues.ViewDefinition))
						{
							foreignCompositeIdentifiers[item2.Key][item3.Entity].SetIdentity(item3.GetIdentity());
							continue;
						}
						if (list == null)
						{
							list = new List<KeyValuePair<IAssociation, Microsoft.BusinessData.Runtime.EntityInstanceCollection>>(foreignCompositeIdentifiers.Count);
						}
						list.Add(item2);
					}
				}
			}
			if (identity != null)
			{
				identifierProvider.GetPrimaryIdentifier().SetIdentity(identity);
			}
		}
		object obj = null;
		obj = ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstance, methodInternal, nonReturnParameters, ref args, methodInstance.GetFilters());
		Identity identity2 = null;
		if (obj != null)
		{
			args[methodInstance.GetReturnTypeDescriptor().GetParameter().OrdinalNumber] = obj;
			IdentifierProvider identifierProvider2 = new IdentifierProvider(args, methodInstance.GetReturnTypeDescriptor().GetParameter(), thisEntity);
			identity2 = identifierProvider2.GetPrimaryIdentifierForMethodInstanceReturnTypeDescriptor(methodInstance).GetIdentity();
		}
		else
		{
			if (methodInstance.HasReturnTypeDescriptor)
			{
				throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_CreatorReturnedNull"), new object[3] { methodInstance.Name, thisEntity.Name, thisEntity.Namespace }));
			}
			identity2 = identity;
		}
		if (list != null)
		{
			try
			{
				foreach (KeyValuePair<IAssociation, Microsoft.BusinessData.Runtime.EntityInstanceCollection> item4 in list)
				{
					IList<Pair<IEntity, Identity>> entityIdentityPair = ModelHelper.GetEntityIdentityPair(item4.Value);
					Associate(thisEntity, entityIdentityPair, identity2, item4.Key, lobSystemInstance);
				}
			}
			catch (Exception inner)
			{
				throw new PartialCreateException("One of the association operations with the newly created instance has failed. See Inner exception for details.", inner, identity2);
			}
		}
		return identity2;
	}

	private static void FillInFields(ref object[] args, IParameterCollection parameters, IFieldValueDictionary fieldValues)
	{
		IDictionary<string, Pair<ITypeDescriptor, ITypeDescriptor>> dictionary = new Dictionary<string, Pair<ITypeDescriptor, ITypeDescriptor>>();
		foreach (IField field in fieldValues.ViewDefinition.Fields)
		{
			if (dictionary.ContainsKey(field.Name))
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs24"), field.Name, ((View)fieldValues.ViewDefinition).MethodInstance.Name, ((View)fieldValues.ViewDefinition).MethodInstance.GetMethod().GetDataClass().Name, ((View)fieldValues.ViewDefinition).MethodInstance.GetMethod().GetDataClass().Namespace), field.TypeDescriptor, "Name", ExceptionHelper.Instance);
			}
			dictionary[field.Name] = default(Pair<ITypeDescriptor, ITypeDescriptor>);
		}
		foreach (IParameter parameter in parameters)
		{
			ITypeDescriptorCollection typeDescriptorsRecursive = ((ITypeDescriptorInternal)parameter.GetRootTypeDescriptor()).GetTypeDescriptorsRecursive((ITypeDescriptor candidate) => (candidate.Flags & TypeDescriptorFlags.CreatorField) == TypeDescriptorFlags.CreatorField);
			foreach (ITypeDescriptor item in typeDescriptorsRecursive)
			{
				if (dictionary.ContainsKey(item.Name))
				{
					Pair<ITypeDescriptor, ITypeDescriptor> pair = dictionary[item.Name];
					if (pair.First == null && pair.Second == null)
					{
						dictionary[item.Name] = new Pair<ITypeDescriptor, ITypeDescriptor>(parameter.GetRootTypeDescriptor(), item);
						continue;
					}
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs25"), item.Name, item.GetParameter().GetMethod().Name, item.GetParameter().GetMethod().GetDataClass()
						.Namespace, item.GetParameter().GetMethod().GetDataClass()
							.Name, "CreatorField"), item, "CreatorField", ExceptionHelper.Instance);
						}
						throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_CreatorUpdaterMismatch"), item.Name, item.GetParameter().GetMethod().Name, item.GetParameter().GetMethod().GetDataClass()
							.Namespace, item.GetParameter().GetMethod().GetDataClass()
								.Name, "CreatorField"), item, "CreatorField", ExceptionHelper.Instance);
							}
						}
						foreach (IField field2 in fieldValues.ViewDefinition.Fields)
						{
							if (dictionary.ContainsKey(field2.Name))
							{
								Pair<ITypeDescriptor, ITypeDescriptor> pair2 = dictionary[field2.Name];
								if (pair2.First == null || pair2.Second == null)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs26"), field2.Name, parameters[0].GetMethod().Name, parameters[0].GetMethod().GetDataClass().Name, parameters[0].GetMethod().GetDataClass().Namespace, "Creator"));
								}
								ITypeDescriptor first = pair2.First;
								ITypeDescriptor second = pair2.Second;
								ITypeReflector typeReflector = second.GetParameter().TypeReflector;
								if (Microsoft.SharePoint.BusinessData.Infrastructure.Util.AreTypesIncompatible(second, fieldValues[field2], typeReflector))
								{
									throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs27"), (fieldValues[field2] != null) ? fieldValues[field2] : "null", (fieldValues[field2] != null) ? fieldValues[field2].GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeReflector.GetDotNetType(second).FullName, second.Name, second.GetParameter().Name, second.GetParameter().GetMethod().Name, second.GetParameter().GetMethod().GetDataClass()
										.Name, second.GetParameter().GetMethod().GetDataClass()
											.Namespace));
										}
										SetValue(typeReflector, second, first, ref args[first.GetParameter().OrdinalNumber], fieldValues[field2]);
									}
								}
							}

							internal static IMethodInstance MatchMethodInstance(IView matchFrom, IEntity entity, MethodInstanceType matchTo, ref MethodInstanceMatchFlags flags)
							{
								bool flag;
								if ((flags & MethodInstanceMatchFlags.DoNotThrow) != MethodInstanceMatchFlags.DoNotThrow)
								{
									flag = false;
								}
								else
								{
									flag = true;
									flags &= ~MethodInstanceMatchFlags.DoNotThrow;
								}
								INamedMethodInstanceDictionary methodInstances = entity.GetMethodInstances(matchTo);
								IFieldCollection fields = matchFrom.Fields;
								IMethodInstance result = null;
								MethodInstanceMatchFlags methodInstanceMatchFlags = flags;
								long num = long.MinValue;
								foreach (IMethodInstance value in methodInstances.Values)
								{
									View view = new View(value);
									IDictionary<string, IField> fieldDictionary = view.FieldDictionary;
									long num2 = 0L;
									long num3 = 0L;
									long num4 = 0L;
									foreach (IField item in fields)
									{
										if (item.TypeDescriptor.ContainsReadOnly)
										{
											switch (matchTo)
											{
											case MethodInstanceType.Creator:
												if (fieldDictionary.ContainsKey(item.Name))
												{
													num2++;
												}
												continue;
											case MethodInstanceType.Updater:
												continue;
											}
										}
										if (fieldDictionary.ContainsKey(item.Name))
										{
											num2++;
										}
										else
										{
											num4++;
										}
									}
									num3 = fieldDictionary.Count - num2;
									if (num4 == 0 && num3 == 0)
									{
										flags = MethodInstanceMatchFlags.EqualTo;
										return value;
									}
									long num5 = long.MinValue;
									switch (flags)
									{
									case MethodInstanceMatchFlags.SmallerThan:
										if (num3 == 0)
										{
											num5 = num2 * int.MaxValue - num4;
										}
										break;
									case MethodInstanceMatchFlags.LargerThan:
										if (num4 == 0)
										{
											num5 = num2 * int.MaxValue - num3;
										}
										break;
									case MethodInstanceMatchFlags.Closest:
										num5 = num2 * int.MaxValue - num3 - num4;
										break;
									}
									if (num5 > num)
									{
										result = value;
										num = num5;
										methodInstanceMatchFlags = ((num4 != 0) ? ((num3 == 0) ? MethodInstanceMatchFlags.SmallerThan : MethodInstanceMatchFlags.Closest) : MethodInstanceMatchFlags.LargerThan);
									}
								}
								if (num > long.MinValue)
								{
									flags = methodInstanceMatchFlags;
									return result;
								}
								string text = null;
								if (!flag)
								{
									return null;
								}
								switch (flags)
								{
								case MethodInstanceMatchFlags.Closest:
									text = Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeNotFoundByNameAndCondition_ConditionClosest");
									break;
								case MethodInstanceMatchFlags.EqualTo:
									text = Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeNotFoundByNameAndCondition_ConditionEqual");
									break;
								case MethodInstanceMatchFlags.LargerThan:
									text = Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeNotFoundByNameAndCondition_ConditionLargerThan");
									break;
								case MethodInstanceMatchFlags.SmallerThan:
									text = Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeNotFoundByNameAndCondition_ConditionSmallerThan");
									break;
								}
								throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeNotFoundByNameAndCondition"), matchTo, text, matchFrom.Name, entity.Name, entity.Namespace));
							}

							private Identity FindAndGetForeignKeyForDestination(IEntityInstance sourceEntityInstance, IAssociation association, bool throwIfNull)
							{
								if (!ModelHelper.DoesContainFKOnReturn(sourceEntityInstance.ViewDefinition, association, association.GetDestination()))
								{
									string text = ModelHelper.FindSpecificFinderContainingFK(sourceEntityInstance.Entity, association, association.GetDestination());
									if (text != null)
									{
										sourceEntityInstance = sourceEntityInstance.SwitchView(text);
									}
								}
								Identity identity = RuntimeHelper.Instance.ExtractIdentity(sourceEntityInstance, association, association.GetDestination());
								if (identity == null && throwIfNull)
								{
									throw new ObjectNotFoundException(Resources.ResourceManager.GetString("ApplicationRegistry_Assocition_NoValueForForeignKey"));
								}
								return identity;
							}

							internal Pair<IMethodInstance, IMethodInstance> FindUpdaterMethodInstances(IEntityInstance thisEntityInstance, IEntity thisEntity)
							{
								return FindUpdaterMethodInstances(thisEntityInstance.ViewDefinition, thisEntity);
							}

							internal Pair<IMethodInstance, IMethodInstance> FindUpdaterMethodInstances(IView thisIView, IEntity thisEntity)
							{
								INamedMethodInstanceDictionary methodInstances = thisEntity.GetMethodInstances(MethodInstanceType.Updater);
								SortedDictionary<int, string> sortedDictionary = new SortedDictionary<int, string>();
								View view = (View)thisIView;
								foreach (IMethodInstance value in methodInstances.Values)
								{
									IView updaterView = thisEntity.GetUpdaterView(value.Name);
									FieldCollection fieldCollection = (FieldCollection)updaterView.Fields;
									FieldCollection fieldCollection2 = (FieldCollection)view.Fields;
									FieldCollection fieldCollection3 = null;
									if (view.MethodInstance.MethodInstanceType != MethodInstanceType.SpecificFinder)
									{
										try
										{
											fieldCollection3 = fieldCollection2.SubsetComplement(fieldCollection, (ITypeDescriptor td) => true);
										}
										catch (InvalidOperationException ex)
										{
											throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs24"), ex.Message, value.Name, value.GetMethod().GetDataClass().Name, value.GetMethod().GetDataClass().Namespace));
										}
									}
									else
									{
										try
										{
											fieldCollection3 = fieldCollection.SubsetComplement(fieldCollection2, (ITypeDescriptor td) => true);
										}
										catch (InvalidOperationException ex2)
										{
											throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs24"), ex2.Message, value.Name, value.GetMethod().GetDataClass().Name, value.GetMethod().GetDataClass().Namespace));
										}
									}
									if (fieldCollection3 != null)
									{
										if (sortedDictionary.ContainsKey(fieldCollection3.Count))
										{
											ULS.SendTraceTag(2471681u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "SpecificFinder is related to more than one Updater.");
											throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_MoreUpdatedMethodInstances"));
										}
										sortedDictionary[fieldCollection3.Count] = value.Name;
									}
								}
								using (SortedDictionary<int, string>.Enumerator enumerator2 = sortedDictionary.GetEnumerator())
								{
									if (enumerator2.MoveNext())
									{
										KeyValuePair<int, string> current2 = enumerator2.Current;
										IView updaterView2 = thisEntity.GetUpdaterView(current2.Value);
										IMethodInstance methodInstance = null;
										if (view.MethodInstance.MethodInstanceType == MethodInstanceType.SpecificFinder)
										{
											methodInstance = view.MethodInstance;
										}
										else
										{
											string relatedSpecificFinderName = updaterView2.RelatedSpecificFinderName;
											if (string.IsNullOrEmpty(relatedSpecificFinderName))
											{
												throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_View_NoWiderSpecificFinder"), new object[3]
												{
													((View)updaterView2).MethodInstance.Name,
													thisEntity.Name,
													thisEntity.Namespace
												}));
											}
											methodInstance = thisEntity.GetMethodInstances()[relatedSpecificFinderName];
										}
										return new Pair<IMethodInstance, IMethodInstance>(methodInstances[current2.Value], methodInstance);
									}
								}
								throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_NoBroaderUpdater"), new object[3]
								{
									view.MethodInstance.Name,
									thisEntity.Name,
									thisEntity.Namespace
								}));
							}

							public IEntityInstanceEnumerator FindAssociated(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, ILobSystemInstance lobSystemInstance)
							{
								INamedAssociationDictionary destinationAssociations = thisEntity.GetDestinationAssociations();
								if (destinationAssociations.Count != 1)
								{
									throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs11"));
								}
								IEnumerator<IAssociation> enumerator = destinationAssociations.Values.GetEnumerator();
								enumerator.MoveNext();
								IAssociation current = enumerator.Current;
								return thisEntity.FindAssociated(sourceEntityInstances, current, current.GetMethod().GetFilters(current), lobSystemInstance);
							}

							public IEntityInstanceEnumerator FindAssociated(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IFilterCollection filters, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
							{
								INamedAssociationDictionary destinationAssociations = thisEntity.GetDestinationAssociations();
								if (destinationAssociations.Count != 1)
								{
									throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs11"));
								}
								IEnumerator<IAssociation> enumerator = destinationAssociations.Values.GetEnumerator();
								enumerator.MoveNext();
								IAssociation current = enumerator.Current;
								return thisEntity.FindAssociated(sourceEntityInstances, current, filters, lobSystemInstance, operationMode);
							}

							public IEntityInstanceEnumerator FindAssociated(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, ILobSystemInstance lobSystemInstance, OperationMode operationMode)
							{
								return thisEntity.FindAssociated(sourceEntityInstances, association, association.GetMethod().GetFilters(association), lobSystemInstance, operationMode);
							}

							public IEntityInstanceEnumerator FindAssociated(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
							{
								if (association.GetDestination().Id != thisEntity.Id)
								{
									throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_AssociationNavigatorCanOnlyBeExecutedFromTheDestination"));
								}
								if (filterCollection == null)
								{
									throw new ArgumentNullException("filterCollection");
								}
								CommonInputValidationForAssociations(association, sourceEntityInstances);
								foreach (IEntityInstance sourceEntityInstance2 in sourceEntityInstances)
								{
									if (sourceEntityInstance2.GetIdentity().IsTemporary)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineModeForAssociations"));
									}
								}
								return EntityInstanceEnumeratorFactory.CreateEntityInstanceEnumerator(thisEntity, association, filterCollection, lobSystemInstance, delegate(IEntity e, IMethodInstance mi, IFilterCollection fc, ILobSystemInstance lsi)
								{
									IAssociation association2 = mi as IAssociation;
									IMethodInternal methodInternal = mi.GetMethod() as IMethodInternal;
									IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
									object[] overrideArgs = methodInternal.CreateDefaultParameterInstancesInternal(mi, nonReturnParameters);
									IdentifierProvider identifierProvider = new IdentifierProvider(overrideArgs, nonReturnParameters);
									IAssociationInternal associationInternal = association as IAssociationInternal;
									if (associationInternal.AssociationType == AssociationTypeEnum.ToOneByDestination)
									{
										CompositeIdentifier primaryIdentifier = identifierProvider.GetPrimaryIdentifier(association.GetDestination());
										IEntityInstance sourceEntityInstance = sourceEntityInstances[0];
										Identity identity = FindAndGetForeignKeyForDestination(sourceEntityInstance, association, throwIfNull: true);
										primaryIdentifier.SetIdentity(identity);
									}
									else
									{
										IDictionary<IEntity, CompositeIdentifier> foreignCompositeIdentifiers = identifierProvider.GetForeignCompositeIdentifiers(sourceEntityInstances, association2);
										foreach (IEntityInstance sourceEntityInstance3 in sourceEntityInstances)
										{
											CompositeIdentifier compositeIdentifier = foreignCompositeIdentifiers[sourceEntityInstance3.Entity];
											compositeIdentifier.SetIdentity(sourceEntityInstance3.GetIdentity());
										}
									}
									DataClassRuntime.ApplyFilters(overrideArgs, fc, methodInternal, nonReturnParameters);
									object obj = ExecuteInternal(e, lsi, lsi.GetLobSystem(), mi, methodInternal, nonReturnParameters, ref overrideArgs, fc);
									if (!(obj is IEntityInstanceEnumerator result))
									{
										throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), association.Name, association.GetMethod().GetDataClass().Name, association.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, association.MethodInstanceType.ToString()));
									}
									return result;
								});
							}

							public void AssociateOrDisassociate(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IEntityInstance destinationEntityInstance, IAssociation association, ILobSystemInstance lobSystemInstance)
							{
								if (thisEntity == null)
								{
									throw new ArgumentNullException("thisEntity");
								}
								CommonInputValidationForAssociations(association, sourceEntityInstances);
								if (association.MethodInstanceType != MethodInstanceType.Associator && association.MethodInstanceType != MethodInstanceType.Disassociator)
								{
									throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Association_BadStereotype"), new object[1] { association.Name }), "association");
								}
								if (destinationEntityInstance == null)
								{
									throw new ArgumentNullException("destinationEntityInstance");
								}
								if (association.GetDestination().Id != destinationEntityInstance.Entity.Id)
								{
									throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Association_BadDestination"), new object[3]
									{
										destinationEntityInstance.Entity.Name,
										destinationEntityInstance.Entity.Namespace,
										association.Name
									}), "destinationEntityInstance");
								}
								OperationMode instanceOperationMode = destinationEntityInstance.InstanceOperationMode;
								if (instanceOperationMode.CacheUsage == CacheUsage.Online)
								{
									IList<Pair<IEntity, Identity>> list = new List<Pair<IEntity, Identity>>();
									foreach (IEntityInstance sourceEntityInstance in sourceEntityInstances)
									{
										Identity identity = sourceEntityInstance.GetIdentity();
										if (identity.IsTemporary)
										{
											throw new InvalidOperationException("Cannot associate in online mode with temporary ids");
										}
										list.Add(new Pair<IEntity, Identity>(sourceEntityInstance.Entity, identity));
									}
									Identity identity2 = destinationEntityInstance.GetIdentity();
									if (identity2.IsTemporary)
									{
										throw new InvalidOperationException("Cannot associate in online mode with temporary ids");
									}
									AssociateOrDisassociateInternal(thisEntity, list, identity2, association, lobSystemInstance);
								}
								else
								{
									IList<Pair<IEntity, Identity>> entityIdentityPair = ModelHelper.GetEntityIdentityPair(sourceEntityInstances);
									if (association.MethodInstanceType == MethodInstanceType.Associator)
									{
										OfflineController.Associate(entityIdentityPair, destinationEntityInstance.GetIdentity(), new AssociationInfo(association), lobSystemInstance.Name);
									}
									else if (association.MethodInstanceType == MethodInstanceType.Disassociator)
									{
										OfflineController.Disassociate(entityIdentityPair, destinationEntityInstance.GetIdentity(), new AssociationInfo(association), lobSystemInstance.Name);
									}
								}
							}

							internal void AssociateOrDisassociateInternal(IEntity thisEntity, IList<Pair<IEntity, Identity>> sourceEntityInstances, Identity destinationEntityIdentity, IAssociation association, ILobSystemInstance lobSystemInstance)
							{
								IMethod method = association.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								object[] overrideArgs = methodInternal.CreateDefaultParameterInstances(association);
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								IdentifierProvider identifierProvider = new IdentifierProvider(overrideArgs, nonReturnParameters);
								IDictionary<IEntity, CompositeIdentifier> foreignCompositeIdentifiers = identifierProvider.GetForeignCompositeIdentifiers(sourceEntityInstances, association);
								foreach (Pair<IEntity, Identity> sourceEntityInstance in sourceEntityInstances)
								{
									CompositeIdentifier compositeIdentifier = foreignCompositeIdentifiers[sourceEntityInstance.First];
									compositeIdentifier.SetIdentity(sourceEntityInstance.Second);
								}
								CompositeIdentifier compositeIdentifier2 = ((method.GetDataClass().Id != association.GetDestination().Id) ? identifierProvider.GetForeignIdentifier(association.GetDestination(), association) : identifierProvider.GetPrimaryIdentifier());
								compositeIdentifier2.SetIdentity(destinationEntityIdentity);
								ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), association, method, nonReturnParameters, ref overrideArgs, association.GetFilters());
							}

							internal void Associate(IEntity thisEntity, IList<Pair<IEntity, Identity>> sourceEntityInstances, Identity destinationEntityIdentity, IAssociation association, ILobSystemInstance lobSystemInstance)
							{
								IAssociation relatedAssociation = ModelHelper.GetRelatedAssociation(association, MethodInstanceType.Associator);
								if (relatedAssociation == null)
								{
									throw new InvalidOperationException("There as no Associators for this relationship.");
								}
								AssociateOrDisassociateInternal(thisEntity, sourceEntityInstances, destinationEntityIdentity, relatedAssociation, lobSystemInstance);
							}

							internal void Disassociate(IEntity thisEntity, IList<Pair<IEntity, Identity>> sourceEntityInstances, Identity destinationEntityIdentity, IAssociation association, ILobSystemInstance lobSystemInstance)
							{
								IAssociation relatedAssociation = ModelHelper.GetRelatedAssociation(association, MethodInstanceType.Disassociator);
								if (relatedAssociation == null)
								{
									throw new InvalidOperationException("There as no Disassociators for this relationship.");
								}
								AssociateOrDisassociateInternal(thisEntity, sourceEntityInstances, destinationEntityIdentity, relatedAssociation, lobSystemInstance);
							}

							internal void CommonInputValidationForAssociations(IAssociation association, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances)
							{
								if (sourceEntityInstances == null)
								{
									throw new ArgumentNullException("sourceEntityInstances");
								}
								if (association == null)
								{
									throw new ArgumentNullException("association");
								}
								int num = 0;
								INamespacedEntityDictionaryDictionary sources = association.GetSources();
								num = sources.EntityCount;
								if (sourceEntityInstances.Count != num)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs12"), new object[3] { association.Name, num, sourceEntityInstances.Count }));
								}
								foreach (IEntityInstance sourceEntityInstance in sourceEntityInstances)
								{
									if (!sources.ContainsKey(sourceEntityInstance.Entity.Namespace) || !sources[sourceEntityInstance.Entity.Namespace].ContainsKey(sourceEntityInstance.Entity.Name))
									{
										throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs23"), new object[3]
										{
											sourceEntityInstance.Entity.Name,
											sourceEntityInstance.Entity.Namespace,
											association.Name
										}), "sourceEntityInstances");
									}
								}
							}

							public IEntityInstanceEnumerator FindSpecificMultiple(IEntity thisEntity, IList<Identity> identities, ILobSystemInstance lobSystemInstance)
							{
								OperationMode defaultOperationMode = thisEntity.GetDefaultOperationMode();
								return FindSpecificMultiple(thisEntity, identities, lobSystemInstance, defaultOperationMode);
							}

							public IEntityInstanceEnumerator FindSpecificMultiple(IEntity thisEntity, IList<Identity> identities, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								IMethodInstance defaultBulkSpecificFinderMethodInstance = EntityCommon.Instance.GetDefaultBulkSpecificFinderMethodInstance(thisEntity);
								return FindSpecificMultiple(thisEntity, identities, defaultBulkSpecificFinderMethodInstance.Name, lobSystemInstance, mode);
							}

							public IEntityInstanceEnumerator FindSpecificMultiple(IEntity thisEntity, IList<Identity> identities, string bulkSpecificFinderName, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								if (identities == null)
								{
									throw new ArgumentNullException("identities");
								}
								foreach (Identity identity in identities)
								{
									if (identity == null)
									{
										throw new ArgumentNullException("identities");
									}
								}
								if (bulkSpecificFinderName == null)
								{
									throw new ArgumentNullException("bulkSpecificFinderName");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (mode == null)
								{
									mode = thisEntity.GetDefaultOperationMode();
								}
								if (mode.CacheUsage == CacheUsage.Online || OfflineController == null)
								{
									return FindSpecificMultiple(thisEntity, identities, bulkSpecificFinderName, lobSystemInstance);
								}
								if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
								}
								ValidateBuilkIdInputs(thisEntity, identities, thisEntity.GetMethodInstance(bulkSpecificFinderName, MethodInstanceType.BulkSpecificFinder));
								IEntityInstanceEnumerator entityInstanceEnumerator = OfflineController.ReadMultiple(EntityCommon.Instance.GetBulkSpecificFinderView(thisEntity, bulkSpecificFinderName), identities, lobSystemInstance, mode.AllowPartialData);
								if (entityInstanceEnumerator is IOfflineEntityInstanceEnumeratorInternal offlineEntityInstanceEnumeratorInternal)
								{
									offlineEntityInstanceEnumeratorInternal.SharedEntityState = new SharedEntityState(thisEntity, thisEntity.GetMethodInstance(bulkSpecificFinderName, MethodInstanceType.BulkSpecificFinder), lobSystemInstance);
								}
								return new VerifyingEntityInstanceEnumerator(entityInstanceEnumerator, new List<Identity>(identities));
							}

							public IEntityInstanceEnumerator FindSpecificMultiple(IEntity thisEntity, IList<Identity> identities, string bulkSpecificFinderName, ILobSystemInstance lobSystemInstance)
							{
								IMethodInstance methodInstance = thisEntity.GetMethodInstance(bulkSpecificFinderName, MethodInstanceType.BulkSpecificFinder);
								IMethod method = methodInstance.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								object[] overrideArgs = SetupBulkIdInputs(thisEntity, identities, methodInstance);
								ITypeDescriptor returnTypeDescriptor = methodInstance.GetReturnTypeDescriptor();
								if (!returnTypeDescriptor.IsCollection)
								{
									throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BulkSpecificFinderReturnTDNonCollection"), new object[2] { returnTypeDescriptor.Name, returnTypeDescriptor.Id }), returnTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
								}
								IEntityInstanceEnumerator entityInstanceEnumerator = ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstance, method, nonReturnParameters, ref overrideArgs, methodInstance.GetFilters()) as IEntityInstanceEnumerator;
								if (entityInstanceEnumerator == null)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), methodInstance, methodInstance.GetMethod().GetDataClass().Name, methodInstance.GetMethod().GetDataClass().Namespace, (entityInstanceEnumerator != null) ? entityInstanceEnumerator.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, methodInstance.MethodInstanceType.ToString()));
								}
								return new VerifyingEntityInstanceEnumerator(entityInstanceEnumerator, identities);
							}

							public IEntityInstanceEnumerator BulkEnumerateIds(IEntity thisEntity, IList<Identity> identities, ILobSystemInstance lobSystemInstance)
							{
								INamedMethodInstanceDictionary methodInstances = thisEntity.GetMethodInstances(MethodInstanceType.BulkIdEnumerator);
								if (methodInstances.Count == 0)
								{
									throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
									{
										MethodInstanceType.BulkIdEnumerator.ToString(),
										thisEntity.Name,
										thisEntity.Namespace
									}), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
									{
										"MethodInstanceType",
										MethodInstanceType.BulkIdEnumerator.ToString()
									}), ExceptionHelper.Instance);
								}
								IMethodInstance value = methodInstances[0].Value;
								IMethod method = value.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								object[] overrideArgs = SetupBulkIdInputs(thisEntity, identities, value);
								ITypeDescriptor returnTypeDescriptor = value.GetReturnTypeDescriptor();
								if (!returnTypeDescriptor.IsCollection)
								{
									throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BulkSpecificFinderReturnTDNonCollection"), new object[2] { returnTypeDescriptor.Name, returnTypeDescriptor.Id }), returnTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
								}
								IEntityInstanceEnumerator entityInstanceEnumerator = ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), value, method, nonReturnParameters, ref overrideArgs, value.GetFilters()) as IEntityInstanceEnumerator;
								if (entityInstanceEnumerator == null)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), value, value.GetMethod().GetDataClass().Name, value.GetMethod().GetDataClass().Namespace, (entityInstanceEnumerator != null) ? entityInstanceEnumerator.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, value.MethodInstanceType.ToString()));
								}
								return new VerifyingEntityInstanceEnumerator(entityInstanceEnumerator, identities);
							}

							protected virtual void ValidateBuilkIdInputs(IEntity entityOfIdentities, IList<Identity> identities, IMethodInstance methodInstance)
							{
								if (identities.Count > 1)
								{
									INamedPropertyDictionary properties = methodInstance.GetProperties();
									if (!properties.TryGetValue("Bulk Input Limit", out var value))
									{
										throw new MissingMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoLimit"));
									}
									if (!(value is int))
									{
										throw new InvalidMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoLimit"));
									}
									if ((int)value < identities.Count)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_InputExceedsTheLimit"));
									}
								}
								else if (identities.Count == 0)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoInput"));
								}
								IDictionary<Identity, bool> dictionary = new Dictionary<Identity, bool>();
								for (int i = 0; i < identities.Count; i++)
								{
									if (identities[i] == null)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NullInput"));
									}
									if (dictionary.ContainsKey(identities[i]))
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_DuplicateInput"));
									}
									dictionary.Add(identities[i], value: true);
								}
								dictionary = null;
							}

							protected virtual object[] SetupBulkIdInputs(IEntity entityOfIdentities, IList<Identity> identities, IMethodInstance methodInstance)
							{
								ValidateBuilkIdInputs(entityOfIdentities, identities, methodInstance);
								object[] array = new object[identities.Count];
								for (int i = 0; i < identities.Count; i++)
								{
									if (identities[i].IsTemporary)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineMode"));
									}
									array[i] = identities[i].GetIdentifierValues();
								}
								IMethod method = methodInstance.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								IIdentifierCollection identifiers = entityOfIdentities.GetIdentifiers();
								CheckAccessMethodInputParameter[] array2 = new CheckAccessMethodInputParameter[method.GetParameters().Count];
								bool flag = false;
								foreach (IParameter item in nonReturnParameters)
								{
									array2[item.OrdinalNumber] = new CheckAccessMethodInputParameter(item, methodInstance, identifiers);
									array2[item.OrdinalNumber].Initialize();
									if (array2[item.OrdinalNumber].ExpectsIdentifierValues)
									{
										flag = true;
									}
								}
								if (!flag)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BulkSpecificFinderNoIdParams"), new object[2] { entityOfIdentities.Name, entityOfIdentities.Id }), typeof(IMethodInstance), ExceptionHelper.Instance);
								}
								object[] array3 = new object[method.GetParameters().Count];
								int num = 0;
								CheckAccessMethodInputParameter[] array4 = array2;
								foreach (CheckAccessMethodInputParameter checkAccessMethodInputParameter in array4)
								{
									if (checkAccessMethodInputParameter != null)
									{
										if (checkAccessMethodInputParameter.ExpectsIdentifierValues)
										{
											num += checkAccessMethodInputParameter.SetIdentifierValues(array);
										}
										array3[checkAccessMethodInputParameter.UnderlyingParameter.OrdinalNumber] = checkAccessMethodInputParameter.ParameterInstance;
									}
								}
								if (num % entityOfIdentities.GetIdentifierCount() != 0 || num == 0)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BadInputIdCount"), new object[1] { methodInstance.Name }), typeof(IIdentifier), ExceptionHelper.Instance);
								}
								return array3;
							}

							protected virtual object[] SetupBulkIdInputs(IList<IEntity> entitiesOfIdentities, IList<IList<Identity>> identitiesSet, IAssociation association)
							{
								if (identitiesSet.Count > 1)
								{
									INamedPropertyDictionary properties = association.GetProperties();
									if (!properties.TryGetValue("Bulk Input Limit", out var value))
									{
										throw new MissingMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoLimit"));
									}
									if (!(value is int))
									{
										throw new InvalidMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoLimit"));
									}
									if ((int)value < identitiesSet.Count)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_InputExceedsTheLimit"));
									}
								}
								else if (identitiesSet.Count == 0)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoInput"));
								}
								object[] array = new object[identitiesSet.Count];
								IdentifierCollection identifierCollection = new IdentifierCollection();
								foreach (IEntity entitiesOfIdentity in entitiesOfIdentities)
								{
									foreach (IIdentifier identifier in entitiesOfIdentity.GetIdentifiers())
									{
										identifierCollection.Add(identifier);
									}
								}
								for (int i = 0; i < identitiesSet.Count; i++)
								{
									IList<Identity> list = identitiesSet[i];
									int num = 0;
									object[] array2 = new object[identifierCollection.Count];
									for (int j = 0; j < list.Count; j++)
									{
										if (list[j].IsTemporary)
										{
											throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineMode"));
										}
										object[] identifierValues = list[j].GetIdentifierValues();
										object[] array3 = identifierValues;
										foreach (object obj in array3)
										{
											array2[num++] = obj;
										}
									}
									array[i] = array2;
								}
								IMethod method = association.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								CheckAccessMethodInputParameter[] array4 = new CheckAccessMethodInputParameter[method.GetParameters().Count];
								bool flag = false;
								foreach (IParameter item in nonReturnParameters)
								{
									array4[item.OrdinalNumber] = new CheckAccessMethodInputParameter(item, association, identifierCollection);
									array4[item.OrdinalNumber].Initialize();
									if (array4[item.OrdinalNumber].ExpectsIdentifierValues)
									{
										flag = true;
									}
								}
								if (!flag)
								{
									ULS.SendTraceTag(2471682u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Identifier not found in input parameters.");
									throw new MetadataException(Resources.ResourceManager.GetString("ApplicationRegistry_IdentifierNotFound"));
								}
								object[] array5 = new object[method.GetParameters().Count];
								int num2 = 0;
								CheckAccessMethodInputParameter[] array6 = array4;
								foreach (CheckAccessMethodInputParameter checkAccessMethodInputParameter in array6)
								{
									if (checkAccessMethodInputParameter != null)
									{
										if (checkAccessMethodInputParameter.ExpectsIdentifierValues)
										{
											num2 += checkAccessMethodInputParameter.SetIdentifierValues(array);
										}
										array5[checkAccessMethodInputParameter.UnderlyingParameter.OrdinalNumber] = checkAccessMethodInputParameter.ParameterInstance;
									}
								}
								if (num2 % identifierCollection.Count != 0 || num2 == 0)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BadInputIdCount"), new object[1] { association.Name }), typeof(IIdentifier), ExceptionHelper.Instance);
								}
								return array5;
							}

							public IAssociatedIdSetEnumerator BulkEnumerateAssociatedIds(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceInstances, IAssociation methodInstance, ILobSystemInstance lobSystemInstance)
							{
								return BulkEnumerateAssociatedIds(thisEntity, sourceInstances, methodInstance, methodInstance.GetFilters(), lobSystemInstance);
							}

							public IAssociatedIdSetEnumerator BulkEnumerateAssociatedIds(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceInstances, IAssociation association, IFilterCollection filters, ILobSystemInstance lobSystemInstance)
							{
								if (sourceInstances == null)
								{
									throw new ArgumentNullException("sourceInstances");
								}
								if (association == null)
								{
									throw new ArgumentNullException("association");
								}
								if (filters == null)
								{
									throw new ArgumentNullException("filters");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (association.MethodInstanceType != MethodInstanceType.BulkAssociatedIdEnumerator)
								{
									throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_IncorrectAssociationStereotype"), new object[3]
									{
										"BulkEnumerateAssociatedIds",
										MethodInstanceType.BulkAssociatedIdEnumerator,
										association.MethodInstanceType
									}));
								}
								IDictionary<Identity, bool> dictionary = new Dictionary<Identity, bool>();
								object[] array = new object[sourceInstances.Count];
								IEntity entity = null;
								for (int i = 0; i < sourceInstances.Count; i++)
								{
									IEntityInstance entityInstance = sourceInstances[i];
									Identity identity = entityInstance.GetIdentity();
									if (identity.IsTemporary)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Entity_TemporaryIdentityCannotBeUsedInOnlineModeForAssociations"));
									}
									if (dictionary.ContainsKey(identity))
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_DuplicateInput"));
									}
									dictionary.Add(identity, value: true);
									array[i] = identity.GetIdentifierValues();
									if (entity == null)
									{
										entity = entityInstance.Entity;
									}
									else if (entityInstance.Entity != entity)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_MultipleSources"));
									}
								}
								bool flag = false;
								foreach (IEntity source in association.GetSources())
								{
									if (source == entity)
									{
										flag = true;
										break;
									}
								}
								if (!flag)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_MultipleSources"));
								}
								IMethod method = association.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								IIdentifierCollection identifiers = entity.GetIdentifiers();
								CheckAccessMethodInputParameter[] array2 = new CheckAccessMethodInputParameter[method.GetParameters().Count];
								bool flag2 = false;
								foreach (IParameter item in nonReturnParameters)
								{
									array2[item.OrdinalNumber] = new CheckAccessMethodInputParameter(item, association, identifiers);
									array2[item.OrdinalNumber].Initialize();
									if (array2[item.OrdinalNumber].ExpectsIdentifierValues)
									{
										flag2 = true;
									}
								}
								if (!flag2)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BulkSpecificFinderNoIdParams"), new object[2] { thisEntity.Name, thisEntity.Id }), typeof(IMethodInstance), ExceptionHelper.Instance);
								}
								object[] overrideArgs = new object[method.GetParameters().Count];
								int num = 0;
								CheckAccessMethodInputParameter[] array3 = array2;
								foreach (CheckAccessMethodInputParameter checkAccessMethodInputParameter in array3)
								{
									if (checkAccessMethodInputParameter != null)
									{
										if (checkAccessMethodInputParameter.ExpectsIdentifierValues)
										{
											num += checkAccessMethodInputParameter.SetIdentifierValues(array);
										}
										overrideArgs[checkAccessMethodInputParameter.UnderlyingParameter.OrdinalNumber] = checkAccessMethodInputParameter.ParameterInstance;
									}
								}
								if (num % entity.GetIdentifierCount() != 0 || num == 0)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BadInputIdCount"), new object[1] { association.Name }), typeof(IIdentifier), ExceptionHelper.Instance);
								}
								DataClassRuntime.ApplyFilters(overrideArgs, filters, method, nonReturnParameters);
								IAssociatedIdSetEnumerator associatedIdSetEnumerator = ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), association, method, nonReturnParameters, ref overrideArgs, filters) as IAssociatedIdSetEnumerator;
								if (associatedIdSetEnumerator == null)
								{
									throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), association, association.GetMethod().GetDataClass().Name, association.GetMethod().GetDataClass().Namespace, (associatedIdSetEnumerator != null) ? associatedIdSetEnumerator.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, association.MethodInstanceType.ToString()));
								}
								return associatedIdSetEnumerator;
							}

							public IEntityInstanceEnumerator FindAssociatedMultiple(IEntity thisEntity, IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstanceSets, IAssociation association, ILobSystemInstance lobSystemInstance)
							{
								if (association == null)
								{
									throw new ArgumentNullException("association");
								}
								IFilterCollection filters = association.GetFilters();
								return FindAssociatedMultiple(thisEntity, sourceEntityInstanceSets, association, filters, lobSystemInstance, thisEntity.GetDefaultOperationMode());
							}

							public IEntityInstanceEnumerator FindAssociatedMultiple(IEntity thisEntity, IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstanceSets, IAssociation association, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								IFilterCollection filters = association.GetFilters();
								return FindAssociatedMultiple(thisEntity, sourceEntityInstanceSets, association, filters, lobSystemInstance, mode);
							}

							public IEntityInstanceEnumerator FindAssociatedMultiple(IEntity thisEntity, IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstanceSets, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								if (sourceEntityInstanceSets == null)
								{
									throw new ArgumentNullException("sourceEntityInstanceSets");
								}
								if (association == null)
								{
									throw new ArgumentNullException("association");
								}
								if (filterCollection == null)
								{
									throw new ArgumentNullException("filterCollection");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (association.MethodInstanceType != MethodInstanceType.BulkAssociationNavigator)
								{
									throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_IncorrectAssociationStereotype"), new object[3]
									{
										"FindAssociatedMultiple",
										MethodInstanceType.BulkAssociationNavigator,
										association.MethodInstanceType
									}));
								}
								if (mode == null)
								{
									throw new ArgumentNullException("mode");
								}
								if (association.MethodInstanceType != MethodInstanceType.BulkAssociationNavigator)
								{
									throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_IncorrectAssociationStereotype"), new object[3]
									{
										"FindAssociatedMultiple",
										MethodInstanceType.BulkAssociationNavigator,
										association.MethodInstanceType
									}));
								}
								if (mode.CacheUsage == CacheUsage.Online || OfflineController == null)
								{
									return FindAssociatedMultiple(thisEntity, sourceEntityInstanceSets, association, filterCollection, lobSystemInstance);
								}
								if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
								}
								IView associationView = association.GetDestination().GetAssociationView(association);
								IList<IDictionary<Pair<AssociationInfo, IEntity>, Identity>> list = new List<IDictionary<Pair<AssociationInfo, IEntity>, Identity>>();
								foreach (Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstanceSet in sourceEntityInstanceSets)
								{
									CommonInputValidationForAssociations(association, sourceEntityInstanceSet);
									IDictionary<Pair<AssociationInfo, IEntity>, Identity> dictionary = new Dictionary<Pair<AssociationInfo, IEntity>, Identity>();
									foreach (IEntityInstance item2 in sourceEntityInstanceSet)
									{
										dictionary.Add(new Pair<AssociationInfo, IEntity>(new AssociationInfo(association), item2.Entity), item2.GetIdentity());
									}
									foreach (IDictionary<Pair<AssociationInfo, IEntity>, Identity> item3 in list)
									{
										bool flag = true;
										foreach (Pair<AssociationInfo, IEntity> key in item3.Keys)
										{
											if (item3[key] != dictionary[key])
											{
												flag = false;
												break;
											}
										}
										if (flag)
										{
											throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_DuplicateInput"));
										}
									}
									list.Add(dictionary);
								}
								bool reverse = false;
								if (association.AssociationGroup != null)
								{
									reverse = association.AssociationGroup.IsReverse(association);
								}
								IAssociationInternal associationInternal = association as IAssociationInternal;
								IEntityInstanceEnumerator entityInstanceEnumerator;
								if (associationInternal.AssociationType != AssociationTypeEnum.ToMany && ModelHelper.DoesStoreFK(association, sourceEntityInstanceSets[0][0].ViewDefinition))
								{
									IList<Identity> list2 = new List<Identity>(sourceEntityInstanceSets.Count);
									foreach (Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstanceSet2 in sourceEntityInstanceSets)
									{
										if (sourceEntityInstanceSet2 == null)
										{
											throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NullInput"));
										}
										if (sourceEntityInstanceSet2.Count != 1)
										{
											throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs12"), new object[3]
											{
												association.Name,
												association.GetSources().EntityCount,
												sourceEntityInstanceSet2.Count
											}));
										}
										Identity item = FindAndGetForeignKeyForDestination(sourceEntityInstanceSet2[0], association, throwIfNull: true);
										list2.Add(item);
									}
									entityInstanceEnumerator = OfflineController.ReadMultiple(associationView, list2, lobSystemInstance, mode.AllowPartialData);
								}
								else
								{
									IView viewToCheck = associationView;
									string relatedSpecificFinderName = associationView.RelatedSpecificFinderName;
									if (relatedSpecificFinderName != null)
									{
										viewToCheck = association.GetDestination().GetSpecificFinderView(relatedSpecificFinderName);
									}
									entityInstanceEnumerator = ((!ModelHelper.DoesStoreFK(association, viewToCheck)) ? OfflineController.QueryAssociatedNonForeignKeyMultiple(associationView, list, ModelHelper.GetCacheFilters(associationView, filterCollection), lobSystemInstance, reverse, mode.AllowPartialData) : OfflineController.QueryAssociatedMultiple(associationView, list, ModelHelper.GetCacheFilters(associationView, filterCollection), lobSystemInstance, mode.AllowPartialData));
								}
								if (entityInstanceEnumerator is IOfflineEntityInstanceEnumeratorInternal offlineEntityInstanceEnumeratorInternal)
								{
									offlineEntityInstanceEnumeratorInternal.SharedEntityState = new SharedEntityState(thisEntity, association, lobSystemInstance);
								}
								return entityInstanceEnumerator;
							}

							protected IEntityInstanceEnumerator FindAssociatedMultiple(IEntity thisEntity, IList<Microsoft.BusinessData.Runtime.EntityInstanceCollection> sourceEntityInstanceSets, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
							{
								if (sourceEntityInstanceSets == null)
								{
									throw new ArgumentNullException("sourceEntityInstanceSets");
								}
								if (association == null)
								{
									throw new ArgumentNullException("association");
								}
								if (filterCollection == null)
								{
									throw new ArgumentNullException("filterCollection");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								IList<IEntity> list = new List<IEntity>();
								foreach (IEntity source in association.GetSources())
								{
									list.Add(source);
								}
								IList<IList<Identity>> list2 = new List<IList<Identity>>();
								if (sourceEntityInstanceSets.Count == 0)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoInput"));
								}
								if (sourceEntityInstanceSets.Count > 0)
								{
									INamedPropertyDictionary properties = association.GetProperties();
									if (!properties.TryGetValue("Bulk Input Limit", out var value))
									{
										throw new MissingMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoLimit"));
									}
									if (!(value is int))
									{
										throw new InvalidMetadataPropertyException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NoLimit"));
									}
									if ((int)value < sourceEntityInstanceSets.Count)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_InputExceedsTheLimit"));
									}
								}
								foreach (Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstanceSet in sourceEntityInstanceSets)
								{
									if (sourceEntityInstanceSet == null)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_NullInput"));
									}
									if (sourceEntityInstanceSet.Count != list.Count)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_BulkNavigatorIncorrectSources"));
									}
									Identity[] array = new Identity[list.Count];
									for (int i = 0; i < list.Count; i++)
									{
										foreach (IEntityInstance item in sourceEntityInstanceSet)
										{
											if (item.Entity.Id == list[i].Id)
											{
												array[i] = item.GetIdentity();
												break;
											}
										}
										if (array[i] == null)
										{
											throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_BulkNavigatorIncorrectSources"));
										}
									}
									foreach (IList<Identity> item2 in list2)
									{
										bool flag = true;
										for (int j = 0; j < item2.Count; j++)
										{
											if (array[j] != item2[j])
											{
												flag = false;
												break;
											}
										}
										if (flag)
										{
											throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_DuplicateInput"));
										}
									}
									list2.Add(array);
								}
								return FindAssociatedMultiple(thisEntity, list, list2, association, filterCollection, lobSystemInstance);
							}

							protected IEntityInstanceEnumerator FindAssociatedMultiple(IEntity thisEntity, IList<IEntity> entities, IList<IList<Identity>> identitiesSet, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance)
							{
								if (association.GetDestination().Id != thisEntity.Id)
								{
									throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_AssociationNavigatorCanOnlyBeExecutedFromTheDestination"));
								}
								if (filterCollection == null)
								{
									throw new ArgumentNullException("filterCollection");
								}
								if (identitiesSet == null)
								{
									throw new ArgumentNullException("identitiesSet");
								}
								if (entities == null)
								{
									throw new ArgumentNullException("entities");
								}
								return EntityInstanceEnumeratorFactory.CreateEntityInstanceEnumerator(thisEntity, association, filterCollection, lobSystemInstance, delegate(IEntity e, IMethodInstance mi, IFilterCollection fc, ILobSystemInstance lsi)
								{
									IMethodInternal methodInternal = mi.GetMethod() as IMethodInternal;
									IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
									object[] overrideArgs = SetupBulkIdInputs(entities, identitiesSet, association);
									methodInternal.CreateDefaultParameterInstancesInternal(mi, nonReturnParameters);
									DataClassRuntime.ApplyFilters(overrideArgs, fc, methodInternal, nonReturnParameters);
									object obj = ExecuteInternal(e, lsi, lsi.GetLobSystem(), mi, methodInternal, nonReturnParameters, ref overrideArgs, fc);
									IEntityInstanceEnumerator result = obj as IEntityInstanceEnumerator;
									if (obj == null)
									{
										throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), association, association.GetMethod().GetDataClass().Name, association.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), typeof(IEntityInstanceEnumerator).FullName, association.MethodInstanceType.ToString()));
									}
									return result;
								});
							}

							public Subscription Subscribe(IEntity thisEntity, EntityEventType eventType, NotificationCallback callback, ILobSystemInstance lobSystemInstance)
							{
								IMethodInstance defaultSubscriberMethodInstance = EntityCommon.Instance.GetDefaultSubscriberMethodInstance(thisEntity);
								return Subscribe(thisEntity, eventType, callback, defaultSubscriberMethodInstance.Name, lobSystemInstance);
							}

							public Subscription Subscribe(IEntity thisEntity, EntityEventType eventType, NotificationCallback callback, string subscriberName, ILobSystemInstance lobSystemInstance)
							{
								Dictionary<string, TypeDescriptorValueRepository> additionalTdSubstitutionValues = null;
								return Subscribe(thisEntity, eventType, callback, additionalTdSubstitutionValues, subscriberName, lobSystemInstance);
							}

							public Subscription Subscribe(IEntity thisEntity, EntityEventType eventType, NotificationCallback callback, string onBehalfOfUser, string subscriberName, ILobSystemInstance lobSystemInstance)
							{
								Dictionary<string, TypeDescriptorValueRepository> dictionary = new Dictionary<string, TypeDescriptorValueRepository>(2);
								dictionary["IsOnBehalfOfField"] = new BoolPropertyTypeDescriptorValueRepository(onBehalfOfUser);
								return Subscribe(thisEntity, eventType, callback, dictionary, subscriberName, lobSystemInstance);
							}

							private Subscription Subscribe(IEntity thisEntity, EntityEventType eventType, NotificationCallback callback, Dictionary<string, TypeDescriptorValueRepository> additionalTdSubstitutionValues, string subscriberName, ILobSystemInstance lobSystemInstance)
							{
								if (thisEntity == null)
								{
									throw new ArgumentNullException("thisEntity");
								}
								if (callback == null)
								{
									throw new ArgumentNullException("callback");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (!Enum.IsDefined(typeof(EntityEventType), eventType) || eventType == EntityEventType.None)
								{
									throw new ArgumentOutOfRangeException("eventType");
								}
								return BusinessNotificationCallbackHelper.Subscribe(callback, thisEntity, lobSystemInstance, eventType, delegate(string deliveryAddress)
								{
									IMethodInstance methodInstance = thisEntity.GetMethodInstance(subscriberName, MethodInstanceType.EventSubscriber);
									IMethodInternal methodInternal = methodInstance.GetMethod() as IMethodInternal;
									IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
									object[] args = methodInternal.CreateDefaultParameterInstancesInternal(methodInstance, nonReturnParameters);
									Dictionary<string, TypeDescriptorValueRepository> dictionary = new Dictionary<string, TypeDescriptorValueRepository>
									{
										["IsDeliveryAddress"] = new BoolPropertyTypeDescriptorValueRepository(deliveryAddress),
										["IsEventType"] = new BoolPropertyTypeDescriptorValueRepository((int)eventType)
									};
									if (additionalTdSubstitutionValues != null)
									{
										foreach (string key in additionalTdSubstitutionValues.Keys)
										{
											dictionary[key] = additionalTdSubstitutionValues[key];
										}
									}
									FillInFields(nonReturnParameters, dictionary, ref args);
									object obj = null;
									obj = ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstance, methodInternal, nonReturnParameters, ref args, methodInstance.GetFilters());
									SubscriptionIdTypeDescriptorValueRepository valueProvider = new SubscriptionIdTypeDescriptorValueRepository(new Dictionary<string, object>(5));
									return ReadValue(methodInstance.GetReturnTypeDescriptor(), "SubscriptionIdName", valueProvider, obj) as Dictionary<string, object>;
								});
							}

							public void Unsubscribe(IEntity thisEntity, Subscription subscription, ILobSystemInstance lobSystemInstance)
							{
								IMethodInstance defaultUnsubscriberMethodInstance = EntityCommon.Instance.GetDefaultUnsubscriberMethodInstance(thisEntity);
								Unsubscribe(thisEntity, subscription, defaultUnsubscriberMethodInstance.Name, lobSystemInstance);
							}

							public void Unsubscribe(IEntity thisEntity, Subscription subscription, string unsubscriberName, ILobSystemInstance lobSystemInstance)
							{
								Dictionary<string, TypeDescriptorValueRepository> additionalTdSubstitutionValues = null;
								Unsubscribe(thisEntity, subscription, additionalTdSubstitutionValues, unsubscriberName, lobSystemInstance);
							}

							public void Unsubscribe(IEntity thisEntity, Subscription subscription, string onBehalfOfUser, string unsubscriberName, ILobSystemInstance lobSystemInstance)
							{
								Dictionary<string, TypeDescriptorValueRepository> dictionary = new Dictionary<string, TypeDescriptorValueRepository>(2);
								dictionary["IsOnBehalfOfField"] = new BoolPropertyTypeDescriptorValueRepository(onBehalfOfUser);
								Unsubscribe(thisEntity, subscription, dictionary, unsubscriberName, lobSystemInstance);
							}

							private void Unsubscribe(IEntity thisEntity, Subscription subscription, Dictionary<string, TypeDescriptorValueRepository> additionalTdSubstitutionValues, string unsubscriberName, ILobSystemInstance lobSystemInstance)
							{
								if (thisEntity == null)
								{
									throw new ArgumentNullException("thisEntity");
								}
								if (subscription == null)
								{
									throw new ArgumentNullException("subscription");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								BusinessNotificationCallbackHelper.Unsubscribe(subscription, delegate
								{
									IMethodInstance methodInstance = thisEntity.GetMethodInstance(unsubscriberName, MethodInstanceType.EventUnsubscriber);
									IMethodInternal methodInternal = methodInstance.GetMethod() as IMethodInternal;
									IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
									object[] args = methodInternal.CreateDefaultParameterInstancesInternal(methodInstance, nonReturnParameters);
									Dictionary<string, TypeDescriptorValueRepository> dictionary = new Dictionary<string, TypeDescriptorValueRepository>(2) { ["SubscriptionIdName"] = new SubscriptionIdTypeDescriptorValueRepository(subscription.ID) };
									if (additionalTdSubstitutionValues != null)
									{
										foreach (string key in additionalTdSubstitutionValues.Keys)
										{
											dictionary[key] = additionalTdSubstitutionValues[key];
										}
									}
									FillInFields(nonReturnParameters, dictionary, ref args);
									ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), methodInstance, methodInternal, nonReturnParameters, ref args, methodInstance.GetFilters());
								});
							}

							private void FillInFields(IParameterCollection inputParams, Dictionary<string, TypeDescriptorValueRepository> values, ref object[] args)
							{
								foreach (IParameter inputParam in inputParams)
								{
									Dictionary<string, IList<TypeDescriptorPropertyValuePair>> matchingTypeDescriptors = GetMatchingTypeDescriptors(inputParam, values.Keys);
									foreach (KeyValuePair<string, IList<TypeDescriptorPropertyValuePair>> item in matchingTypeDescriptors)
									{
										foreach (TypeDescriptorPropertyValuePair item2 in item.Value)
										{
											object valueForTypeDescriptor = values[item.Key].GetValueForTypeDescriptor(item2);
											ITypeReflector typeReflector = inputParam.TypeReflector;
											ITypeDescriptor typeDescriptor = item2.TypeDescriptor;
											SetValue(typeReflector, typeDescriptor, inputParam.GetRootTypeDescriptor(), ref args[inputParam.OrdinalNumber], valueForTypeDescriptor);
										}
									}
								}
							}

							private Dictionary<string, IList<TypeDescriptorPropertyValuePair>> GetMatchingTypeDescriptors(IParameter parameter, ICollection<string> flags)
							{
								Dictionary<string, IList<TypeDescriptorPropertyValuePair>> matchingTypeDescriptors = new Dictionary<string, IList<TypeDescriptorPropertyValuePair>>();
								((ITypeDescriptorInternal)parameter.GetRootTypeDescriptor()).GetTypeDescriptorsRecursive(delegate(ITypeDescriptor candidate)
								{
									INamedPropertyDictionary properties = candidate.GetProperties();
									foreach (string flag in flags)
									{
										if (properties.TryGetValue(flag, out var value))
										{
											IList<TypeDescriptorPropertyValuePair> list = null;
											list = ((!matchingTypeDescriptors.ContainsKey(flag)) ? new List<TypeDescriptorPropertyValuePair>(4) : matchingTypeDescriptors[flag]);
											TypeDescriptorPropertyValuePair item = new TypeDescriptorPropertyValuePair
											{
												TypeDescriptor = candidate,
												PropertyValue = value
											};
											list.Add(item);
											matchingTypeDescriptors[flag] = list;
											return true;
										}
									}
									return false;
								});
								return matchingTypeDescriptors;
							}

							private static void SetValue(ITypeReflector typeReflector, ITypeDescriptor td, ITypeDescriptor rootTd, ref object holder, object value)
							{
								if (td.Id == rootTd.Id)
								{
									holder = RuleInterpretingTypeReflector.SetParameterRootValue(td, value);
								}
								else
								{
									typeReflector.Set(td, rootTd, ref holder, value);
								}
							}

							private static object GetValue(ITypeReflector typeReflector, ITypeDescriptor td, ITypeDescriptor rootTd, object value)
							{
								object obj = null;
								if (td.Id == rootTd.Id)
								{
									return RuleInterpretingTypeReflector.GetParameterRootValue(td, value);
								}
								return typeReflector.Get(td, rootTd, value);
							}

							private object ReadValue(ITypeDescriptor typeDescriptor, string flag, TypeDescriptorValueRepository valueProvider, object lobObject)
							{
								if (typeDescriptor == null)
								{
									throw new ArgumentNullException("typeDescriptor");
								}
								if (lobObject == null)
								{
									throw new ArgumentNullException("lobObject");
								}
								if (string.IsNullOrEmpty(flag))
								{
									throw new ArgumentNullException("flag");
								}
								IParameter parameter = typeDescriptor.GetParameter();
								Dictionary<string, IList<TypeDescriptorPropertyValuePair>> matchingTypeDescriptors = GetMatchingTypeDescriptors(parameter, new string[1] { flag });
								if (matchingTypeDescriptors.Count <= 0)
								{
									return string.Empty;
								}
								IList<TypeDescriptorPropertyValuePair> list = matchingTypeDescriptors[flag];
								foreach (TypeDescriptorPropertyValuePair item in list)
								{
									ITypeReflector typeReflector = parameter.TypeReflector;
									object value = GetValue(typeReflector, item.TypeDescriptor, parameter.GetRootTypeDescriptor(), lobObject);
									valueProvider.CollectValueFromTypeDescriptor(item, value);
								}
								return valueProvider.Value;
							}

							internal object ExecuteInternal(IDataClass thisDataClass, ILobSystemInstance lobSystemInstance, ILobSystem lobSystem, IMethodInstance methodInstanceToExecute, IMethod methodToExecute, IParameterCollection nonReturnParameters, ref object[] overrideArgs, IFilterCollection filters)
							{
								IEntity entity = thisDataClass as IEntity;
								base.ExecuteInternal(entity, lobSystemInstance, lobSystem, methodInstanceToExecute, methodToExecute, nonReturnParameters, ref overrideArgs);
								DataClassRuntime.SetOutputFilters(filters, overrideArgs);
								BcsUsage usageEvent = new BcsUsage("BCSRequest", lobSystem.SystemType.ToString(), methodInstanceToExecute.MethodInstanceType.ToString(), lobSystem.Id.ToString(), entity.Id.ToString(), 0, "", "");
								SPSimpleUsageEventLog.WriteLog(usageEvent);
								if (!methodInstanceToExecute.HasReturnTypeDescriptor)
								{
									return null;
								}
								ITypeDescriptor returnTypeDescriptor = methodInstanceToExecute.GetReturnTypeDescriptor();
								IParameter parameter = returnTypeDescriptor.GetParameter();
								IAssociation association = methodInstanceToExecute as IAssociation;
								IEntity entity2 = null;
								if (association == null)
								{
									entity2 = (IEntity)methodToExecute.GetDataClass();
								}
								else
								{
									entity2 = association.GetDestination();
									if (methodInstanceToExecute.MethodInstanceType == MethodInstanceType.AssociationNavigator && !association.GetReturnTypeDescriptor().IsCollection)
									{
										return WrapAsForeignKeyAssociation(association, entity, parameter, returnTypeDescriptor, overrideArgs[parameter.OrdinalNumber], entity2, lobSystemInstance);
									}
								}
								ISystemUtility systemUtility = DataClassRuntime.Instance.GetSystemUtility(entity2.GetLobSystem());
								object obj = overrideArgs[parameter.OrdinalNumber];
								if (methodInstanceToExecute.MethodInstanceType == MethodInstanceType.BulkAssociatedIdEnumerator)
								{
									return WrapAsAssociatedIdEnumerator(methodInstanceToExecute, entity, parameter, returnTypeDescriptor, overrideArgs[parameter.OrdinalNumber], systemUtility);
								}
								if (methodInstanceToExecute.MethodInstanceType == MethodInstanceType.EventUnsubscriber)
								{
									return null;
								}
								if (methodInstanceToExecute.MethodInstanceType != MethodInstanceType.Scalar && methodInstanceToExecute.MethodInstanceType != MethodInstanceType.Creator && methodInstanceToExecute.MethodInstanceType != MethodInstanceType.BinarySecurityDescriptorAccessor && methodInstanceToExecute.MethodInstanceType != MethodInstanceType.EventSubscriber)
								{
									return WrapAsEntities(methodInstanceToExecute, entity, parameter, returnTypeDescriptor, overrideArgs[parameter.OrdinalNumber], entity2, systemUtility, lobSystemInstance);
								}
								return ExtractTargetAndTouchOuterStreams(entity, parameter, parameter.GetRootTypeDescriptor(), overrideArgs[parameter.OrdinalNumber], returnTypeDescriptor, parameter.GetRootTypeDescriptor(), 0u);
							}

							protected object WrapAsAssociatedIdEnumerator(IMethodInstance methodInstance, IEntity thisEntity, IParameter parameter, ITypeDescriptor entityInstanceRootTypeDescriptor, object correspondingAdapterObject, ISystemUtility dataSystemUtility)
							{
								if (parameter == null)
								{
									throw new ArgumentNullException("parameter");
								}
								if (dataSystemUtility == null)
								{
									throw new ArgumentNullException("dataSystemUtility");
								}
								if (entityInstanceRootTypeDescriptor == null)
								{
									throw new ArgumentNullException("entityInstanceRootTypeDescriptor");
								}
								IAssociation association = methodInstance as IAssociation;
								ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
								object obj = ExtractTargetAndTouchOuterStreams(thisEntity, parameter, rootTypeDescriptor, correspondingAdapterObject, entityInstanceRootTypeDescriptor, rootTypeDescriptor, 0u);
								if (entityInstanceRootTypeDescriptor.IsCollection && obj != null)
								{
									PermissionSet permissionSet = new PermissionSet(PermissionState.Unrestricted);
									permissionSet.Assert();
									try
									{
										try
										{
											obj = dataSystemUtility.CreateEntityInstanceDataEnumerator(obj, null);
										}
										finally
										{
											PermissionSet.RevertAssert();
										}
									}
									catch
									{
										throw;
									}
								}
								return new AssociatedIdSetEnumerator(association, obj, entityInstanceRootTypeDescriptor);
							}

							protected object WrapAsEntities(IMethodInstance methodInstance, IEntity thisEntity, IParameter parameter, ITypeDescriptor entityInstanceRootTypeDescriptor, object correspondingAdapterObject, IEntity targetEntity, ISystemUtility dataSystemUtility, ILobSystemInstance lobSystemInstance)
							{
								if (parameter == null)
								{
									throw new ArgumentNullException("parameter");
								}
								if (dataSystemUtility == null)
								{
									throw new ArgumentNullException("dataSystemUtility");
								}
								if (entityInstanceRootTypeDescriptor == null)
								{
									throw new ArgumentNullException("entityInstanceRootTypeDescriptor");
								}
								if (targetEntity == null)
								{
									throw new ArgumentNullException("targetEntity");
								}
								ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
								object obj = ExtractTargetAndTouchOuterStreams(thisEntity, parameter, rootTypeDescriptor, correspondingAdapterObject, entityInstanceRootTypeDescriptor, rootTypeDescriptor, 0u);
								if (entityInstanceRootTypeDescriptor.IsCollection)
								{
									ITypeDescriptorCollection childTypeDescriptors = entityInstanceRootTypeDescriptor.GetChildTypeDescriptors();
									if (childTypeDescriptors.Count != 1)
									{
										throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_IsCollectionHasMultipleChildren"), entityInstanceRootTypeDescriptor.Name, entityInstanceRootTypeDescriptor.Id, parameter.Name, parameter.Id), entityInstanceRootTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
									}
									SharedEntityState sharedEntityState = new SharedEntityState(targetEntity, methodInstance, lobSystemInstance);
									IEnumerator lobAdapterEnumerator = null;
									PermissionSet permissionSet = new PermissionSet(PermissionState.Unrestricted);
									permissionSet.Assert();
									try
									{
										try
										{
											lobAdapterEnumerator = ((obj == null) ? null : dataSystemUtility.CreateEntityInstanceDataEnumerator(obj, sharedEntityState));
										}
										finally
										{
											PermissionSet.RevertAssert();
										}
									}
									catch
									{
										throw;
									}
									return new EntityInstanceEnumeratorBase(lobAdapterEnumerator, sharedEntityState);
								}
								if (obj == null)
								{
									throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
								}
								IEntityInstance entityInstance = null;
								try
								{
									return new AbstractEntityInstance(methodInstance, obj, lobSystemInstance);
								}
								catch (TargetInvocationException ex)
								{
									if (PortalLog.ShouldLog(PortalLogLevel.Critical, ULSCat.msoulscat_SPS_BusinessData))
									{
										PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Error while invoking the Individual constructor for the EntityInstance: ");
										Exception ex2 = ex;
										int num = 1;
										while (ex2 != null)
										{
											PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "Inner exception " + num + ": ");
											PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, ex2.ToString());
											ex2 = ex2.InnerException;
											num++;
										}
									}
									throw ex.InnerException;
								}
							}

							protected virtual object WrapAsForeignKeyAssociation(IAssociation association, IEntity thisEntity, IParameter parameter, ITypeDescriptor entityInstanceRootTypeDescriptor, object correspondingAdapterObject, IEntity targetEntity, ILobSystemInstance lobSystemInstance)
							{
								ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
								object obj = ExtractTargetAndTouchOuterStreams(thisEntity, parameter, rootTypeDescriptor, correspondingAdapterObject, entityInstanceRootTypeDescriptor, rootTypeDescriptor, 0u);
								IEnumerator lobAdapterEnumerator = ((obj == null) ? null : new object[1] { obj }.GetEnumerator());
								return new EntityInstanceEnumeratorBase(lobAdapterEnumerator, new SharedEntityState(targetEntity, association, lobSystemInstance));
							}

							public byte[] GetSecurityDescriptor(IEntity @this, Identity entityInstanceIdentity, ILobSystemInstance lobSystemInstance)
							{
								if (entityInstanceIdentity == null)
								{
									throw new ArgumentNullException("entityInstanceIdentity");
								}
								if (entityInstanceIdentity.IsTemporary)
								{
									ULS.SendTraceTag(2471683u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Temporary identities are only valid in Online mode, and specifically on the machine they are created on. Please specify the operation mode explicitly as Cached or Offline.");
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_TemporaryIdentifierNotValid"));
								}
								IIdentifierCollection identifiers = @this.GetIdentifiers();
								object[] identifierValues = entityInstanceIdentity.GetIdentifierValues();
								if (identifierValues.Length != identifiers.Count)
								{
									ULS.SendTraceTag(2471684u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Please provide values for all the Identifiers defined for the Entity.");
									throw new ArgumentOutOfRangeException("subIdentifierValues", Resources.ResourceManager.GetString("ApplicationRegistry_MismatchIdentifierAndValueCount"));
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (lobSystemInstance.GetLobSystem().Id != @this.GetLobSystem().Id)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
								}
								if (identifierValues.Length == 0 && @this.GetIdentifierCount() == 0)
								{
									throw new InvalidMetadataObjectException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs6"), @this, "Identifiers", ExceptionHelper.Instance);
								}
								INamedMethodInstanceDictionary methodInstances = @this.GetMethodInstances(MethodInstanceType.BinarySecurityDescriptorAccessor);
								if (methodInstances.Count == 0)
								{
									throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
									{
										MethodInstanceType.BinarySecurityDescriptorAccessor.ToString(),
										@this.Name,
										@this.Namespace
									}), typeof(IMethodInstance), string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MetadataObjectSearchCriterion_Abstract"), new object[2]
									{
										"MethodInstanceType",
										MethodInstanceType.BinarySecurityDescriptorAccessor.ToString()
									}), ExceptionHelper.Instance);
								}
								IMethodInstance value = methodInstances[0].Value;
								IMethod method = value.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								object[] overrideArgs = methodInternal.CreateDefaultParameterInstancesInternal(value, nonReturnParameters);
								IdentifierProvider identifierProvider = new IdentifierProvider(overrideArgs, nonReturnParameters);
								CompositeIdentifier primaryIdentifier = identifierProvider.GetPrimaryIdentifier();
								primaryIdentifier.SetIdentity(entityInstanceIdentity);
								object obj = ExecuteInternal(@this, lobSystemInstance, lobSystemInstance.GetLobSystem(), value, method, nonReturnParameters, ref overrideArgs, value.GetFilters());
								if (obj is byte[] result)
								{
									return result;
								}
								throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs18"), value, value.GetMethod().GetDataClass().Name, value.GetMethod().GetDataClass().Namespace, (obj != null) ? obj.GetType().FullName : Resources.ResourceManager.GetString("ApplicationRegistry_MetadataException_Unknown"), "byte[]", value.MethodInstanceType.ToString()));
							}

							public long[] CheckAccess(IEntity thisEntity, Identity[] identityArray, ILobSystemInstance lobSystemInstance)
							{
								if (identityArray == null)
								{
									throw new ArgumentNullException("identityArray");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs5"), "lobSystemInstance");
								}
								object[] array = new object[identityArray.Length];
								for (int i = 0; i < identityArray.Length; i++)
								{
									array[i] = identityArray[i].GetIdentifierValues();
								}
								IMethodInstance defaultAccessCheckerMethodInstance = EntityCommon.Instance.GetDefaultAccessCheckerMethodInstance(thisEntity);
								IMethod method = defaultAccessCheckerMethodInstance.GetMethod();
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								IIdentifierCollection identifiers = thisEntity.GetIdentifiers();
								CheckAccessMethodInputParameter[] array2 = new CheckAccessMethodInputParameter[method.GetParameters().Count];
								CheckAccessMethodInputParameter checkAccessMethodInputParameter = null;
								foreach (IParameter item in nonReturnParameters)
								{
									array2[item.OrdinalNumber] = new CheckAccessMethodInputParameter(item, defaultAccessCheckerMethodInstance, identifiers);
									array2[item.OrdinalNumber].Initialize();
									if (array2[item.OrdinalNumber].ExpectsIdentifierValues)
									{
										checkAccessMethodInputParameter = array2[item.OrdinalNumber];
									}
								}
								if (checkAccessMethodInputParameter == null)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CheckAccessNoIdParams"), new object[2] { thisEntity.Name, thisEntity.Id }), typeof(IMethodInstance), ExceptionHelper.Instance);
								}
								ITypeDescriptor returnTypeDescriptor = defaultAccessCheckerMethodInstance.GetReturnTypeDescriptor();
								if (returnTypeDescriptor.IsCollection)
								{
									throw new InvalidMetadataObjectException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CheckAccessReturnTDNonCollection"), new object[2] { returnTypeDescriptor.Name, returnTypeDescriptor.Id }), returnTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
								}
								ITypeDescriptor typeDescriptor = (returnTypeDescriptor.IsRoot() ? null : returnTypeDescriptor.GetParentTypeDescriptor());
								IParameter parameter = returnTypeDescriptor.GetParameter();
								while (typeDescriptor != null && !typeDescriptor.IsCollection)
								{
									typeDescriptor = (typeDescriptor.IsRoot() ? null : typeDescriptor.GetParentTypeDescriptor());
								}
								ISystemUtility systemUtility = DataClassRuntime.Instance.GetSystemUtility(thisEntity.GetLobSystem());
								if (checkAccessMethodInputParameter.ExpectsMultipleIdentifierValues)
								{
									return ExecuteCheckAccessBatch(thisEntity, array, returnTypeDescriptor, typeDescriptor, parameter, array2, defaultAccessCheckerMethodInstance, method, nonReturnParameters, systemUtility, lobSystemInstance, identifiers.Count);
								}
								return ExecuteCheckAccessMultithreaded(thisEntity, array, returnTypeDescriptor, typeDescriptor, parameter, array2, defaultAccessCheckerMethodInstance, method, nonReturnParameters, systemUtility, lobSystemInstance, identifiers.Count);
							}

							protected object ExtractTargetAndTouchOuterStreams(IEntity thisEntity, IParameter parameter, ITypeDescriptor nodeParentTypeDescriptor, object nodeAdapterObject, ITypeDescriptor targetTypeDescriptor, ITypeDescriptor node, uint recursionLevel)
							{
								if (recursionLevel > 20)
								{
									throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Exception_Entity_cs22"), new object[2] { node.Id, 20u }), node, "ParentTypeDescriptorId", ExceptionHelper.Instance);
								}
								if (nodeAdapterObject == null)
								{
									return null;
								}
								ITypeReflector typeReflector = parameter.TypeReflector;
								if (typeReflector is RuleInterpretingTypeReflector ruleInterpretingTypeReflector)
								{
									nodeAdapterObject = ruleInterpretingTypeReflector.ConvertToFrontEnd(nodeParentTypeDescriptor, nodeAdapterObject);
								}
								nodeAdapterObject = parameter.TypeReflector.Get(node, nodeParentTypeDescriptor, nodeAdapterObject);
								if (node.Id == targetTypeDescriptor.Id)
								{
									return nodeAdapterObject;
								}
								object result = null;
								if (!node.IsLeaf())
								{
									foreach (ITypeDescriptor childTypeDescriptor in node.GetChildTypeDescriptors())
									{
										object obj = ExtractTargetAndTouchOuterStreams(thisEntity, parameter, node, nodeAdapterObject, targetTypeDescriptor, childTypeDescriptor, recursionLevel + 1);
										if (obj != null)
										{
											result = obj;
										}
									}
								}
								return result;
							}

							internal long[] ExecuteCheckAccessBatch(IEntity thisEntity, object[] subIdentifierArrayArray, ITypeDescriptor returnTypeDescriptor, ITypeDescriptor returnCollectionTypeDescriptor, IParameter returnParameter, CheckAccessMethodInputParameter[] inputParameterDefinitions, IMethodInstance checkAccessMethodInstance, IMethod checkAccessMethod, IParameterCollection nonReturnParameters, ISystemUtility dataSystemUtility, ILobSystemInstance lobSystemInstance, int entityIdentifierCount)
							{
								if (returnCollectionTypeDescriptor == null)
								{
									ULS.SendTraceTag(2471685u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "Must have a collection in the return parameter.");
									throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_NonCollectionReturnParamError"));
								}
								object[] overrideArgs = new object[checkAccessMethod.GetParameters().Count];
								int num = 0;
								foreach (CheckAccessMethodInputParameter checkAccessMethodInputParameter in inputParameterDefinitions)
								{
									if (checkAccessMethodInputParameter != null)
									{
										if (checkAccessMethodInputParameter.ExpectsIdentifierValues)
										{
											num += checkAccessMethodInputParameter.SetIdentifierValues(subIdentifierArrayArray);
										}
										overrideArgs[checkAccessMethodInputParameter.UnderlyingParameter.OrdinalNumber] = checkAccessMethodInputParameter.ParameterInstance;
									}
								}
								if (num % entityIdentifierCount != 0 || num == 0)
								{
									throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BadInputIdCount"), new object[1] { checkAccessMethodInstance.Name }), typeof(IIdentifier), ExceptionHelper.Instance);
								}
								base.ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), checkAccessMethodInstance, checkAccessMethod, nonReturnParameters, ref overrideArgs);
								if (overrideArgs[returnParameter.OrdinalNumber] == null)
								{
									throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
								}
								object obj = ExtractTargetAndTouchOuterStreams(thisEntity, returnParameter, returnParameter.GetRootTypeDescriptor(), overrideArgs[returnParameter.OrdinalNumber], returnCollectionTypeDescriptor, returnParameter.GetRootTypeDescriptor(), 0u);
								if (obj == null)
								{
									throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
								}
								ITypeDescriptorCollection childTypeDescriptors = returnCollectionTypeDescriptor.GetChildTypeDescriptors();
								if (childTypeDescriptors.Count != 1)
								{
									throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_IsCollectionHasMultipleChildren"), returnCollectionTypeDescriptor.Name, returnCollectionTypeDescriptor.Id, returnParameter.Name, returnParameter.Id), returnCollectionTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
								}
								ITypeDescriptor instanceRootTypeDescriptor = childTypeDescriptors[0];
								SharedEntityState sharedEntityState = new SharedEntityState(thisEntity, checkAccessMethodInstance, lobSystemInstance);
								IEnumerator enumerator = null;
								PermissionSet permissionSet = new PermissionSet(PermissionState.Unrestricted);
								permissionSet.Assert();
								try
								{
									try
									{
										enumerator = dataSystemUtility.CreateEntityInstanceDataEnumerator(obj, sharedEntityState);
									}
									finally
									{
										PermissionSet.RevertAssert();
									}
								}
								catch
								{
									throw;
								}
								if (enumerator == null)
								{
									throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
								}
								IEntityInstanceEnumerator entityInstanceEnumerator = new EntityInstanceEnumeratorBase(enumerator, sharedEntityState);
								try
								{
									int num2 = 0;
									long[] array = new long[subIdentifierArrayArray.Length];
									while (entityInstanceEnumerator.MoveNext())
									{
										object adapterObject = entityInstanceEnumerator.Current.AdapterObject;
										object value = returnParameter.TypeReflector.Get(returnTypeDescriptor, instanceRootTypeDescriptor, adapterObject);
										array[num2++] = Convert.ToInt64(value, CultureInfo.InvariantCulture);
									}
									if (num2 == subIdentifierArrayArray.Length)
									{
										return array;
									}
									throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CheckAccessInaccurateRightsCountReturned"), num2, subIdentifierArrayArray.Length, checkAccessMethod.GetDataClass().Name, checkAccessMethod.GetDataClass().Id));
								}
								finally
								{
									entityInstanceEnumerator.Close();
								}
							}

							internal long[] ExecuteCheckAccessMultithreaded(IEntity thisEntity, object[] subIdentifierArrayArray, ITypeDescriptor returnTypeDescriptor, ITypeDescriptor returnCollectionTypeDescriptor, IParameter returnParameter, CheckAccessMethodInputParameter[] inputParameterDefinitions, IMethodInstance checkAccessMethodInstance, IMethod checkAccessMethod, IParameterCollection nonReturnParameters, ISystemUtility dataSystemUtility, ILobSystemInstance lobSystemInstance, int entityIdentifierCount)
							{
								int num = 15;
								long[] array = new long[subIdentifierArrayArray.Length];
								for (int i = 0; i < subIdentifierArrayArray.Length; i += num)
								{
									IList<CheckAccessExecutionContext> list = new List<CheckAccessExecutionContext>(num);
									for (int j = i; j < i + num && j < subIdentifierArrayArray.Length; j++)
									{
										object[] array2 = new object[inputParameterDefinitions.Length];
										int num2 = 0;
										foreach (CheckAccessMethodInputParameter checkAccessMethodInputParameter in inputParameterDefinitions)
										{
											if (checkAccessMethodInputParameter != null)
											{
												if (checkAccessMethodInputParameter.ExpectsIdentifierValues)
												{
													num2 += checkAccessMethodInputParameter.SetIdentifierValues(new object[1] { subIdentifierArrayArray[j] });
												}
												array2[checkAccessMethodInputParameter.UnderlyingParameter.OrdinalNumber] = checkAccessMethodInputParameter.ParameterInstance;
											}
										}
										if (num2 % entityIdentifierCount != 0 || num2 == 0)
										{
											throw new MetadataException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BadInputIdCount"), new object[1] { checkAccessMethodInstance.Name }), typeof(IIdentifier), ExceptionHelper.Instance);
										}
										CheckAccessExecutionContext checkAccessExecutionContext = new CheckAccessExecutionContext();
										list.Add(checkAccessExecutionContext);
										checkAccessExecutionContext.thisEntity = thisEntity;
										checkAccessExecutionContext.index = j;
										checkAccessExecutionContext.defaultParameterInstances = array2;
										checkAccessExecutionContext.lobSystemInstance = lobSystemInstance;
										checkAccessExecutionContext.checkAccessMethodInstance = checkAccessMethodInstance;
										checkAccessExecutionContext.checkAccessMethod = checkAccessMethod;
										checkAccessExecutionContext.nonReturnParameters = nonReturnParameters;
										checkAccessExecutionContext.returnTypeDescriptor = returnTypeDescriptor;
										checkAccessExecutionContext.returnCollectionTypeDescriptor = returnCollectionTypeDescriptor;
										checkAccessExecutionContext.returnParameter = returnParameter;
										checkAccessExecutionContext.dataSystemUtility = dataSystemUtility;
										checkAccessExecutionContext.signal = new AutoResetEvent(initialState: false);
										checkAccessExecutionContext.operationContext = GetOperationContext();
										if (SPSecurity.AuthenticationMode == AuthenticationMode.Windows)
										{
											SPThreadPool.QueueServiceRequestWorkItem(ExecuteCheckAccessWorker, checkAccessExecutionContext);
										}
										else
										{
											SPThreadPool.QueueUserWorkItemWithUserToken(ExecuteCheckAccessWorker, checkAccessExecutionContext, SPControl.GetContextSite(HttpContext.Current).UserToken);
										}
									}
									for (int l = i; l < i + num && l < subIdentifierArrayArray.Length; l++)
									{
										try
										{
											list[l - i].signal.WaitOne();
										}
										finally
										{
											list[l - i].signal.Close();
										}
										array[list[l - i].index] = list[l - i].effectiveRights;
									}
								}
								return array;
							}

							internal void ExecuteCheckAccessWorker(object executionContext)
							{
								CheckAccessExecutionContext checkAccessExecutionContext = executionContext as CheckAccessExecutionContext;
								OperationContext operationContext = GetOperationContext();
								SetOperationContext(checkAccessExecutionContext.operationContext);
								try
								{
									IEntity thisEntity = checkAccessExecutionContext.thisEntity;
									object[] overrideArgs = checkAccessExecutionContext.defaultParameterInstances;
									ILobSystemInstance lobSystemInstance = checkAccessExecutionContext.lobSystemInstance;
									IMethodInstance checkAccessMethodInstance = checkAccessExecutionContext.checkAccessMethodInstance;
									IMethod checkAccessMethod = checkAccessExecutionContext.checkAccessMethod;
									IParameterCollection nonReturnParameters = checkAccessExecutionContext.nonReturnParameters;
									ITypeDescriptor returnTypeDescriptor = checkAccessExecutionContext.returnTypeDescriptor;
									ITypeDescriptor returnCollectionTypeDescriptor = checkAccessExecutionContext.returnCollectionTypeDescriptor;
									IParameter returnParameter = checkAccessExecutionContext.returnParameter;
									ISystemUtility dataSystemUtility = checkAccessExecutionContext.dataSystemUtility;
									try
									{
										base.ExecuteInternal(thisEntity, lobSystemInstance, lobSystemInstance.GetLobSystem(), checkAccessMethodInstance, checkAccessMethod, nonReturnParameters, ref overrideArgs);
										if (overrideArgs[returnParameter.OrdinalNumber] == null)
										{
											throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
										}
										if (returnCollectionTypeDescriptor != null)
										{
											object obj = ExtractTargetAndTouchOuterStreams(thisEntity, returnParameter, returnParameter.GetRootTypeDescriptor(), overrideArgs[returnParameter.OrdinalNumber], returnCollectionTypeDescriptor, returnParameter.GetRootTypeDescriptor(), 0u);
											if (obj == null)
											{
												throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
											}
											ITypeDescriptorCollection childTypeDescriptors = returnCollectionTypeDescriptor.GetChildTypeDescriptors();
											if (childTypeDescriptors.Count != 1)
											{
												throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_TypeDescriptor_IsCollectionHasMultipleChildren"), returnCollectionTypeDescriptor.Name, returnCollectionTypeDescriptor.Id, returnParameter.Name, returnParameter.Id), returnCollectionTypeDescriptor, "IsCollection", ExceptionHelper.Instance);
											}
											ITypeDescriptor instanceRootTypeDescriptor = childTypeDescriptors[0];
											SharedEntityState sharedEntityState = new SharedEntityState(thisEntity, checkAccessMethodInstance, lobSystemInstance);
											IEnumerator enumerator = null;
											PermissionSet permissionSet = new PermissionSet(PermissionState.Unrestricted);
											permissionSet.Assert();
											try
											{
												try
												{
													enumerator = dataSystemUtility.CreateEntityInstanceDataEnumerator(obj, sharedEntityState);
												}
												finally
												{
													PermissionSet.RevertAssert();
												}
											}
											catch
											{
												throw;
											}
											if (enumerator == null)
											{
												throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
											}
											IEntityInstanceEnumerator entityInstanceEnumerator = new EntityInstanceEnumeratorBase(enumerator, sharedEntityState);
											try
											{
												if (!entityInstanceEnumerator.MoveNext())
												{
													throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CheckAccessInaccurateRightsCountReturned"), 0, 1, checkAccessMethod.GetDataClass().Name, checkAccessMethod.GetDataClass().Id));
												}
												object adapterObject = entityInstanceEnumerator.Current.AdapterObject;
												if (entityInstanceEnumerator.MoveNext())
												{
													throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_CheckAccessInaccurateRightsCountReturned"), 1, ">1", checkAccessMethod.GetDataClass().Name, checkAccessMethod.GetDataClass().Id));
												}
												object value = returnParameter.TypeReflector.Get(returnTypeDescriptor, instanceRootTypeDescriptor, adapterObject);
												checkAccessExecutionContext.effectiveRights = Convert.ToInt64(value, CultureInfo.InvariantCulture);
												return;
											}
											finally
											{
												entityInstanceEnumerator.Close();
											}
										}
										object obj3 = ExtractTargetAndTouchOuterStreams(thisEntity, returnParameter, returnParameter.GetRootTypeDescriptor(), overrideArgs[returnParameter.OrdinalNumber], returnTypeDescriptor, returnParameter.GetRootTypeDescriptor(), 0u);
										if (obj3 == null)
										{
											throw new BackendNullReturnException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_BackendReturnedNull")));
										}
										checkAccessExecutionContext.effectiveRights = Convert.ToInt64(obj3, CultureInfo.InvariantCulture);
									}
									catch (Exception ex)
									{
										if (PortalLog.ShouldLog(PortalLogLevel.Critical))
										{
											PortalLog.LogStringTag(0, ULSCat.msoulscat_SPS_BusinessData, "An error occurred in an Access Check Worker thread: " + ex.ToString());
										}
										checkAccessExecutionContext.effectiveRights = 0L;
									}
									finally
									{
										checkAccessExecutionContext.signal.Set();
									}
								}
								finally
								{
									SetOperationContext(operationContext);
								}
							}

							public IEntityInstance FindSpecific(IEntity thisEntity, Identity entityInstanceIdentity, string specificFinderName, ILobSystemInstance lobSystemInstance, OperationMode mode, bool readNow)
							{
								if (readNow)
								{
									return FindSpecific(thisEntity, entityInstanceIdentity, specificFinderName, lobSystemInstance, mode);
								}
								CacheUsage cacheUsage = mode.CacheUsage;
								if (cacheUsage == CacheUsage.Default)
								{
									cacheUsage = thisEntity.GetDefaultOperationMode().CacheUsage;
								}
								if (OfflineController == null)
								{
									cacheUsage = CacheUsage.Online;
								}
								OperationMode mode2 = new OperationMode(cacheUsage, mode.Freshness, mode.AllowPartialData, mode.DoNotDetectConflicts);
								if (cacheUsage == CacheUsage.Online)
								{
									return new ReadOnAccessEntityInstance(thisEntity, entityInstanceIdentity, specificFinderName, lobSystemInstance, mode2);
								}
								return new ReadOnAccessOfflineEntityInstance(thisEntity, entityInstanceIdentity, specificFinderName, lobSystemInstance, mode2);
							}

							public IEntityInstance FindSpecific(IEntity thisEntity, Identity entityInstanceIdentity, string specificFinderName, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								if (mode == null)
								{
									throw new ArgumentNullException("operationMode");
								}
								if (entityInstanceIdentity == null)
								{
									throw new ArgumentNullException("entityInstanceIdentity");
								}
								if (specificFinderName == null)
								{
									throw new ArgumentNullException("specificFinderName");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								CacheUsage cacheUsage = ((mode.CacheUsage != CacheUsage.Default) ? mode.CacheUsage : thisEntity.GetDefaultOperationMode().CacheUsage);
								IEntityInstance entityInstance;
								if (mode.CacheUsage == CacheUsage.Online || OfflineController == null)
								{
									entityInstance = FindSpecific(thisEntity, entityInstanceIdentity, specificFinderName, lobSystemInstance);
								}
								else
								{
									if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
									{
										throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
									}
									IView specificFinderView = thisEntity.GetSpecificFinderView(specificFinderName);
									AuthoritativeDataStatus status = AuthoritativeDataStatus.Invalid;
									IOfflineEntityInstance offlineEntityInstance = null;
									bool flag = false;
									DateTime lastRefreshAt;
									try
									{
										offlineEntityInstance = OfflineController.Read(specificFinderView, entityInstanceIdentity, lobSystemInstance, out lastRefreshAt, out status);
										if (cacheUsage == CacheUsage.Cached && offlineEntityInstance.IsAuthoritative && DateTime.UtcNow - lastRefreshAt > mode.Freshness)
										{
											flag = true;
										}
									}
									catch (ObjectNotFoundException)
									{
										if (cacheUsage == CacheUsage.Offline || entityInstanceIdentity.IsTemporary)
										{
											throw;
										}
										flag = true;
									}
									if (offlineEntityInstance != null)
									{
										if (offlineEntityInstance.SynchronizationStatus == SynchronizationStatus.RefreshNeeded && status == AuthoritativeDataStatus.Invalid)
										{
											if (!mode.AllowPartialData)
											{
												throw new ObjectNotFoundException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_EntityInstanceNotFound"));
											}
											flag = cacheUsage == CacheUsage.Cached;
										}
										else if (offlineEntityInstance.SynchronizationStatus == SynchronizationStatus.PendingDelete && !mode.AllowPartialData)
										{
											throw new ObjectDeletedException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_EntityInstanceIsDeleted"));
										}
									}
									if (flag)
									{
										IEntityInstance entityInstance2 = FindSpecific(thisEntity, entityInstanceIdentity, specificFinderName, lobSystemInstance);
										offlineController.UpdateAuthoritative(specificFinderView, entityInstanceIdentity, lobSystemInstance.Name, ModelHelper.GetCacheFields(entityInstance2, OfflineController.GetFieldNames(specificFinderView)), ModelHelper.GetCacheAssociations(entityInstance2), DateTime.MaxValue.ToUniversalTime(), AuthoritativeDataStatus.Fresh, entityInstance2.CalculateHashCode());
										offlineEntityInstance = OfflineController.Read(specificFinderView, entityInstanceIdentity, lobSystemInstance, out lastRefreshAt, out status);
									}
									entityInstance = offlineEntityInstance;
								}
								entityInstance.InstanceOperationMode.DoNotDetectConflicts = mode.DoNotDetectConflicts;
								return entityInstance;
							}

							public IEntityInstanceEnumerator FindFiltered(IEntity thisEntity, IFilterCollection filterCollection, string finderName, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								if (mode == null)
								{
									throw new ArgumentNullException("operationMode");
								}
								CacheUsage cacheUsage = ((mode.CacheUsage != CacheUsage.Default) ? mode.CacheUsage : thisEntity.GetDefaultOperationMode().CacheUsage);
								if (cacheUsage == CacheUsage.Online || OfflineController == null)
								{
									return FindFiltered(thisEntity, filterCollection, finderName, lobSystemInstance);
								}
								if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
								}
								IView view = thisEntity.GetFinderView(finderName);
								string relatedSpecificFinderName = view.RelatedSpecificFinderName;
								if (!string.IsNullOrEmpty(relatedSpecificFinderName))
								{
									view = thisEntity.GetSpecificFinderView(relatedSpecificFinderName);
								}
								IEntityInstanceEnumerator entityInstanceEnumerator = OfflineController.Query(view, ModelHelper.GetCacheFilters(view, filterCollection), lobSystemInstance, mode.AllowPartialData);
								if (entityInstanceEnumerator is IOfflineEntityInstanceEnumeratorInternal offlineEntityInstanceEnumeratorInternal)
								{
									offlineEntityInstanceEnumeratorInternal.SharedEntityState = new SharedEntityState(thisEntity, thisEntity.GetMethodInstance(finderName, MethodInstanceType.Finder), lobSystemInstance);
								}
								return entityInstanceEnumerator;
							}

							public IEntityInstanceEnumerator FindAssociated(IEntity thisEntity, Microsoft.BusinessData.Runtime.EntityInstanceCollection sourceEntityInstances, IAssociation association, IFilterCollection filterCollection, ILobSystemInstance lobSystemInstance, OperationMode mode)
							{
								if (sourceEntityInstances == null)
								{
									throw new ArgumentNullException("sourceEntityInstances");
								}
								if (association == null)
								{
									throw new ArgumentNullException("association");
								}
								if (lobSystemInstance == null)
								{
									throw new ArgumentNullException("lobSystemInstance");
								}
								if (association.MethodInstanceType != MethodInstanceType.AssociationNavigator)
								{
									throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Entity_IncorrectAssociationStereotype"), new object[3]
									{
										"FindAssociated",
										MethodInstanceType.AssociationNavigator,
										association.MethodInstanceType
									}));
								}
								if (association.GetDestination().Id != thisEntity.Id)
								{
									throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_EntityRuntime_AssociationNavigatorCanOnlyBeExecutedFromTheDestination"));
								}
								CacheUsage cacheUsage = ((mode.CacheUsage != CacheUsage.Default) ? mode.CacheUsage : thisEntity.GetDefaultOperationMode().CacheUsage);
								if (cacheUsage == CacheUsage.Online || OfflineController == null)
								{
									return FindAssociated(thisEntity, sourceEntityInstances, association, filterCollection, lobSystemInstance);
								}
								if (lobSystemInstance.GetLobSystem().Id != thisEntity.GetLobSystem().Id)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_DataClass_cs0"), "lobSystemInstance");
								}
								CommonInputValidationForAssociations(association, sourceEntityInstances);
								IView associationView = association.GetDestination().GetAssociationView(association);
								IDictionary<Pair<AssociationInfo, IEntity>, Identity> dictionary = new Dictionary<Pair<AssociationInfo, IEntity>, Identity>();
								foreach (IEntityInstance sourceEntityInstance2 in sourceEntityInstances)
								{
									dictionary.Add(new Pair<AssociationInfo, IEntity>(new AssociationInfo(association), sourceEntityInstance2.Entity), sourceEntityInstance2.GetIdentity());
								}
								bool reverse = false;
								if (association.AssociationGroup != null)
								{
									reverse = association.AssociationGroup.IsReverse(association);
								}
								IAssociationInternal associationInternal = association as IAssociationInternal;
								IEntityInstanceEnumerator entityInstanceEnumerator;
								if (associationInternal.AssociationType != AssociationTypeEnum.ToMany && ModelHelper.DoesStoreFK(association, sourceEntityInstances[0].ViewDefinition))
								{
									IEntityInstance sourceEntityInstance = sourceEntityInstances[0];
									Identity item = FindAndGetForeignKeyForDestination(sourceEntityInstance, association, throwIfNull: true);
									entityInstanceEnumerator = OfflineController.ReadMultiple(associationView, new List<Identity> { item }, lobSystemInstance, mode.AllowPartialData);
								}
								else
								{
									IView viewToCheck = associationView;
									string relatedSpecificFinderName = associationView.RelatedSpecificFinderName;
									if (relatedSpecificFinderName != null)
									{
										viewToCheck = association.GetDestination().GetSpecificFinderView(relatedSpecificFinderName);
									}
									entityInstanceEnumerator = ((!ModelHelper.DoesStoreFK(association, viewToCheck)) ? OfflineController.QueryAssociatedNonForeignKey(associationView, dictionary, ModelHelper.GetCacheFilters(associationView, filterCollection), lobSystemInstance, reverse, mode.AllowPartialData) : OfflineController.QueryAssociated(associationView, dictionary, ModelHelper.GetCacheFilters(associationView, filterCollection), lobSystemInstance, mode.AllowPartialData));
								}
								if (entityInstanceEnumerator is IOfflineEntityInstanceEnumeratorInternal offlineEntityInstanceEnumeratorInternal)
								{
									offlineEntityInstanceEnumeratorInternal.SharedEntityState = new SharedEntityState(thisEntity, association, lobSystemInstance);
								}
								return entityInstanceEnumerator;
							}

							public void Delete(IEntityInstance thisInstance)
							{
								INamedMethodInstanceDictionary methodInstances = thisInstance.Entity.GetMethodInstances(MethodInstanceType.Deleter);
								if (methodInstances.Count == 1)
								{
									IMethodInstance value = methodInstances[0].Value;
									IParameterCollection nonReturnParameters = ((IMethodInternal)value.GetMethod()).GetNonReturnParameters();
									object[] overrideArgs = ((IMethodInternal)value.GetMethod()).CreateDefaultParameterInstancesInternal(value, nonReturnParameters);
									ExecuteWithInstance(thisInstance, value, ref overrideArgs);
									return;
								}
								throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_DataClass_StereotypeUnavailable"), new object[3]
								{
									MethodInstanceType.Deleter,
									thisInstance.Entity.Name,
									thisInstance.Entity.Namespace
								}), thisInstance.Entity, "MethodInstances", ExceptionHelper.Instance);
							}

							public object ExecuteWithInstance(IEntityInstance thisInstance, IMethodInstance methodInstance, ref object[] overrideArgs)
							{
								ILobSystem lobSystem = thisInstance.LobSystemInstance.GetLobSystem();
								IMethod method = methodInstance.GetMethod();
								if (methodInstance == null)
								{
									throw new ArgumentNullException("methodInstance");
								}
								if (overrideArgs.Length != method.GetParameters().Count)
								{
									throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AbstractEntityInstance_cs7"), "overrideArgs");
								}
								IMethodInternal methodInternal = method as IMethodInternal;
								IParameterCollection nonReturnParameters = methodInternal.GetNonReturnParameters();
								Identity identity = thisInstance.GetIdentity();
								object[] identifierValues = identity.GetIdentifierValues();
								if (identifierValues.Length == 0 && method.GetDataClass() is IEntity entity && entity.GetIdentifierCount() == 0)
								{
									throw new MetadataException(Resources.ResourceManager.GetString("ApplicationRegistry_Exception_AbstractEntityInstance_cs8"), typeof(IEntity), ExceptionHelper.Instance);
								}
								IdentifierProvider identifierProvider = new IdentifierProvider(overrideArgs, nonReturnParameters);
								CompositeIdentifier primaryIdentifier = identifierProvider.GetPrimaryIdentifier();
								primaryIdentifier.SetIdentity(identity);
								return ExecuteInternal(thisInstance.Entity, thisInstance.LobSystemInstance, lobSystem, methodInstance, method, nonReturnParameters, ref overrideArgs, methodInstance.GetFilters());
							}

							[PermissionSet(SecurityAction.Assert, Name = "FullTrust", Unrestricted = true)]
							private void SetOperationContext(OperationContext context)
							{
								OperationContext.Current = context;
							}

							[PermissionSet(SecurityAction.Assert, Name = "FullTrust", Unrestricted = true)]
							private OperationContext GetOperationContext()
							{
								return OperationContext.Current;
							}
						}
