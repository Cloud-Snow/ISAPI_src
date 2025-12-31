using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM;

[ClientCallableType(ServerTypeId = "493FB354-E4A4-4577-B7F4-64BB868C128E", FactoryType = typeof(BCSObjectFactory), ObjectIdentityPropertyName = "CanonicalId")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class Entity
{
	private IEntity m_entity;

	internal string CanonicalId => BCSObjectFactory.GetEntityCanonicalId(m_entity);

	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallable]
	internal string Name => m_entity.Name;

	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)]
	[ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)]
	[ClientCallable]
	internal string Namespace => m_entity.Namespace;

	[ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.MinValue, Value = 0)]
	[ClientCallable]
	internal long EstimatedInstanceCount => m_entity.EstimatedInstanceCount;

	internal Entity(IEntity entity)
	{
		m_entity = entity;
	}

	private AbstractEntityInstanceCollection BuildEntityInstanceCollection(IEntityInstanceEnumerator entityInstances)
	{
		AbstractEntityInstanceCollection abstractEntityInstanceCollection = new AbstractEntityInstanceCollection();
		while (entityInstances.MoveNext())
		{
			if (entityInstances.Current is AbstractEntityInstance t)
			{
				abstractEntityInstanceCollection.Add(t);
			}
		}
		return abstractEntityInstanceCollection;
	}

	[ClientCallable]
	internal IdentifierCollection GetIdentifiers()
	{
		IIdentifierCollection identifiers = m_entity.GetIdentifiers();
		IdentifierCollection identifierCollection = new IdentifierCollection(identifiers.Count);
		foreach (IIdentifier item in identifiers)
		{
			identifierCollection.Add(new Identifier(item));
		}
		return identifierCollection;
	}

	[ClientCallable]
	internal int GetIdentifierCount()
	{
		return m_entity.GetIdentifierCount();
	}

	[ClientCallable]
	internal LobSystem GetLobSystem()
	{
		return new LobSystem(m_entity.GetLobSystem());
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "View with the given method instance name cannot be found.")]
	[ClientCallable]
	internal View GetCreatorView([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string methodInstanceName)
	{
		return m_entity.GetCreatorView(methodInstanceName) as View;
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "View with the given method name cannot be found.")]
	[ClientCallable]
	internal View GetUpdaterView([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string updaterName)
	{
		return m_entity.GetUpdaterView(updaterName) as View;
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "View with the given method name cannot be found.")]
	[ClientCallable]
	internal View GetFinderView([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string methodInstanceName)
	{
		return m_entity.GetFinderView(methodInstanceName) as View;
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "View with the given method name cannot be found.")]
	[ClientCallable]
	internal View GetSpecificFinderView([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string specificFinderName)
	{
		return m_entity.GetSpecificFinderView(specificFinderName) as View;
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "Default specific finder cannot be found.")]
	[ClientCallable]
	internal View GetDefaultSpecificFinderView()
	{
		return m_entity.GetDefaultSpecificFinderView() as View;
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "An external item with the given identity does not exist.")]
	[ClientCallableMethod]
	internal AbstractEntityInstance FindSpecificDefault([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] Identity identity, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		try
		{
			return m_entity.FindSpecific(identity, lobSystemInstance) as AbstractEntityInstance;
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "There is no specific finder available with the given name.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "An external item with the given identity does not exist.")]
	[ClientCallableMethod]
	internal AbstractEntityInstance FindSpecific([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] Identity identity, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotEmpty)] string specificFinderName, [ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		try
		{
			return m_entity.FindSpecific(identity, specificFinderName, lobSystemInstance) as AbstractEntityInstance;
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "An external item with the given id does not exist.")]
	[ClientCallableMethod]
	internal AbstractEntityInstance FindSpecificDefaultByBdcId([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string bdcIdentity, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		if (string.IsNullOrEmpty(bdcIdentity))
		{
			throw new ArgumentNullException("bdcIdentity");
		}
		object[] identifierValues = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId(bdcIdentity);
		Identity identity = new Identity(identifierValues);
		return FindSpecificDefault(identity, lobSystemInstance);
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "There is no specific finder available with the given name.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "An external item with the given id does not exist.")]
	[ClientCallableMethod]
	internal AbstractEntityInstance FindSpecificByBdcId([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string bdcIdentity, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.NotEmpty)] string specificFinderName, [ClientCallableConstraint(FixedId = "5", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		if (string.IsNullOrEmpty(bdcIdentity))
		{
			throw new ArgumentNullException("bdcIdentity");
		}
		object[] identifierValues = Microsoft.SharePoint.BusinessData.Infrastructure.EntityInstanceIdEncoder.DecodeEntityInstanceId(bdcIdentity);
		Identity identity = new Identity(identifierValues);
		return FindSpecific(identity, specificFinderName, lobSystemInstance);
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "There is no finder available with the given name.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "External item with the given finder does not exist.")]
	[ClientCallableMethod]
	internal AbstractEntityInstanceCollection FindFiltered([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FilterCollection filterList, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotEmpty)] string nameOfFinder, [ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		if (filterList == null)
		{
			throw new ArgumentNullException("filterList");
		}
		if (string.IsNullOrEmpty(nameOfFinder))
		{
			throw new ArgumentNullException("nameOfFinder");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		AbstractEntityInstanceCollection abstractEntityInstanceCollection = null;
		try
		{
			using IEntityInstanceEnumerator entityInstances = m_entity.FindFiltered(filterList.BaseFilterCollection, nameOfFinder, lobSystemInstance);
			return BuildEntityInstanceCollection(entityInstances);
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "There is no association available with the given name.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "External item with the given inputs does not exist.")]
	[ClientCallableMethod]
	internal AbstractEntityInstanceCollection FindAssociated([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] AbstractEntityInstance entityInstance, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotEmpty)] string associationName, [ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.NotNull)] Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FilterCollection filterList, [ClientCallableConstraint(FixedId = "5", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		if (string.IsNullOrEmpty(associationName))
		{
			throw new ArgumentNullException("associationName");
		}
		if (filterList == null)
		{
			throw new ArgumentNullException("filterList");
		}
		if (entityInstance == null)
		{
			throw new ArgumentNullException("entityInstance");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		AbstractEntityInstanceCollection abstractEntityInstanceCollection = null;
		try
		{
			IAssociation association = (IAssociation)m_entity.GetMethodInstance(associationName, MethodInstanceType.AssociationNavigator);
			Microsoft.BusinessData.Runtime.EntityInstanceCollection entityInstanceCollection = new Microsoft.BusinessData.Runtime.EntityInstanceCollection();
			entityInstanceCollection.Add(entityInstance);
			using IEntityInstanceEnumerator entityInstances = m_entity.FindAssociated(entityInstanceCollection, association, filterList.BaseFilterCollection, lobSystemInstance);
			return BuildEntityInstanceCollection(entityInstances);
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "Method Instance with the given method instance name cannot be found.")]
	[ClientCallableMethod]
	internal Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FilterCollection GetFilters([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string methodInstanceName)
	{
		if (string.IsNullOrEmpty(methodInstanceName))
		{
			throw new ArgumentNullException("methodInstanceName");
		}
		INamedMethodInstanceDictionary methodInstances = m_entity.GetMethodInstances();
		if (!methodInstances.ContainsKey(methodInstanceName))
		{
			throw new MetadataObjectNotFoundException(SPResource.GetString(CultureInfo.CurrentUICulture, "MethodInstanceNameNotFound"));
		}
		IMethodInstance methodInstance = methodInstances[methodInstanceName];
		IFilterCollection filters = methodInstance.GetFilters();
		return new Microsoft.SharePoint.BusinessData.MetadataModel.Collections.FilterCollection(filters);
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to read an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "argexception", ErrorType = typeof(ArgumentException), Condition = "Set of parameters provided do not exactly match what is defined by the metadata or execution result produces a collection as per BDC model but not enumerable")]
	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "There is no method instance available with the given name.")]
	[ClientCallableExceptionConstraint(FixedId = "objectnotfound", ErrorType = typeof(ObjectNotFoundException), Condition = "An external item with the given input does not exist.")]
	[ClientCallableMethod]
	internal MethodExecutionResult Execute([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string methodInstanceName, [ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance, object[] inputParams)
	{
		if (string.IsNullOrEmpty(methodInstanceName))
		{
			throw new ArgumentNullException("methodInstanceName");
		}
		if (lobSystemInstance == null)
		{
			throw new ArgumentNullException("lobSystemInstance");
		}
		ReturnParameterCollection returnParameterCollection = new ReturnParameterCollection();
		try
		{
			IMethodInstance methodInstance = m_entity.GetMethodInstance(methodInstanceName, MethodInstanceType.GenericInvoker);
			ITypeDescriptor returnTypeDescriptor = methodInstance.GetReturnTypeDescriptor();
			IParameter parameter = null;
			if (returnTypeDescriptor != null)
			{
				parameter = returnTypeDescriptor.GetParameter();
			}
			object[] overrideArgs = null;
			int num = (methodInstance.HasReturnTypeDescriptor ? 1 : 0);
			if (inputParams != null)
			{
				overrideArgs = new object[inputParams.Length + num];
				Array.Copy(inputParams, overrideArgs, inputParams.Length);
			}
			else if (num > 0)
			{
				overrideArgs = new object[1];
			}
			m_entity.Execute(methodInstance, lobSystemInstance, ref overrideArgs);
			object obj = null;
			if (parameter != null)
			{
				obj = overrideArgs[parameter.OrdinalNumber];
			}
			if (obj != null && returnTypeDescriptor != null)
			{
				View view = new View(methodInstance);
				if (returnTypeDescriptor.IsCollection)
				{
					IEnumerator enumerator = ((!(obj is IEnumerable enumerable)) ? (obj as IEnumerator) : enumerable.GetEnumerator());
					if (enumerator == null)
					{
						throw new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "MethodExecuteError"));
					}
					try
					{
						while (enumerator.MoveNext())
						{
							FieldValueDictionary t = new FieldValueDictionary(view, enumerator.Current, null);
							returnParameterCollection.Add(t);
						}
					}
					finally
					{
						if (enumerator is IDisposable disposable)
						{
							disposable.Dispose();
						}
					}
				}
				else
				{
					FieldValueDictionary fieldValueDictionary = null;
					if (returnTypeDescriptor.IsLeaf())
					{
						DynamicType dynamicType = new DynamicType();
						string text = ((!string.IsNullOrEmpty(returnTypeDescriptor.LobName)) ? returnTypeDescriptor.LobName : returnTypeDescriptor.Name);
						dynamicType.Add(text, obj);
						List<string> list = new List<string>(1);
						list.Add(text);
						fieldValueDictionary = new FieldValueDictionary(view, list, dynamicType);
					}
					else
					{
						fieldValueDictionary = new FieldValueDictionary(view, obj, null);
					}
					returnParameterCollection.Add(fieldValueDictionary);
				}
			}
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
		return new MethodExecutionResult(returnParameterCollection);
	}

	[ClientCallableExceptionConstraint(FixedId = "metadataobjectnotfound", ErrorType = typeof(MetadataObjectNotFoundException), Condition = "There is no association available with the given name.")]
	[ClientCallableMethod]
	internal View GetAssociationView([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotEmpty)] string associationName)
	{
		if (string.IsNullOrEmpty(associationName))
		{
			throw new ArgumentNullException("associationName");
		}
		IAssociation association = (IAssociation)m_entity.GetMethodInstance(associationName, MethodInstanceType.AssociationNavigator);
		return m_entity.GetAssociationView(association) as View;
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to create an external item.")]
	[ClientCallableExceptionConstraint(FixedId = "invalidmetadata", ErrorType = typeof(InvalidMetadataObjectException), Condition = "The create method does not have a return value. A proper Identity object must be supplied for create function.")]
	[ClientCallableExceptionConstraint(FixedId = "invalidoperation", ErrorType = typeof(InvalidOperationException), Condition = "Creator MethodInstances may not return collections.")]
	[ClientCallableMethod(ReturnObjectIdentity = true)]
	internal Identity Create([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] FieldValueDictionary fieldValues, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		try
		{
			return m_entity.Create(fieldValues, lobSystemInstance);
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to create a subscription.")]
	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Atleast one of the parameters is null")]
	[ClientCallableExceptionConstraint(FixedId = "unauthorizedaccess", ErrorType = typeof(UnauthorizedAccessException), Condition = "User does not have permissions to create a subscription.")]
	[ClientCallableMethod]
	internal Subscription Subscribe(EntityEventType_Client eventType, [ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] NotificationCallback notificationCallback, string onBehalfOfUser, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotEmpty)] string subscriberName, [ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		EntityExtension entityExtension = new EntityExtension(m_entity);
		try
		{
			return entityExtension.Subscribe((EntityEventType)eventType, notificationCallback, onBehalfOfUser, subscriberName, lobSystemInstance);
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}

	[ClientCallableExceptionConstraint(FixedId = "accessdenied", ErrorType = typeof(AccessDeniedException), Condition = "User does not have permissions to unsubscribe.")]
	[ClientCallableExceptionConstraint(FixedId = "argumentnull", ErrorType = typeof(ArgumentNullException), Condition = "Atleast one of the parameters is null")]
	[ClientCallableExceptionConstraint(FixedId = "unauthorizedaccess", ErrorType = typeof(UnauthorizedAccessException), Condition = "User does not have permissions to unsubscribe.")]
	[ClientCallableMethod]
	internal void Unsubscribe([ClientCallableConstraint(FixedId = "1", Type = ClientCallableConstraintType.NotNull)] Subscription subscription, string onBehalfOfUser, [ClientCallableConstraint(FixedId = "2", Type = ClientCallableConstraintType.NotNull)][ClientCallableConstraint(FixedId = "3", Type = ClientCallableConstraintType.NotEmpty)] string unsubscriberName, [ClientCallableConstraint(FixedId = "4", Type = ClientCallableConstraintType.NotNull)] LobSystemInstance lobSystemInstance)
	{
		EntityExtension entityExtension = new EntityExtension(m_entity);
		try
		{
			entityExtension.Unsubscribe(subscription, onBehalfOfUser, unsubscriberName, lobSystemInstance);
		}
		catch (Exception ex)
		{
			BdcClientUtil.LogBcsErrorToUsageProvider(m_entity.Catalog, ex.Message);
			throw;
		}
	}
}
