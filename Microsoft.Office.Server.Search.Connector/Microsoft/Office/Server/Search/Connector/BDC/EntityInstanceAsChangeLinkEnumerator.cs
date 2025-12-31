using System;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal class EntityInstanceAsChangeLinkEnumerator : EntityInstanceEnumerator<IItemChangeInfo>
{
	private IEntity entity;

	private IEntityInstance parentEntityInstance;

	private INamingContainer namingContainer;

	private bool deletes;

	private IMethodInstance methodInstance;

	private ILobSystemInstance lobSystemInstance;

	private Executor executor;

	internal EntityInstanceAsChangeLinkEnumerator(IEntity entity, INamingContainer namingContainer, ILobSystemInstance lobSystemInstance, bool deletes)
	{
		Util.EnsureNotNull("entity", entity);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.lobSystemInstance = lobSystemInstance;
		this.entity = entity;
		this.deletes = deletes;
		MethodInstanceType methodInstanceType = MethodInstanceType.ChangedIdEnumerator;
		if (deletes)
		{
			methodInstanceType = MethodInstanceType.DeletedIdEnumerator;
		}
		methodInstance = Util.GetStereoType(this.entity, methodInstanceType, throwIfNotFound: true);
		executor = EnumerateFromEntity;
	}

	internal EntityInstanceAsChangeLinkEnumerator(IAssociation association, IEntityInstance parentEntityInstance, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("association", association);
		Util.EnsureNotNull("parentEntityInstance", parentEntityInstance);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.parentEntityInstance = parentEntityInstance;
		methodInstance = association;
		this.lobSystemInstance = lobSystemInstance;
		entity = association.GetDestination();
		executor = EnumerateFromEntityInstance;
	}

	~EntityInstanceAsChangeLinkEnumerator()
	{
		Dispose(disposing: false);
	}

	protected override IFilterCollection GetFilters()
	{
		return methodInstance.GetFilters();
	}

	protected override IEntityInstanceEnumerator Execute(IFilterCollection filters)
	{
		return executor(filters);
	}

	protected override IItemChangeInfo MorphEntityInstance(IEntityInstance entityInstance)
	{
		INamedPropertyDictionary properties = methodInstance.GetProperties();
		bool flag = properties.ContainsKey("UseClientCachingForSearch");
		bool flag2 = properties.ContainsKey("WindowsSecurityDescriptorField");
		switch (methodInstance.MethodInstanceType)
		{
		case MethodInstanceType.ChangedIdEnumerator:
		case MethodInstanceType.DeletedIdEnumerator:
		{
			bool isDeleted = methodInstance.MethodInstanceType == MethodInstanceType.DeletedIdEnumerator;
			if (flag && !flag2)
			{
				return new CacheableEntityInstanceChangeLink(entityInstance, methodInstance, namingContainer, isDeleted);
			}
			return new EntityInstanceChangeLink(entityInstance, methodInstance, namingContainer, isDeleted);
		}
		case MethodInstanceType.AssociationNavigator:
			if (flag && !flag2)
			{
				return new CacheableEntityInstanceChangeLink(entityInstance, methodInstance, namingContainer);
			}
			return new EntityInstanceChangeLink(entityInstance, methodInstance, namingContainer);
		default:
			return null;
		}
	}

	private IEntityInstanceEnumerator EnumerateFromEntity(IFilterCollection filters)
	{
		if (deletes)
		{
			return entity.EnumerateDeletedIdentities(new DateTime(1900, 1, 1), filters, lobSystemInstance);
		}
		return entity.EnumerateChangedIdentities(new DateTime(1900, 1, 1), filters, lobSystemInstance);
	}

	private IEntityInstanceEnumerator EnumerateFromEntityInstance(IFilterCollection filters)
	{
		return parentEntityInstance.GetAssociatedInstances((IAssociation)methodInstance, filters);
	}
}
