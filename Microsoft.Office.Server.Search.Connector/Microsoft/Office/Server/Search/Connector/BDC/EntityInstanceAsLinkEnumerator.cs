using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal class EntityInstanceAsLinkEnumerator : EntityInstanceEnumerator<IItemInfo>
{
	private INamingContainer namingContainer;

	private IEntityInstance parentEntityInstance;

	private IMethodInstance methodInstance;

	private ILobSystemInstance lobSystemInstance;

	private IEntity entity;

	private Executor executor;

	internal EntityInstanceAsLinkEnumerator(IAssociation association, IEntityInstance parentEntityInstance, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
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
		executor = ExecuteAssociated;
	}

	internal EntityInstanceAsLinkEnumerator(IMethodInstance methodInstance, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("methodInstance", methodInstance);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.methodInstance = methodInstance;
		this.lobSystemInstance = lobSystemInstance;
		entity = this.methodInstance.GetMethod().GetDataClass() as IEntity;
		executor = ExecuteFiltered;
	}

	internal EntityInstanceAsLinkEnumerator(IEntity entity, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("entity", entity);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.lobSystemInstance = lobSystemInstance;
		this.entity = entity;
		methodInstance = Util.GetStereoType(entity, MethodInstanceType.IdEnumerator, throwIfNotFound: true);
		executor = ExecuteIdEnumerator;
	}

	~EntityInstanceAsLinkEnumerator()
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

	protected override IItemInfo MorphEntityInstance(IEntityInstance entityInstance)
	{
		INamedPropertyDictionary properties = methodInstance.GetProperties();
		bool flag = properties.ContainsKey("UseClientCachingForSearch");
		bool flag2 = properties.ContainsKey("WindowsSecurityDescriptorField");
		switch (methodInstance.MethodInstanceType)
		{
		case MethodInstanceType.AssociationNavigator:
			if (flag && !flag2)
			{
				return new CacheableEntityInstanceLink(entityInstance, methodInstance, namingContainer, parentEntityInstance);
			}
			return new EntityInstanceLink(entityInstance, methodInstance, namingContainer, parentEntityInstance);
		case MethodInstanceType.IdEnumerator:
		{
			bool useChangeLog = Util.HasChangeLog(entity);
			if (flag && !flag2)
			{
				return new CacheableEntityInstanceLink(entityInstance, methodInstance, namingContainer, parentEntityInstance, useChangeLog);
			}
			return new EntityInstanceLink(entityInstance, methodInstance, namingContainer, parentEntityInstance, useChangeLog);
		}
		case MethodInstanceType.Finder:
			if (flag && !flag2)
			{
				return new CacheableEntityInstanceLink(entityInstance, methodInstance, namingContainer, parentEntityInstance, useChangeLog: false);
			}
			return new EntityInstanceLink(entityInstance, methodInstance, namingContainer, parentEntityInstance, useChangeLog: false);
		default:
			return null;
		}
	}

	private IEntityInstanceEnumerator ExecuteFiltered(IFilterCollection filters)
	{
		return entity.FindFiltered(filters, methodInstance.Name, lobSystemInstance);
	}

	private IEntityInstanceEnumerator ExecuteIdEnumerator(IFilterCollection filters)
	{
		return entity.EnumerateIdentities(filters, lobSystemInstance);
	}

	private IEntityInstanceEnumerator ExecuteAssociated(IFilterCollection filters)
	{
		return parentEntityInstance.GetAssociatedInstances((IAssociation)methodInstance, filters);
	}
}
