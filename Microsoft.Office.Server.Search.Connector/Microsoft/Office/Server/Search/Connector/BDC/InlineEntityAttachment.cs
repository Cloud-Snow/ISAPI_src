using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal class InlineEntityAttachment : IAttachment
{
	private Identity entityInstanceId;

	private IEntity entity;

	private ILobSystemInstance lobSystemInstance;

	private INamingContainer namingContainer;

	private IEntityInstance entityInstance;

	private IMethodInstance methodInstance;

	internal string EntityInstanceId => entityInstanceId.Serialize();

	internal string EntityName => entity.Name;

	internal string EntityNamespace => entity.Namespace;

	internal InlineEntityAttachment(ITypeDescriptor rootTypeDescriptor, object rootValue, IEntity attachmentEntity, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("rootTypeDescriptor", rootTypeDescriptor);
		Util.EnsureNotNull("rootValue", rootValue);
		Util.EnsureNotNull("attachmentEntity", attachmentEntity);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.lobSystemInstance = lobSystemInstance;
		entity = attachmentEntity;
		object[] array = new object[attachmentEntity.GetIdentifierCount()];
		HarvestIds(attachmentEntity, rootTypeDescriptor, rootValue, array);
		entityInstanceId = new Identity(array);
		entityInstance = null;
		methodInstance = null;
	}

	internal InlineEntityAttachment(SerializedAttachment attachment, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("attachment", attachment);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		Util.EnsureNotNull("namingContainer", namingContainer);
		this.lobSystemInstance = lobSystemInstance;
		this.namingContainer = namingContainer;
		entity = this.lobSystemInstance.GetEntities()[attachment.EntityNamespace][attachment.EntityName];
		entityInstanceId = Identity.Deserialize(attachment.EntityInstanceId);
		entityInstance = null;
		methodInstance = null;
	}

	internal InlineEntityAttachment(Identity entityInstanceId, IEntity attachmentEntity, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("entityInstanceId", entityInstanceId);
		Util.EnsureNotNull("attachmentEntity", attachmentEntity);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.lobSystemInstance = lobSystemInstance;
		entity = attachmentEntity;
		this.entityInstanceId = entityInstanceId;
		entityInstance = null;
		methodInstance = null;
	}

	internal InlineEntityAttachment(IEntityInstance entityInstance, IMethodInstance methodInstance, IEntity attachmentEntity, ILobSystemInstance lobSystemInstance, INamingContainer namingContainer)
	{
		Util.EnsureNotNull("entityInstanceId", entityInstanceId);
		Util.EnsureNotNull("attachmentEntity", attachmentEntity);
		Util.EnsureNotNull("namingContainer", namingContainer);
		Util.EnsureNotNull("lobSystemInstance", lobSystemInstance);
		this.namingContainer = namingContainer;
		this.lobSystemInstance = lobSystemInstance;
		entity = attachmentEntity;
		this.entityInstance = entityInstance;
		entityInstanceId = entityInstance.GetIdentity();
		this.methodInstance = methodInstance;
	}

	public IDocument Open()
	{
		if (entityInstance == null)
		{
			return new Document(entityInstanceId, entity, lobSystemInstance, namingContainer);
		}
		return new Document(entityInstanceId, entity, lobSystemInstance, namingContainer, new EntityInstanceContent(entityInstance, methodInstance, namingContainer));
	}

	private static void HarvestIds(IEntity entity, ITypeDescriptor rootTypeDescriptor, object rootValue, object[] ids)
	{
		IParameter parameter = rootTypeDescriptor.GetParameter();
		if (rootTypeDescriptor.IsCollection || rootValue == null)
		{
			return;
		}
		if (rootTypeDescriptor.IsIdentifierSet)
		{
			IIdentifier identifier = rootTypeDescriptor.GetIdentifier();
			IEntity entity2 = identifier.GetEntity();
			if (Util.CompareEntity(entity, entity2))
			{
				ids[identifier.OrdinalNumber] = rootValue;
			}
		}
		else
		{
			if (!rootTypeDescriptor.ContainsIdentifier)
			{
				return;
			}
			foreach (ITypeDescriptor childTypeDescriptor in rootTypeDescriptor.GetChildTypeDescriptors())
			{
				object rootValue2 = parameter.TypeReflector.Get(childTypeDescriptor, rootTypeDescriptor, rootValue);
				HarvestIds(entity, childTypeDescriptor, rootValue2, ids);
			}
		}
	}
}
