using System.ComponentModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.Entity", ServerTypeId = "{493fb354-e4a4-4577-b7f4-64bb868c128e}")]
public sealed class Entity : ClientObject
{
	[Remote]
	public long EstimatedInstanceCount
	{
		get
		{
			CheckUninitializedProperty("EstimatedInstanceCount");
			return (long)base.ObjectData.Properties["EstimatedInstanceCount"];
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public string Namespace
	{
		get
		{
			CheckUninitializedProperty("Namespace");
			return (string)base.ObjectData.Properties["Namespace"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Entity(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "EstimatedInstanceCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EstimatedInstanceCount"] = reader.ReadInt64();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Namespace":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Namespace"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public EntityIdentifierCollection GetIdentifiers()
	{
		ClientRuntimeContext context = base.Context;
		return new EntityIdentifierCollection(context, new ObjectPathMethod(context, base.Path, "GetIdentifiers", null));
	}

	[Remote]
	public ClientResult<int> GetIdentifierCount()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetIdentifierCount", null);
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public LobSystem GetLobSystem()
	{
		ClientRuntimeContext context = base.Context;
		return new LobSystem(context, new ObjectPathMethod(context, base.Path, "GetLobSystem", null));
	}

	[Remote]
	public EntityView GetCreatorView(string methodInstanceName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (methodInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("methodInstanceName");
			}
			if (methodInstanceName != null && methodInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("methodInstanceName");
			}
		}
		return new EntityView(context, new ObjectPathMethod(context, base.Path, "GetCreatorView", new object[1] { methodInstanceName }));
	}

	[Remote]
	public EntityView GetUpdaterView(string updaterName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (updaterName == null)
			{
				throw ClientUtility.CreateArgumentNullException("updaterName");
			}
			if (updaterName != null && updaterName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("updaterName");
			}
		}
		return new EntityView(context, new ObjectPathMethod(context, base.Path, "GetUpdaterView", new object[1] { updaterName }));
	}

	[Remote]
	public EntityView GetFinderView(string methodInstanceName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (methodInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("methodInstanceName");
			}
			if (methodInstanceName != null && methodInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("methodInstanceName");
			}
		}
		return new EntityView(context, new ObjectPathMethod(context, base.Path, "GetFinderView", new object[1] { methodInstanceName }));
	}

	[Remote]
	public EntityView GetSpecificFinderView(string specificFinderName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (specificFinderName == null)
			{
				throw ClientUtility.CreateArgumentNullException("specificFinderName");
			}
			if (specificFinderName != null && specificFinderName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("specificFinderName");
			}
		}
		return new EntityView(context, new ObjectPathMethod(context, base.Path, "GetSpecificFinderView", new object[1] { specificFinderName }));
	}

	[Remote]
	public EntityView GetDefaultSpecificFinderView()
	{
		ClientRuntimeContext context = base.Context;
		return new EntityView(context, new ObjectPathMethod(context, base.Path, "GetDefaultSpecificFinderView", null));
	}

	[Remote]
	public EntityInstance FindSpecificDefault(EntityIdentity identity, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (identity == null)
			{
				throw ClientUtility.CreateArgumentNullException("identity");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new EntityInstance(context, new ObjectPathMethod(context, base.Path, "FindSpecificDefault", new object[2] { identity, lobSystemInstance }));
	}

	[Remote]
	public EntityInstance FindSpecific(EntityIdentity identity, string specificFinderName, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (identity == null)
			{
				throw ClientUtility.CreateArgumentNullException("identity");
			}
			if (specificFinderName == null)
			{
				throw ClientUtility.CreateArgumentNullException("specificFinderName");
			}
			if (specificFinderName != null && specificFinderName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("specificFinderName");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new EntityInstance(context, new ObjectPathMethod(context, base.Path, "FindSpecific", new object[3] { identity, specificFinderName, lobSystemInstance }));
	}

	[Remote]
	public EntityInstance FindSpecificDefaultByBdcId(string bdcIdentity, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (bdcIdentity == null)
			{
				throw ClientUtility.CreateArgumentNullException("bdcIdentity");
			}
			if (bdcIdentity != null && bdcIdentity.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("bdcIdentity");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new EntityInstance(context, new ObjectPathMethod(context, base.Path, "FindSpecificDefaultByBdcId", new object[2] { bdcIdentity, lobSystemInstance }));
	}

	[Remote]
	public EntityInstance FindSpecificByBdcId(string bdcIdentity, string specificFinderName, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (bdcIdentity == null)
			{
				throw ClientUtility.CreateArgumentNullException("bdcIdentity");
			}
			if (bdcIdentity != null && bdcIdentity.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("bdcIdentity");
			}
			if (specificFinderName == null)
			{
				throw ClientUtility.CreateArgumentNullException("specificFinderName");
			}
			if (specificFinderName != null && specificFinderName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("specificFinderName");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new EntityInstance(context, new ObjectPathMethod(context, base.Path, "FindSpecificByBdcId", new object[3] { bdcIdentity, specificFinderName, lobSystemInstance }));
	}

	[Remote]
	public EntityInstanceCollection FindFiltered(FilterCollection filterList, string nameOfFinder, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (filterList == null)
			{
				throw ClientUtility.CreateArgumentNullException("filterList");
			}
			if (nameOfFinder == null)
			{
				throw ClientUtility.CreateArgumentNullException("nameOfFinder");
			}
			if (nameOfFinder != null && nameOfFinder.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("nameOfFinder");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new EntityInstanceCollection(context, new ObjectPathMethod(context, base.Path, "FindFiltered", new object[3] { filterList, nameOfFinder, lobSystemInstance }));
	}

	[Remote]
	public EntityInstanceCollection FindAssociated(EntityInstance entityInstance, string associationName, FilterCollection filterList, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (entityInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("entityInstance");
			}
			if (associationName == null)
			{
				throw ClientUtility.CreateArgumentNullException("associationName");
			}
			if (associationName != null && associationName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("associationName");
			}
			if (filterList == null)
			{
				throw ClientUtility.CreateArgumentNullException("filterList");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new EntityInstanceCollection(context, new ObjectPathMethod(context, base.Path, "FindAssociated", new object[4] { entityInstance, associationName, filterList, lobSystemInstance }));
	}

	[Remote]
	public FilterCollection GetFilters(string methodInstanceName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (methodInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("methodInstanceName");
			}
			if (methodInstanceName != null && methodInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("methodInstanceName");
			}
		}
		return new FilterCollection(context, new ObjectPathMethod(context, base.Path, "GetFilters", new object[1] { methodInstanceName }));
	}

	[Remote]
	public MethodExecutionResult Execute(string methodInstanceName, LobSystemInstance lobSystemInstance, object[] inputParams)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (methodInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("methodInstanceName");
			}
			if (methodInstanceName != null && methodInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("methodInstanceName");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new MethodExecutionResult(context, new ObjectPathMethod(context, base.Path, "Execute", new object[3] { methodInstanceName, lobSystemInstance, inputParams }));
	}

	[Remote]
	public EntityView GetAssociationView(string associationName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (associationName == null)
			{
				throw ClientUtility.CreateArgumentNullException("associationName");
			}
			if (associationName != null && associationName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("associationName");
			}
		}
		return new EntityView(context, new ObjectPathMethod(context, base.Path, "GetAssociationView", new object[1] { associationName }));
	}

	[Remote]
	public EntityIdentity Create(EntityFieldValueDictionary fieldValues, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (fieldValues == null)
			{
				throw ClientUtility.CreateArgumentNullException("fieldValues");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		EntityIdentity entityIdentity = new EntityIdentity(context, new ObjectPathMethod(context, base.Path, "Create", new object[2] { fieldValues, lobSystemInstance }));
		entityIdentity.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(entityIdentity.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, entityIdentity);
		context.AddQuery(objectIdentityQuery);
		return entityIdentity;
	}

	[Remote]
	public Subscription Subscribe(EntityEventType eventType, NotificationCallback notificationCallback, string onBehalfOfUser, string subscriberName, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (notificationCallback == null)
			{
				throw ClientUtility.CreateArgumentNullException("notificationCallback");
			}
			if (subscriberName == null)
			{
				throw ClientUtility.CreateArgumentNullException("subscriberName");
			}
			if (subscriberName != null && subscriberName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("subscriberName");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		return new Subscription(context, new ObjectPathMethod(context, base.Path, "Subscribe", new object[5] { eventType, notificationCallback, onBehalfOfUser, subscriberName, lobSystemInstance }));
	}

	[Remote]
	public void Unsubscribe(Subscription subscription, string onBehalfOfUser, string unsubscriberName, LobSystemInstance lobSystemInstance)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (subscription == null)
			{
				throw ClientUtility.CreateArgumentNullException("subscription");
			}
			if (unsubscriberName == null)
			{
				throw ClientUtility.CreateArgumentNullException("unsubscriberName");
			}
			if (unsubscriberName != null && unsubscriberName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("unsubscriberName");
			}
			if (lobSystemInstance == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstance");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "Unsubscribe", new object[4] { subscription, onBehalfOfUser, unsubscriberName, lobSystemInstance });
		context.AddQuery(query);
	}
}
