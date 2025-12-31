using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.AppBdcCatalog", ServerTypeId = "{8d36b2b8-5b9a-49a8-892b-5e9539faf4e8}")]
public sealed class AppBdcCatalog : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppBdcCatalog(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Entity GetEntity(string @namespace, string name)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (@namespace == null)
			{
				throw ClientUtility.CreateArgumentNullException("namespace");
			}
			if (@namespace != null && @namespace.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("namespace");
			}
			if (name == null)
			{
				throw ClientUtility.CreateArgumentNullException("name");
			}
			if (name != null && name.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("name");
			}
		}
		return new Entity(context, new ObjectPathMethod(context, base.Path, "GetEntity", new object[2] { @namespace, name }));
	}

	[Remote]
	public ClientResult<string> GetLobSystemProperty(string lobSystemName, string propertyName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (lobSystemName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemName");
			}
			if (lobSystemName != null && lobSystemName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemName");
			}
			if (propertyName == null)
			{
				throw ClientUtility.CreateArgumentNullException("propertyName");
			}
			if (propertyName != null && propertyName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("propertyName");
			}
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetLobSystemProperty", new object[2] { lobSystemName, propertyName });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SetLobSystemProperty(string lobSystemName, string propertyName, string propertyValue)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (lobSystemName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemName");
			}
			if (lobSystemName != null && lobSystemName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemName");
			}
			if (propertyName == null)
			{
				throw ClientUtility.CreateArgumentNullException("propertyName");
			}
			if (propertyName != null && propertyName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("propertyName");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "SetLobSystemProperty", new object[3] { lobSystemName, propertyName, propertyValue });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> GetLobSystemInstanceProperty(string lobSystemName, string lobSystemInstanceName, string propertyName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (lobSystemName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemName");
			}
			if (lobSystemName != null && lobSystemName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemName");
			}
			if (lobSystemInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstanceName");
			}
			if (lobSystemInstanceName != null && lobSystemInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemInstanceName");
			}
			if (propertyName == null)
			{
				throw ClientUtility.CreateArgumentNullException("propertyName");
			}
			if (propertyName != null && propertyName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("propertyName");
			}
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetLobSystemInstanceProperty", new object[3] { lobSystemName, lobSystemInstanceName, propertyName });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SetLobSystemInstanceProperty(string lobSystemName, string lobSystemInstanceName, string propertyName, string propertyValue)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (lobSystemName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemName");
			}
			if (lobSystemName != null && lobSystemName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemName");
			}
			if (lobSystemInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstanceName");
			}
			if (lobSystemInstanceName != null && lobSystemInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemInstanceName");
			}
			if (propertyName == null)
			{
				throw ClientUtility.CreateArgumentNullException("propertyName");
			}
			if (propertyName != null && propertyName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("propertyName");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "SetLobSystemInstanceProperty", new object[4] { lobSystemName, lobSystemInstanceName, propertyName, propertyValue });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<string> GetConnectionId(string lobSystemName, string lobSystemInstanceName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (lobSystemName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemName");
			}
			if (lobSystemName != null && lobSystemName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemName");
			}
			if (lobSystemInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstanceName");
			}
			if (lobSystemInstanceName != null && lobSystemInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemInstanceName");
			}
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetConnectionId", new object[2] { lobSystemName, lobSystemInstanceName });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SetConnectionId(string lobSystemName, string lobSystemInstanceName, string connectionId)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (lobSystemName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemName");
			}
			if (lobSystemName != null && lobSystemName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemName");
			}
			if (lobSystemInstanceName == null)
			{
				throw ClientUtility.CreateArgumentNullException("lobSystemInstanceName");
			}
			if (lobSystemInstanceName != null && lobSystemInstanceName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("lobSystemInstanceName");
			}
			if (connectionId == null)
			{
				throw ClientUtility.CreateArgumentNullException("connectionId");
			}
			if (connectionId != null && connectionId.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("connectionId");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "SetConnectionId", new object[3] { lobSystemName, lobSystemInstanceName, connectionId });
		context.AddQuery(query);
	}

	[Remote]
	public ClientArrayResult<string> GetPermissibleConnections()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPermissibleConnections", null);
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}
}
