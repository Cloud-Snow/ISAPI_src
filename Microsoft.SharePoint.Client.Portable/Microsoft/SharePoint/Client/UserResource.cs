using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.UserResource", ServerTypeId = "{2b2affeb-3ccd-4996-9864-211c960e647c}")]
public sealed class UserResource : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserResource(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<string> GetValueForUICulture(string cultureName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (cultureName == null)
			{
				throw ClientUtility.CreateArgumentNullException("cultureName");
			}
			if (cultureName != null && cultureName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("cultureName");
			}
		}
		Dictionary<string, ClientResult<string>> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetValueForUICulture", out var value))
		{
			dictionary = (Dictionary<string, ClientResult<string>>)value;
		}
		else
		{
			dictionary = new Dictionary<string, ClientResult<string>>();
			base.ObjectData.MethodReturnObjects["GetValueForUICulture"] = dictionary;
		}
		ClientResult<string> value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(cultureName, out value2))
		{
			return value2;
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetValueForUICulture", new object[1] { cultureName });
		context.AddQuery(clientAction);
		value2 = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, value2);
		if (!context.DisableReturnValueCache)
		{
			dictionary[cultureName] = value2;
		}
		return value2;
	}

	[Remote]
	public void SetValueForUICulture(string cultureName, string value)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient)
		{
			if (cultureName == null)
			{
				throw ClientUtility.CreateArgumentNullException("cultureName");
			}
			if (cultureName != null && cultureName.Length == 0)
			{
				throw ClientUtility.CreateArgumentException("cultureName");
			}
		}
		ClientAction query = new ClientActionInvokeMethod(this, "SetValueForUICulture", new object[2] { cultureName, value });
		context.AddQuery(query);
	}
}
