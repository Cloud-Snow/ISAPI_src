using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.NavigationTermProviderNameCollection", ServerTypeId = "{4c6cc6d4-aebf-4c8e-9575-bcbb7034aa92}")]
public sealed class NavigationTermProviderNameCollection : ClientObjectCollection<string>
{
	private void OnAdd(string fieldName)
	{
		base.Data.Add(fieldName);
	}

	private void OnClear()
	{
		List<object> data = base.Data;
		while (data.Count > 0)
		{
			data.RemoveAt(checked(data.Count - 1));
		}
	}

	private void OnRemove(string fieldName)
	{
		base.Data.Remove(fieldName);
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationTermProviderNameCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void Add(string item)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Add", new object[1] { item });
		context.AddQuery(query);
		OnAdd(item);
	}

	[Remote]
	public void Clear()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Clear", null);
		context.AddQuery(query);
		OnClear();
	}

	[Remote]
	public ClientResult<bool> Remove(string item)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { item });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		OnRemove(item);
		return clientResult;
	}
}
