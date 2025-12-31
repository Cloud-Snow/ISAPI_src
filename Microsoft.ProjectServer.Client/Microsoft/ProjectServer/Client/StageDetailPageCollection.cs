using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StageDetailPageCollection", ServerTypeId = "{c33dca77-7bca-452a-a5fd-e2c1eb59204e}")]
public class StageDetailPageCollection : ClientObjectCollection<StageDetailPage>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public StageDetailPageCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public StageDetailPage GetById(string objectId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<string, StageDetailPage> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<string, StageDetailPage>)value;
		}
		else
		{
			dictionary = new Dictionary<string, StageDetailPage>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		StageDetailPage value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(objectId, out value2))
		{
			return value2;
		}
		value2 = new StageDetailPage(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { objectId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[objectId] = value2;
		}
		return value2;
	}

	[Remote]
	public StageDetailPage GetByGuid(Guid uid)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, StageDetailPage> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetByGuid", out var value))
		{
			dictionary = (Dictionary<Guid, StageDetailPage>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, StageDetailPage>();
			base.ObjectData.MethodReturnObjects["GetByGuid"] = dictionary;
		}
		StageDetailPage value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(uid, out value2))
		{
			return value2;
		}
		value2 = new StageDetailPage(context, new ObjectPathMethod(context, base.Path, "GetByGuid", new object[1] { uid }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[uid] = value2;
		}
		return value2;
	}

	[Remote]
	public StageDetailPage Add(StageDetailPageCreationInformation parameters)
	{
		ClientRuntimeContext context = base.Context;
		StageDetailPage stageDetailPage = new StageDetailPage(context, new ObjectPathMethod(context, base.Path, "Add", new object[1] { parameters }));
		stageDetailPage.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(stageDetailPage.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, stageDetailPage);
		context.AddQuery(objectIdentityQuery);
		AddChild(stageDetailPage);
		return stageDetailPage;
	}

	[Remote]
	public ClientResult<bool> Remove(StageDetailPage pdp)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Remove", new object[1] { pdp });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveChild(pdp);
		return clientResult;
	}
}
