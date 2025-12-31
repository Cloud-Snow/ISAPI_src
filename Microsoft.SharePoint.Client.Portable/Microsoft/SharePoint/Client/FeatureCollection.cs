using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FeatureCollection", ServerTypeId = "{8b9c0015-193d-4062-8e98-8d23c303eedd}")]
public sealed class FeatureCollection : ClientObjectCollection<Feature>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public FeatureCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public Feature GetById(Guid featureId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Feature> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetById", out var value))
		{
			dictionary = (Dictionary<Guid, Feature>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Feature>();
			base.ObjectData.MethodReturnObjects["GetById"] = dictionary;
		}
		Feature value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(featureId, out value2))
		{
			return value2;
		}
		value2 = new Feature(context, new ObjectPathMethod(context, base.Path, "GetById", new object[1] { featureId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[featureId] = value2;
		}
		return value2;
	}

	[Remote]
	public Feature Add(Guid featureId, bool force, FeatureDefinitionScope featdefScope)
	{
		ClientRuntimeContext context = base.Context;
		Feature feature = new Feature(context, new ObjectPathMethod(context, base.Path, "Add", new object[3] { featureId, force, featdefScope }));
		feature.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(feature.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, feature);
		context.AddQuery(objectIdentityQuery);
		AddChild(feature);
		return feature;
	}

	[Remote]
	public void Remove(Guid featureId, bool force)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Remove", new object[2] { featureId, force });
		context.AddQuery(query);
	}
}
