using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermGroup", ServerTypeId = "{65d76872-0b65-42de-8ebd-d76f6d3491c6}")]
public sealed class TermGroup : TaxonomyItem
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public bool IsSiteCollectionGroup
	{
		get
		{
			CheckUninitializedProperty("IsSiteCollectionGroup");
			return (bool)base.ObjectData.Properties["IsSiteCollectionGroup"];
		}
	}

	[Remote]
	public bool IsSystemGroup
	{
		get
		{
			CheckUninitializedProperty("IsSystemGroup");
			return (bool)base.ObjectData.Properties["IsSystemGroup"];
		}
	}

	[Remote]
	public TermSetCollection TermSets
	{
		get
		{
			TermSetCollection termSetCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TermSets", out var value))
			{
				termSetCollection = (TermSetCollection)value;
			}
			else
			{
				termSetCollection = new TermSetCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TermSets"));
				base.ObjectData.ClientObjectProperties["TermSets"] = termSetCollection;
			}
			return termSetCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermGroup(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "IsSiteCollectionGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSiteCollectionGroup"] = reader.ReadBoolean();
			break;
		case "IsSystemGroup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSystemGroup"] = reader.ReadBoolean();
			break;
		case "TermSets":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TermSets", TermSets, reader);
			TermSets.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public TermSet CreateTermSet(string name, Guid newTermSetId, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		TermSet termSet = new TermSet(context, new ObjectPathMethod(context, base.Path, "CreateTermSet", new object[3] { name, newTermSetId, lcid }));
		termSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(termSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, termSet);
		context.AddQuery(objectIdentityQuery);
		return termSet;
	}

	[Remote]
	public ClientResult<string> ExportObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExportObject", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ChangedItemCollection GetChanges(ChangeInformation changeInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new ChangedItemCollection(context, new ObjectPathMethod(context, base.Path, "GetChanges", new object[1] { changeInformation }));
	}

	[Remote]
	public TermSetCollection GetTermSetsWithCustomProperty(CustomPropertyMatchInformation customPropertyMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermSetCollection(context, new ObjectPathMethod(context, base.Path, "GetTermSetsWithCustomProperty", new object[1] { customPropertyMatchInformation }));
	}
}
