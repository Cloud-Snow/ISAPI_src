using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermSet", ServerTypeId = "{e26feb13-2940-4db9-a52b-12b160113a80}")]
public sealed class TermSet : TermSetItem
{
	[Remote]
	public string Contact
	{
		get
		{
			CheckUninitializedProperty("Contact");
			return (string)base.ObjectData.Properties["Contact"];
		}
		set
		{
			base.ObjectData.Properties["Contact"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Contact", value));
			}
		}
	}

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
	public TermGroup Group
	{
		get
		{
			TermGroup termGroup;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Group", out var value))
			{
				termGroup = (TermGroup)value;
			}
			else
			{
				termGroup = new TermGroup(base.Context, new ObjectPathProperty(base.Context, base.Path, "Group"));
				base.ObjectData.ClientObjectProperties["Group"] = termGroup;
			}
			return termGroup;
		}
	}

	[Remote]
	public bool IsOpenForTermCreation
	{
		get
		{
			CheckUninitializedProperty("IsOpenForTermCreation");
			return (bool)base.ObjectData.Properties["IsOpenForTermCreation"];
		}
		set
		{
			base.ObjectData.Properties["IsOpenForTermCreation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsOpenForTermCreation", value));
			}
		}
	}

	[Remote]
	public IEnumerable<string> Stakeholders
	{
		get
		{
			CheckUninitializedProperty("Stakeholders");
			return (IEnumerable<string>)base.ObjectData.Properties["Stakeholders"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermSet(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Contact":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Contact"] = reader.ReadString();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "Group":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Group", Group, reader);
			Group.FromJson(reader);
			break;
		case "IsOpenForTermCreation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsOpenForTermCreation"] = reader.ReadBoolean();
			break;
		case "Stakeholders":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Stakeholders"] = reader.ReadList<string>();
			break;
		}
		return flag;
	}

	[Remote]
	public void AddStakeholder(string stakeholderName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddStakeholder", new object[1] { stakeholderName });
		context.AddQuery(query);
	}

	[Remote]
	public TermSet Copy()
	{
		ClientRuntimeContext context = base.Context;
		TermSet termSet = new TermSet(context, new ObjectPathMethod(context, base.Path, "Copy", null));
		termSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(termSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, termSet);
		context.AddQuery(objectIdentityQuery);
		return termSet;
	}

	[Remote]
	public void DeleteStakeholder(string stakeholderName)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteStakeholder", new object[1] { stakeholderName });
		context.AddQuery(query);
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
	public TermCollection GetAllTerms()
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetAllTerms", null));
	}

	[Remote]
	public ChangedItemCollection GetChanges(ChangeInformation changeInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new ChangedItemCollection(context, new ObjectPathMethod(context, base.Path, "GetChanges", new object[1] { changeInformation }));
	}

	[Remote]
	public Term GetTerm(Guid termId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, Term> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetTerm", out var value))
		{
			dictionary = (Dictionary<Guid, Term>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, Term>();
			base.ObjectData.MethodReturnObjects["GetTerm"] = dictionary;
		}
		Term value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(termId, out value2))
		{
			return value2;
		}
		value2 = new Term(context, new ObjectPathMethod(context, base.Path, "GetTerm", new object[1] { termId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[termId] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public TermCollection GetTerms(LabelMatchInformation labelMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTerms", new object[1] { labelMatchInformation }));
	}

	[Remote]
	public TermCollection GetTermsWithCustomProperty(CustomPropertyMatchInformation customPropertyMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsWithCustomProperty", new object[1] { customPropertyMatchInformation }));
	}

	[Remote]
	public void Move(TermGroup targetGroup)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Move", new object[1] { targetGroup });
		context.AddQuery(query);
	}
}
