using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermSetItem", ServerTypeId = "{a99e4a8f-010b-4e56-9b29-b7bd6ec51263}")]
public class TermSetItem : TaxonomyItem
{
	[Remote]
	public IDictionary<string, string> CustomProperties
	{
		get
		{
			CheckUninitializedProperty("CustomProperties");
			return (IDictionary<string, string>)base.ObjectData.Properties["CustomProperties"];
		}
	}

	[Remote]
	public string CustomSortOrder
	{
		get
		{
			CheckUninitializedProperty("CustomSortOrder");
			return (string)base.ObjectData.Properties["CustomSortOrder"];
		}
		set
		{
			base.ObjectData.Properties["CustomSortOrder"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomSortOrder", value));
			}
		}
	}

	[Remote]
	public bool IsAvailableForTagging
	{
		get
		{
			CheckUninitializedProperty("IsAvailableForTagging");
			return (bool)base.ObjectData.Properties["IsAvailableForTagging"];
		}
		set
		{
			base.ObjectData.Properties["IsAvailableForTagging"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsAvailableForTagging", value));
			}
		}
	}

	[Remote]
	public string Owner
	{
		get
		{
			CheckUninitializedProperty("Owner");
			return (string)base.ObjectData.Properties["Owner"];
		}
		set
		{
			base.ObjectData.Properties["Owner"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Owner", value));
			}
		}
	}

	[Remote]
	public TermCollection Terms
	{
		get
		{
			TermCollection termCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Terms", out var value))
			{
				termCollection = (TermCollection)value;
			}
			else
			{
				termCollection = new TermCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Terms"));
				base.ObjectData.ClientObjectProperties["Terms"] = termCollection;
			}
			return termCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermSetItem(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CustomProperties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomProperties"] = reader.ReadDictionary<string>();
			break;
		case "CustomSortOrder":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CustomSortOrder"] = reader.ReadString();
			break;
		case "IsAvailableForTagging":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsAvailableForTagging"] = reader.ReadBoolean();
			break;
		case "Owner":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Owner"] = reader.ReadString();
			break;
		case "Terms":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Terms", Terms, reader);
			Terms.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public Term CreateTerm(string name, int lcid, Guid newTermId)
	{
		ClientRuntimeContext context = base.Context;
		Term term = new Term(context, new ObjectPathMethod(context, base.Path, "CreateTerm", new object[3] { name, lcid, newTermId }));
		term.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(term.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, term);
		context.AddQuery(objectIdentityQuery);
		return term;
	}

	[Remote]
	public TermCollection GetTerms(int pagingLimit)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTerms", new object[1] { pagingLimit }));
	}

	[Remote]
	public Term ReuseTerm(Term sourceTerm, bool reuseBranch)
	{
		ClientRuntimeContext context = base.Context;
		Term term = new Term(context, new ObjectPathMethod(context, base.Path, "ReuseTerm", new object[2] { sourceTerm, reuseBranch }));
		term.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(term.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, term);
		context.AddQuery(objectIdentityQuery);
		return term;
	}

	[Remote]
	public Term ReuseTermWithPinning(Term sourceTerm)
	{
		ClientRuntimeContext context = base.Context;
		Term term = new Term(context, new ObjectPathMethod(context, base.Path, "ReuseTermWithPinning", new object[1] { sourceTerm }));
		term.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(term.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, term);
		context.AddQuery(objectIdentityQuery);
		return term;
	}

	[Remote]
	public virtual void DeleteCustomProperty(string name)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteCustomProperty", new object[1] { name });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void DeleteAllCustomProperties()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAllCustomProperties", null);
		context.AddQuery(query);
	}

	[Remote]
	public virtual void SetCustomProperty(string name, string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetCustomProperty", new object[2] { name, value });
		context.AddQuery(query);
	}
}
