using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.Term", ServerTypeId = "{5b8c81b7-7cd2-40dc-8525-5eca12a4eb73}")]
public sealed class Term : TermSetItem
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
	}

	[Remote]
	public bool IsDeprecated
	{
		get
		{
			CheckUninitializedProperty("IsDeprecated");
			return (bool)base.ObjectData.Properties["IsDeprecated"];
		}
	}

	[Remote]
	public bool IsKeyword
	{
		get
		{
			CheckUninitializedProperty("IsKeyword");
			return (bool)base.ObjectData.Properties["IsKeyword"];
		}
	}

	[Remote]
	public bool IsPinned
	{
		get
		{
			CheckUninitializedProperty("IsPinned");
			return (bool)base.ObjectData.Properties["IsPinned"];
		}
	}

	[Remote]
	public bool IsPinnedRoot
	{
		get
		{
			CheckUninitializedProperty("IsPinnedRoot");
			return (bool)base.ObjectData.Properties["IsPinnedRoot"];
		}
	}

	[Remote]
	public bool IsReused
	{
		get
		{
			CheckUninitializedProperty("IsReused");
			return (bool)base.ObjectData.Properties["IsReused"];
		}
	}

	[Remote]
	public bool IsRoot
	{
		get
		{
			CheckUninitializedProperty("IsRoot");
			return (bool)base.ObjectData.Properties["IsRoot"];
		}
	}

	[Remote]
	public bool IsSourceTerm
	{
		get
		{
			CheckUninitializedProperty("IsSourceTerm");
			return (bool)base.ObjectData.Properties["IsSourceTerm"];
		}
	}

	[Remote]
	public LabelCollection Labels
	{
		get
		{
			LabelCollection labelCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Labels", out var value))
			{
				labelCollection = (LabelCollection)value;
			}
			else
			{
				labelCollection = new LabelCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Labels"));
				base.ObjectData.ClientObjectProperties["Labels"] = labelCollection;
			}
			return labelCollection;
		}
	}

	[Remote]
	public IDictionary<string, string> LocalCustomProperties
	{
		get
		{
			CheckUninitializedProperty("LocalCustomProperties");
			return (IDictionary<string, string>)base.ObjectData.Properties["LocalCustomProperties"];
		}
	}

	[Remote]
	public IEnumerable<Guid> MergedTermIds
	{
		get
		{
			CheckUninitializedProperty("MergedTermIds");
			return (IEnumerable<Guid>)base.ObjectData.Properties["MergedTermIds"];
		}
	}

	[Remote]
	public Term Parent
	{
		get
		{
			Term term;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Parent", out var value))
			{
				term = (Term)value;
			}
			else
			{
				term = new Term(base.Context, new ObjectPathProperty(base.Context, base.Path, "Parent"));
				base.ObjectData.ClientObjectProperties["Parent"] = term;
			}
			return term;
		}
	}

	[Remote]
	public string PathOfTerm
	{
		get
		{
			CheckUninitializedProperty("PathOfTerm");
			return (string)base.ObjectData.Properties["PathOfTerm"];
		}
	}

	[Remote]
	public TermSet PinSourceTermSet
	{
		get
		{
			TermSet termSet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("PinSourceTermSet", out var value))
			{
				termSet = (TermSet)value;
			}
			else
			{
				termSet = new TermSet(base.Context, new ObjectPathProperty(base.Context, base.Path, "PinSourceTermSet"));
				base.ObjectData.ClientObjectProperties["PinSourceTermSet"] = termSet;
			}
			return termSet;
		}
	}

	[Remote]
	public TermCollection ReusedTerms
	{
		get
		{
			TermCollection termCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ReusedTerms", out var value))
			{
				termCollection = (TermCollection)value;
			}
			else
			{
				termCollection = new TermCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ReusedTerms"));
				base.ObjectData.ClientObjectProperties["ReusedTerms"] = termCollection;
			}
			return termCollection;
		}
	}

	[Remote]
	public Term SourceTerm
	{
		get
		{
			Term term;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SourceTerm", out var value))
			{
				term = (Term)value;
			}
			else
			{
				term = new Term(base.Context, new ObjectPathProperty(base.Context, base.Path, "SourceTerm"));
				base.ObjectData.ClientObjectProperties["SourceTerm"] = term;
			}
			return term;
		}
	}

	[Remote]
	public int TermsCount
	{
		get
		{
			CheckUninitializedProperty("TermsCount");
			return (int)base.ObjectData.Properties["TermsCount"];
		}
	}

	[Remote]
	public TermSet TermSet
	{
		get
		{
			TermSet termSet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TermSet", out var value))
			{
				termSet = (TermSet)value;
			}
			else
			{
				termSet = new TermSet(base.Context, new ObjectPathProperty(base.Context, base.Path, "TermSet"));
				base.ObjectData.ClientObjectProperties["TermSet"] = termSet;
			}
			return termSet;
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
	public Term(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsDeprecated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDeprecated"] = reader.ReadBoolean();
			break;
		case "IsKeyword":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsKeyword"] = reader.ReadBoolean();
			break;
		case "IsPinned":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPinned"] = reader.ReadBoolean();
			break;
		case "IsPinnedRoot":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsPinnedRoot"] = reader.ReadBoolean();
			break;
		case "IsReused":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsReused"] = reader.ReadBoolean();
			break;
		case "IsRoot":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsRoot"] = reader.ReadBoolean();
			break;
		case "IsSourceTerm":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsSourceTerm"] = reader.ReadBoolean();
			break;
		case "Labels":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Labels", Labels, reader);
			Labels.FromJson(reader);
			break;
		case "LocalCustomProperties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocalCustomProperties"] = reader.ReadDictionary<string>();
			break;
		case "MergedTermIds":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MergedTermIds"] = reader.ReadList<Guid>();
			break;
		case "Parent":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Parent", Parent, reader);
			Parent.FromJson(reader);
			break;
		case "PathOfTerm":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PathOfTerm"] = reader.ReadString();
			break;
		case "PinSourceTermSet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("PinSourceTermSet", PinSourceTermSet, reader);
			PinSourceTermSet.FromJson(reader);
			break;
		case "ReusedTerms":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ReusedTerms", ReusedTerms, reader);
			ReusedTerms.FromJson(reader);
			break;
		case "SourceTerm":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SourceTerm", SourceTerm, reader);
			SourceTerm.FromJson(reader);
			break;
		case "TermsCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermsCount"] = reader.ReadInt32();
			break;
		case "TermSet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TermSet", TermSet, reader);
			TermSet.FromJson(reader);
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
	public Term Copy(bool doCopyChildren)
	{
		ClientRuntimeContext context = base.Context;
		Term term = new Term(context, new ObjectPathMethod(context, base.Path, "Copy", new object[1] { doCopyChildren }));
		term.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(term.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, term);
		context.AddQuery(objectIdentityQuery);
		return term;
	}

	[Remote]
	public Label CreateLabel(string labelName, int lcid, bool isDefault)
	{
		ClientRuntimeContext context = base.Context;
		Label label = new Label(context, new ObjectPathMethod(context, base.Path, "CreateLabel", new object[3] { labelName, lcid, isDefault }));
		label.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(label.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, label);
		context.AddQuery(objectIdentityQuery);
		return label;
	}

	[Remote]
	public void DeleteLocalCustomProperty(string name)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteLocalCustomProperty", new object[1] { name });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteAllLocalCustomProperties()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAllLocalCustomProperties", null);
		context.AddQuery(query);
	}

	[Remote]
	public void Deprecate(bool doDeprecate)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Deprecate", new object[1] { doDeprecate });
		context.AddQuery(query);
	}

	[Remote]
	public LabelCollection GetAllLabels(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		return new LabelCollection(context, new ObjectPathMethod(context, base.Path, "GetAllLabels", new object[1] { lcid }));
	}

	[Remote]
	public ClientResult<string> GetDefaultLabel(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetDefaultLabel", new object[1] { lcid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetDescription(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetDescription", new object[1] { lcid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public Term Merge(Term termToMerge)
	{
		ClientRuntimeContext context = base.Context;
		Term term = new Term(context, new ObjectPathMethod(context, base.Path, "Merge", new object[1] { termToMerge }));
		term.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(term.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, term);
		context.AddQuery(objectIdentityQuery);
		return term;
	}

	[Remote]
	public void Move(TermSetItem newParent)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Move", new object[1] { newParent });
		context.AddQuery(query);
	}

	[Remote]
	public void ReassignSourceTerm(Term reusedTerm)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ReassignSourceTerm", new object[1] { reusedTerm });
		context.AddQuery(query);
	}

	[Remote]
	public void SetDescription(string description, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetDescription", new object[2] { description, lcid });
		context.AddQuery(query);
	}

	[Remote]
	public void SetLocalCustomProperty(string name, string value)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetLocalCustomProperty", new object[2] { name, value });
		context.AddQuery(query);
	}

	[Remote]
	public ClientResult<bool> GetIsDescendantOf(Term ancestorTerm)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetIsDescendantOf", new object[1] { ancestorTerm });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetPath(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetPath", new object[1] { lcid });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
