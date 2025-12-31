using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TermStore", ServerTypeId = "{9d8a8884-b1dc-4dbc-81c5-ddea8ad3184c}")]
public sealed class TermStore : ClientObject
{
	[Remote]
	public string ContentTypePublishingHub
	{
		get
		{
			CheckUninitializedProperty("ContentTypePublishingHub");
			return (string)base.ObjectData.Properties["ContentTypePublishingHub"];
		}
	}

	[Remote]
	public int DefaultLanguage
	{
		get
		{
			CheckUninitializedProperty("DefaultLanguage");
			return (int)base.ObjectData.Properties["DefaultLanguage"];
		}
		set
		{
			base.ObjectData.Properties["DefaultLanguage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultLanguage", value));
			}
		}
	}

	[Remote]
	public TermGroupCollection Groups
	{
		get
		{
			TermGroupCollection termGroupCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Groups", out var value))
			{
				termGroupCollection = (TermGroupCollection)value;
			}
			else
			{
				termGroupCollection = new TermGroupCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Groups"));
				base.ObjectData.ClientObjectProperties["Groups"] = termGroupCollection;
			}
			return termGroupCollection;
		}
	}

	[Remote]
	public TermSet HashTagsTermSet
	{
		get
		{
			TermSet termSet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("HashTagsTermSet", out var value))
			{
				termSet = (TermSet)value;
			}
			else
			{
				termSet = new TermSet(base.Context, new ObjectPathProperty(base.Context, base.Path, "HashTagsTermSet"));
				base.ObjectData.ClientObjectProperties["HashTagsTermSet"] = termSet;
			}
			return termSet;
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public bool IsOnline
	{
		get
		{
			CheckUninitializedProperty("IsOnline");
			return (bool)base.ObjectData.Properties["IsOnline"];
		}
	}

	[Remote]
	public TermSet KeywordsTermSet
	{
		get
		{
			TermSet termSet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("KeywordsTermSet", out var value))
			{
				termSet = (TermSet)value;
			}
			else
			{
				termSet = new TermSet(base.Context, new ObjectPathProperty(base.Context, base.Path, "KeywordsTermSet"));
				base.ObjectData.ClientObjectProperties["KeywordsTermSet"] = termSet;
			}
			return termSet;
		}
	}

	[Remote]
	public IEnumerable<int> Languages
	{
		get
		{
			CheckUninitializedProperty("Languages");
			return (IEnumerable<int>)base.ObjectData.Properties["Languages"];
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
	public TermSet OrphanedTermsTermSet
	{
		get
		{
			TermSet termSet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("OrphanedTermsTermSet", out var value))
			{
				termSet = (TermSet)value;
			}
			else
			{
				termSet = new TermSet(base.Context, new ObjectPathProperty(base.Context, base.Path, "OrphanedTermsTermSet"));
				base.ObjectData.ClientObjectProperties["OrphanedTermsTermSet"] = termSet;
			}
			return termSet;
		}
	}

	[Remote]
	public TermGroup SystemGroup
	{
		get
		{
			TermGroup termGroup;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SystemGroup", out var value))
			{
				termGroup = (TermGroup)value;
			}
			else
			{
				termGroup = new TermGroup(base.Context, new ObjectPathProperty(base.Context, base.Path, "SystemGroup"));
				base.ObjectData.ClientObjectProperties["SystemGroup"] = termGroup;
			}
			return termGroup;
		}
	}

	[Remote]
	public int WorkingLanguage
	{
		get
		{
			CheckUninitializedProperty("WorkingLanguage");
			return (int)base.ObjectData.Properties["WorkingLanguage"];
		}
		set
		{
			base.ObjectData.Properties["WorkingLanguage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WorkingLanguage", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TermStore(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ContentTypePublishingHub":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTypePublishingHub"] = reader.ReadString();
			break;
		case "DefaultLanguage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultLanguage"] = reader.ReadInt32();
			break;
		case "Groups":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Groups", Groups, reader);
			Groups.FromJson(reader);
			break;
		case "HashTagsTermSet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("HashTagsTermSet", HashTagsTermSet, reader);
			HashTagsTermSet.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "IsOnline":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsOnline"] = reader.ReadBoolean();
			break;
		case "KeywordsTermSet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("KeywordsTermSet", KeywordsTermSet, reader);
			KeywordsTermSet.FromJson(reader);
			break;
		case "Languages":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Languages"] = reader.ReadList<int>();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "OrphanedTermsTermSet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("OrphanedTermsTermSet", OrphanedTermsTermSet, reader);
			OrphanedTermsTermSet.FromJson(reader);
			break;
		case "SystemGroup":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SystemGroup", SystemGroup, reader);
			SystemGroup.FromJson(reader);
			break;
		case "WorkingLanguage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WorkingLanguage"] = reader.ReadInt32();
			break;
		}
		return flag;
	}

	[Remote]
	public void AddLanguage(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddLanguage", new object[1] { lcid });
		context.AddQuery(query);
	}

	[Remote]
	public void CommitAll()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "CommitAll", null);
		context.AddQuery(query);
	}

	[Remote]
	public TermGroup CreateGroup(string name, Guid groupId)
	{
		ClientRuntimeContext context = base.Context;
		TermGroup termGroup = new TermGroup(context, new ObjectPathMethod(context, base.Path, "CreateGroup", new object[2] { name, groupId }));
		termGroup.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(termGroup.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, termGroup);
		context.AddQuery(objectIdentityQuery);
		return termGroup;
	}

	[Remote]
	public void DeleteLanguage(int lcid)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteLanguage", new object[1] { lcid });
		context.AddQuery(query);
	}

	[Remote]
	public ChangedItemCollection GetChanges(ChangeInformation changeInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new ChangedItemCollection(context, new ObjectPathMethod(context, base.Path, "GetChanges", new object[1] { changeInformation }));
	}

	[Remote]
	public TermGroup GetGroup(Guid id)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TermGroup> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetGroup", out var value))
		{
			dictionary = (Dictionary<Guid, TermGroup>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TermGroup>();
			base.ObjectData.MethodReturnObjects["GetGroup"] = dictionary;
		}
		TermGroup value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(id, out value2))
		{
			return value2;
		}
		value2 = new TermGroup(context, new ObjectPathMethod(context, base.Path, "GetGroup", new object[1] { id }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[id] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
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
	public Term GetTermInTermSet(Guid termSetId, Guid termId)
	{
		ClientRuntimeContext context = base.Context;
		Term term = new Term(context, new ObjectPathMethod(context, base.Path, "GetTermInTermSet", new object[2] { termSetId, termId }));
		term.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(term.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, term);
		context.AddQuery(objectIdentityQuery);
		return term;
	}

	[Remote]
	public TermCollection GetTermsById(Guid[] termIds)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsById", new object[1] { termIds }));
	}

	[Remote]
	public TermCollection GetTerms(LabelMatchInformation labelMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTerms", new object[1] { labelMatchInformation }));
	}

	[Remote]
	public TermSetCollection GetTermSetsByName(string termSetName, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		return new TermSetCollection(context, new ObjectPathMethod(context, base.Path, "GetTermSetsByName", new object[2] { termSetName, lcid }));
	}

	[Remote]
	public TermCollection GetTermsWithCustomProperty(CustomPropertyMatchInformation customPropertyMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsWithCustomProperty", new object[1] { customPropertyMatchInformation }));
	}

	[Remote]
	public TermSet GetTermSet(Guid termSetId)
	{
		ClientRuntimeContext context = base.Context;
		Dictionary<Guid, TermSet> dictionary;
		if (base.ObjectData.MethodReturnObjects.TryGetValue("GetTermSet", out var value))
		{
			dictionary = (Dictionary<Guid, TermSet>)value;
		}
		else
		{
			dictionary = new Dictionary<Guid, TermSet>();
			base.ObjectData.MethodReturnObjects["GetTermSet"] = dictionary;
		}
		TermSet value2 = null;
		if (!context.DisableReturnValueCache && dictionary.TryGetValue(termSetId, out value2))
		{
			return value2;
		}
		value2 = new TermSet(context, new ObjectPathMethod(context, base.Path, "GetTermSet", new object[1] { termSetId }));
		if (!context.DisableReturnValueCache)
		{
			dictionary[termSetId] = value2;
		}
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(value2.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, value2);
		context.AddQuery(objectIdentityQuery);
		return value2;
	}

	[Remote]
	public TermSetCollection GetTermSetsByTermLabel(string[] requiredTermLabels, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		return new TermSetCollection(context, new ObjectPathMethod(context, base.Path, "GetTermSetsByTermLabel", new object[2] { requiredTermLabels, lcid }));
	}

	[Remote]
	public TermSetCollection GetTermSetsWithCustomProperty(CustomPropertyMatchInformation customPropertyMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermSetCollection(context, new ObjectPathMethod(context, base.Path, "GetTermSetsWithCustomProperty", new object[1] { customPropertyMatchInformation }));
	}

	[Remote]
	public void RollbackAll()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RollbackAll", null);
		context.AddQuery(query);
	}

	[Remote]
	public void UpdateCache()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateCache", null);
		context.AddQuery(query);
	}

	[Remote]
	public TermGroup GetSiteCollectionGroup(Site currentSite, bool createIfMissing)
	{
		ClientRuntimeContext context = base.Context;
		TermGroup termGroup = new TermGroup(context, new ObjectPathMethod(context, base.Path, "GetSiteCollectionGroup", new object[2] { currentSite, createIfMissing }));
		termGroup.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(termGroup.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, termGroup);
		context.AddQuery(objectIdentityQuery);
		return termGroup;
	}

	[Remote]
	public void UpdateUsedTermsOnSite(Site site)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateUsedTermsOnSite", new object[1] { site });
		context.AddQuery(query);
	}
}
