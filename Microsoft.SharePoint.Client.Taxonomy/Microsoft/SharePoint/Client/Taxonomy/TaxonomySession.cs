using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Taxonomy;

[ScriptType("SP.Taxonomy.TaxonomySession", ServerTypeId = "{981cbc68-9edc-4f8d-872f-71146fcbb84f}")]
public sealed class TaxonomySession : ClientObject
{
	[Remote]
	public string[] OfflineTermStoreNames
	{
		get
		{
			CheckUninitializedProperty("OfflineTermStoreNames");
			return (string[])base.ObjectData.Properties["OfflineTermStoreNames"];
		}
	}

	[Remote]
	public TermStoreCollection TermStores
	{
		get
		{
			TermStoreCollection termStoreCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TermStores", out var value))
			{
				termStoreCollection = (TermStoreCollection)value;
			}
			else
			{
				termStoreCollection = new TermStoreCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TermStores"));
				base.ObjectData.ClientObjectProperties["TermStores"] = termStoreCollection;
			}
			return termStoreCollection;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaxonomySession(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "OfflineTermStoreNames":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OfflineTermStoreNames"] = reader.ReadStringArray();
			break;
		case "TermStores":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TermStores", TermStores, reader);
			TermStores.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public static TaxonomySession GetTaxonomySession(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		TaxonomySession taxonomySession = new TaxonomySession(context, new ObjectPathStaticMethod(context, "{981cbc68-9edc-4f8d-872f-71146fcbb84f}", "GetTaxonomySession", null));
		taxonomySession.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(taxonomySession.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, taxonomySession);
		context.AddQuery(objectIdentityQuery);
		return taxonomySession;
	}

	[Remote]
	public TermCollection GetTerms(LabelMatchInformation labelMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTerms", new object[1] { labelMatchInformation }));
	}

	[Remote]
	public void UpdateCache()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "UpdateCache", null);
		context.AddQuery(query);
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
	public TermCollection GetTermsById(Guid[] termIds)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsById", new object[1] { termIds }));
	}

	[Remote]
	public TermCollection GetTermsInDefaultLanguage(string termLabel, bool defaultLabelOnly, StringMatchOption stringMatchOption, int resultCollectionSize, bool trimUnavailable, bool trimDeprecated)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsInDefaultLanguage", new object[6] { termLabel, defaultLabelOnly, stringMatchOption, resultCollectionSize, trimUnavailable, trimDeprecated }));
	}

	[Remote]
	public TermCollection GetTermsInWorkingLocale(string termLabel, bool defaultLabelOnly, StringMatchOption stringMatchOption, int resultCollectionSize, bool trimUnavailable, bool trimDeprecated)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsInWorkingLocale", new object[6] { termLabel, defaultLabelOnly, stringMatchOption, resultCollectionSize, trimUnavailable, trimDeprecated }));
	}

	[Remote]
	public TermCollection GetTermsWithCustomProperty(CustomPropertyMatchInformation customPropertyMatchInformation)
	{
		ClientRuntimeContext context = base.Context;
		return new TermCollection(context, new ObjectPathMethod(context, base.Path, "GetTermsWithCustomProperty", new object[1] { customPropertyMatchInformation }));
	}

	[Remote]
	public TermSetCollection GetTermSetsByName(string termSetName, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		return new TermSetCollection(context, new ObjectPathMethod(context, base.Path, "GetTermSetsByName", new object[2] { termSetName, lcid }));
	}

	[Remote]
	public TermSetCollection GetTermSetsByTermLabel(string[] requiredTermLabels, int lcid)
	{
		ClientRuntimeContext context = base.Context;
		return new TermSetCollection(context, new ObjectPathMethod(context, base.Path, "GetTermSetsByTermLabel", new object[2] { requiredTermLabels, lcid }));
	}

	[Remote]
	public TermStore GetDefaultKeywordsTermStore()
	{
		ClientRuntimeContext context = base.Context;
		TermStore termStore = new TermStore(context, new ObjectPathMethod(context, base.Path, "GetDefaultKeywordsTermStore", null));
		termStore.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(termStore.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, termStore);
		context.AddQuery(objectIdentityQuery);
		return termStore;
	}

	[Remote]
	public TermStore GetDefaultSiteCollectionTermStore()
	{
		ClientRuntimeContext context = base.Context;
		TermStore termStore = new TermStore(context, new ObjectPathMethod(context, base.Path, "GetDefaultSiteCollectionTermStore", null));
		termStore.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(termStore.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, termStore);
		context.AddQuery(objectIdentityQuery);
		return termStore;
	}
}
