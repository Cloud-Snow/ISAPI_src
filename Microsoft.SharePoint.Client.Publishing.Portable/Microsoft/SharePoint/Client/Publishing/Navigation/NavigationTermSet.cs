using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client.Taxonomy;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.NavigationTermSet", ServerTypeId = "{5ed5ae4c-8e92-4e56-af6e-d349611614d8}")]
public class NavigationTermSet : NavigationTermSetItem
{
	[Remote]
	public bool IsNavigationTermSet
	{
		get
		{
			CheckUninitializedProperty("IsNavigationTermSet");
			return (bool)base.ObjectData.Properties["IsNavigationTermSet"];
		}
		set
		{
			base.ObjectData.Properties["IsNavigationTermSet"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsNavigationTermSet", value));
			}
		}
	}

	[Remote]
	public int Lcid
	{
		get
		{
			CheckUninitializedProperty("Lcid");
			return (int)base.ObjectData.Properties["Lcid"];
		}
	}

	[Remote]
	public bool LoadedFromPersistedData
	{
		get
		{
			CheckUninitializedProperty("LoadedFromPersistedData");
			return (bool)base.ObjectData.Properties["LoadedFromPersistedData"];
		}
	}

	[Remote]
	public Guid TermGroupId
	{
		get
		{
			CheckUninitializedProperty("TermGroupId");
			return (Guid)base.ObjectData.Properties["TermGroupId"];
		}
	}

	[Remote]
	public Guid TermStoreId
	{
		get
		{
			CheckUninitializedProperty("TermStoreId");
			return (Guid)base.ObjectData.Properties["TermStoreId"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationTermSet(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsNavigationTermSet":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsNavigationTermSet"] = reader.ReadBoolean();
			break;
		case "Lcid":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Lcid"] = reader.ReadInt32();
			break;
		case "LoadedFromPersistedData":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LoadedFromPersistedData"] = reader.ReadBoolean();
			break;
		case "TermGroupId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermGroupId"] = reader.ReadGuid();
			break;
		case "TermStoreId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TermStoreId"] = reader.ReadGuid();
			break;
		}
		return flag;
	}

	[Remote]
	public static NavigationTermSet GetAsResolvedByWeb(ClientRuntimeContext context, TermSet termSet, Web web, string siteMapProviderName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		NavigationTermSet navigationTermSet = new NavigationTermSet(context, new ObjectPathStaticMethod(context, "{5ed5ae4c-8e92-4e56-af6e-d349611614d8}", "GetAsResolvedByWeb", new object[3] { termSet, web, siteMapProviderName }));
		navigationTermSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTermSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTermSet);
		context.AddQuery(objectIdentityQuery);
		return navigationTermSet;
	}

	[Remote]
	public static NavigationTermSet GetAsResolvedByView(ClientRuntimeContext context, TermSet termSet, NavigationTermSetView view)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		NavigationTermSet navigationTermSet = new NavigationTermSet(context, new ObjectPathStaticMethod(context, "{5ed5ae4c-8e92-4e56-af6e-d349611614d8}", "GetAsResolvedByView", new object[2] { termSet, view }));
		navigationTermSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTermSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTermSet);
		context.AddQuery(objectIdentityQuery);
		return navigationTermSet;
	}

	[Remote]
	public NavigationTermSet GetAsEditable(TaxonomySession taxonomySession)
	{
		ClientRuntimeContext context = base.Context;
		NavigationTermSet navigationTermSet = new NavigationTermSet(context, new ObjectPathMethod(context, base.Path, "GetAsEditable", new object[1] { taxonomySession }));
		navigationTermSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTermSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTermSet);
		context.AddQuery(objectIdentityQuery);
		return navigationTermSet;
	}

	[Remote]
	public virtual NavigationTermSet GetWithNewView(NavigationTermSetView newView)
	{
		ClientRuntimeContext context = base.Context;
		NavigationTermSet navigationTermSet = new NavigationTermSet(context, new ObjectPathMethod(context, base.Path, "GetWithNewView", new object[1] { newView }));
		navigationTermSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTermSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTermSet);
		context.AddQuery(objectIdentityQuery);
		return navigationTermSet;
	}

	[Remote]
	public virtual TermSet GetTaxonomyTermSet()
	{
		//IL_001a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0020: Expected O, but got Unknown
		ClientRuntimeContext context = base.Context;
		TermSet val = new TermSet(context, (ObjectPath)new ObjectPathMethod(context, base.Path, "GetTaxonomyTermSet", null));
		((ClientObject)(object)val).Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(((ClientObject)(object)val).Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, val);
		context.AddQuery(objectIdentityQuery);
		return val;
	}

	[Remote]
	public NavigationTermCollection GetAllTerms()
	{
		ClientRuntimeContext context = base.Context;
		return new NavigationTermCollection(context, new ObjectPathMethod(context, base.Path, "GetAllTerms", null));
	}

	[Remote]
	public NavigationTerm FindTermForUrl(string url)
	{
		ClientRuntimeContext context = base.Context;
		NavigationTerm navigationTerm = new NavigationTerm(context, new ObjectPathMethod(context, base.Path, "FindTermForUrl", new object[1] { url }));
		navigationTerm.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTerm.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTerm);
		context.AddQuery(objectIdentityQuery);
		return navigationTerm;
	}
}
