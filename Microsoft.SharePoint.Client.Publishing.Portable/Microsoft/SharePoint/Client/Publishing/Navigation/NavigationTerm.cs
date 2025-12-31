using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client.Taxonomy;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.NavigationTerm", ServerTypeId = "{74b7367a-e303-43e8-891e-dac764c96e53}")]
public class NavigationTerm : NavigationTermSetItem
{
	[Remote]
	public string AssociatedFolderUrl
	{
		get
		{
			CheckUninitializedProperty("AssociatedFolderUrl");
			return (string)base.ObjectData.Properties["AssociatedFolderUrl"];
		}
		set
		{
			base.ObjectData.Properties["AssociatedFolderUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AssociatedFolderUrl", value));
			}
		}
	}

	[Remote]
	public CustomizableString CatalogTargetUrl
	{
		get
		{
			CustomizableString customizableString;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CatalogTargetUrl", out var value))
			{
				customizableString = (CustomizableString)value;
			}
			else
			{
				customizableString = new CustomizableString(base.Context, new ObjectPathProperty(base.Context, base.Path, "CatalogTargetUrl"));
				base.ObjectData.ClientObjectProperties["CatalogTargetUrl"] = customizableString;
			}
			return customizableString;
		}
	}

	[Remote]
	public string CategoryImageUrl
	{
		get
		{
			CheckUninitializedProperty("CategoryImageUrl");
			return (string)base.ObjectData.Properties["CategoryImageUrl"];
		}
		set
		{
			base.ObjectData.Properties["CategoryImageUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CategoryImageUrl", value));
			}
		}
	}

	[Remote]
	public NavigationTermProviderNameCollection ExcludedProviders
	{
		get
		{
			NavigationTermProviderNameCollection navigationTermProviderNameCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ExcludedProviders", out var value))
			{
				navigationTermProviderNameCollection = (NavigationTermProviderNameCollection)value;
			}
			else
			{
				navigationTermProviderNameCollection = new NavigationTermProviderNameCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ExcludedProviders"));
				base.ObjectData.ClientObjectProperties["ExcludedProviders"] = navigationTermProviderNameCollection;
			}
			return navigationTermProviderNameCollection;
		}
	}

	[Remote]
	public bool ExcludeFromCurrentNavigation
	{
		get
		{
			CheckUninitializedProperty("ExcludeFromCurrentNavigation");
			return (bool)base.ObjectData.Properties["ExcludeFromCurrentNavigation"];
		}
		set
		{
			base.ObjectData.Properties["ExcludeFromCurrentNavigation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExcludeFromCurrentNavigation", value));
			}
		}
	}

	[Remote]
	public bool ExcludeFromGlobalNavigation
	{
		get
		{
			CheckUninitializedProperty("ExcludeFromGlobalNavigation");
			return (bool)base.ObjectData.Properties["ExcludeFromGlobalNavigation"];
		}
		set
		{
			base.ObjectData.Properties["ExcludeFromGlobalNavigation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExcludeFromGlobalNavigation", value));
			}
		}
	}

	[Remote]
	public CustomizableString FriendlyUrlSegment
	{
		get
		{
			CustomizableString customizableString;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FriendlyUrlSegment", out var value))
			{
				customizableString = (CustomizableString)value;
			}
			else
			{
				customizableString = new CustomizableString(base.Context, new ObjectPathProperty(base.Context, base.Path, "FriendlyUrlSegment"));
				base.ObjectData.ClientObjectProperties["FriendlyUrlSegment"] = customizableString;
			}
			return customizableString;
		}
	}

	[Remote]
	public string HoverText
	{
		get
		{
			CheckUninitializedProperty("HoverText");
			return (string)base.ObjectData.Properties["HoverText"];
		}
		set
		{
			base.ObjectData.Properties["HoverText"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HoverText", value));
			}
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
	public NavigationTerm Parent
	{
		get
		{
			NavigationTerm navigationTerm;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Parent", out var value))
			{
				navigationTerm = (NavigationTerm)value;
			}
			else
			{
				navigationTerm = new NavigationTerm(base.Context, new ObjectPathProperty(base.Context, base.Path, "Parent"));
				base.ObjectData.ClientObjectProperties["Parent"] = navigationTerm;
			}
			return navigationTerm;
		}
	}

	[Remote]
	public string SimpleLinkUrl
	{
		get
		{
			CheckUninitializedProperty("SimpleLinkUrl");
			return (string)base.ObjectData.Properties["SimpleLinkUrl"];
		}
		set
		{
			base.ObjectData.Properties["SimpleLinkUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "SimpleLinkUrl", value));
			}
		}
	}

	[Remote]
	public CustomizableString TargetUrl
	{
		get
		{
			CustomizableString customizableString;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TargetUrl", out var value))
			{
				customizableString = (CustomizableString)value;
			}
			else
			{
				customizableString = new CustomizableString(base.Context, new ObjectPathProperty(base.Context, base.Path, "TargetUrl"));
				base.ObjectData.ClientObjectProperties["TargetUrl"] = customizableString;
			}
			return customizableString;
		}
	}

	[Remote]
	public NavigationTermSet TermSet
	{
		get
		{
			NavigationTermSet navigationTermSet;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TermSet", out var value))
			{
				navigationTermSet = (NavigationTermSet)value;
			}
			else
			{
				navigationTermSet = new NavigationTermSet(base.Context, new ObjectPathProperty(base.Context, base.Path, "TermSet"));
				base.ObjectData.ClientObjectProperties["TermSet"] = navigationTermSet;
			}
			return navigationTermSet;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NavigationTerm(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AssociatedFolderUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AssociatedFolderUrl"] = reader.ReadString();
			break;
		case "CatalogTargetUrl":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CatalogTargetUrl", CatalogTargetUrl, reader);
			CatalogTargetUrl.FromJson(reader);
			break;
		case "CategoryImageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CategoryImageUrl"] = reader.ReadString();
			break;
		case "ExcludedProviders":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ExcludedProviders", ExcludedProviders, reader);
			ExcludedProviders.FromJson(reader);
			break;
		case "ExcludeFromCurrentNavigation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExcludeFromCurrentNavigation"] = reader.ReadBoolean();
			break;
		case "ExcludeFromGlobalNavigation":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExcludeFromGlobalNavigation"] = reader.ReadBoolean();
			break;
		case "FriendlyUrlSegment":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FriendlyUrlSegment", FriendlyUrlSegment, reader);
			FriendlyUrlSegment.FromJson(reader);
			break;
		case "HoverText":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HoverText"] = reader.ReadString();
			break;
		case "IsDeprecated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDeprecated"] = reader.ReadBoolean();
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
		case "Parent":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Parent", Parent, reader);
			Parent.FromJson(reader);
			break;
		case "SimpleLinkUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["SimpleLinkUrl"] = reader.ReadString();
			break;
		case "TargetUrl":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TargetUrl", TargetUrl, reader);
			TargetUrl.FromJson(reader);
			break;
		case "TermSet":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TermSet", TermSet, reader);
			TermSet.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public static NavigationTerm GetAsResolvedByWeb(ClientRuntimeContext context, Term term, Web web, string siteMapProviderName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		NavigationTerm navigationTerm = new NavigationTerm(context, new ObjectPathStaticMethod(context, "{74b7367a-e303-43e8-891e-dac764c96e53}", "GetAsResolvedByWeb", new object[3] { term, web, siteMapProviderName }));
		navigationTerm.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTerm.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTerm);
		context.AddQuery(objectIdentityQuery);
		return navigationTerm;
	}

	[Remote]
	public static NavigationTerm GetAsResolvedByView(ClientRuntimeContext context, Term term, NavigationTermSetView view)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		NavigationTerm navigationTerm = new NavigationTerm(context, new ObjectPathStaticMethod(context, "{74b7367a-e303-43e8-891e-dac764c96e53}", "GetAsResolvedByView", new object[2] { term, view }));
		navigationTerm.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTerm.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTerm);
		context.AddQuery(objectIdentityQuery);
		return navigationTerm;
	}

	[Remote]
	public NavigationTerm GetAsEditable(TaxonomySession taxonomySession)
	{
		ClientRuntimeContext context = base.Context;
		NavigationTerm navigationTerm = new NavigationTerm(context, new ObjectPathMethod(context, base.Path, "GetAsEditable", new object[1] { taxonomySession }));
		navigationTerm.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTerm.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTerm);
		context.AddQuery(objectIdentityQuery);
		return navigationTerm;
	}

	[Remote]
	public virtual NavigationTerm GetWithNewView(NavigationTermSetView newView)
	{
		ClientRuntimeContext context = base.Context;
		NavigationTerm navigationTerm = new NavigationTerm(context, new ObjectPathMethod(context, base.Path, "GetWithNewView", new object[1] { newView }));
		navigationTerm.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTerm.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTerm);
		context.AddQuery(objectIdentityQuery);
		return navigationTerm;
	}

	[Remote]
	public ClientResult<string> GetResolvedTargetUrl(string browserQueryString, string[] remainingUrlSegments)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetResolvedTargetUrl", new object[2] { browserQueryString, remainingUrlSegments });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<string> GetResolvedTargetUrlWithoutQuery()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetResolvedTargetUrlWithoutQuery", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetResolvedAssociatedFolderUrl()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetResolvedAssociatedFolderUrl", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual ClientResult<string> GetWebRelativeFriendlyUrl()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetWebRelativeFriendlyUrl", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public NavigationTermCollection GetAllParentTerms()
	{
		ClientRuntimeContext context = base.Context;
		return new NavigationTermCollection(context, new ObjectPathMethod(context, base.Path, "GetAllParentTerms", null));
	}

	[Remote]
	public virtual Term GetTaxonomyTerm()
	{
		//IL_001a: Unknown result type (might be due to invalid IL or missing references)
		//IL_0020: Expected O, but got Unknown
		ClientRuntimeContext context = base.Context;
		Term val = new Term(context, (ObjectPath)new ObjectPathMethod(context, base.Path, "GetTaxonomyTerm", null));
		((ClientObject)(object)val).Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(((ClientObject)(object)val).Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, val);
		context.AddQuery(objectIdentityQuery);
		return val;
	}

	[Remote]
	public virtual void Move(NavigationTermSetItem newParent)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Move", new object[1] { newParent });
		context.AddQuery(query);
	}

	[Remote]
	public virtual void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
	}
}
