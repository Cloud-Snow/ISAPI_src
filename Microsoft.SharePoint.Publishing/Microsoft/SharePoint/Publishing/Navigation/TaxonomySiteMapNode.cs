using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Navigation;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class TaxonomySiteMapNode : SiteMapNode
{
	private NavigationTermSetItem termOrTermSet;

	public bool IsTermSet => termOrTermSet is NavigationTermSet;

	public NavigationTermSetItem NavigationTermSetItem => termOrTermSet;

	public NavigationTerm NavigationTerm => termOrTermSet as NavigationTerm;

	public NavigationTermSet NavigationTermSet
	{
		get
		{
			if (termOrTermSet is NavigationTerm navigationTerm)
			{
				return navigationTerm.TermSet;
			}
			return (NavigationTermSet)termOrTermSet;
		}
	}

	public override string Title
	{
		get
		{
			return termOrTermSet.Title.Value;
		}
		set
		{
			base.Title = value;
		}
	}

	public override string Description
	{
		get
		{
			NavigationTerm navigationTerm = NavigationTerm;
			if (navigationTerm != null)
			{
				return navigationTerm.HoverText ?? string.Empty;
			}
			return string.Empty;
		}
		set
		{
			base.Description = value;
		}
	}

	public override string Url
	{
		get
		{
			return termOrTermSet.GetResolvedDisplayUrl() ?? string.Empty;
		}
		set
		{
			base.Url = value;
		}
	}

	public override bool HasChildNodes => termOrTermSet.HasChildTerms;

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal TaxonomySiteMapNode(TaxonomySiteMapProvider provider, NavigationTermSetItem termOrTermSet)
		: base(provider, termOrTermSet.Id.ToString())
	{
		this.termOrTermSet = termOrTermSet;
		base.ReadOnly = true;
	}
}
