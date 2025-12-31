using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Uniquely identifies the top-level (root) of a directory tree.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class DirectoryServiceNamingContext
{
	private string distinguishedName;

	private string domain;

	private bool isDomain;

	private Guid objectId;

	private bool isConfigurationNamingContext;

	private List<string> containersIncluded = new List<string>();

	private List<string> containersExcluded = new List<string>();

	private List<string> preferredDomainControllers = new List<string>();

	private bool useOnlyPreferredDomainControllers;

	/// <summary>Gets the name that uniquely identifies the naming context.</summary>
	public string DistinguishedName => distinguishedName;

	/// <summary>Gets the domain name of the naming context.</summary>
	public string DomainName => domain;

	/// <summary>Gets a Boolean value indicating whether the naming context is a domain.</summary>
	public bool IsDomain => isDomain;

	/// <summary>Gets the GUID that uniquely identifies the naming context.</summary>
	public Guid ObjectId => objectId;

	public bool IsConfigurationNamingContext => isConfigurationNamingContext;

	/// <summary>Gets a list of included directory containers.</summary>
	public List<string> ContainersIncluded
	{
		get
		{
			return new List<string>(containersIncluded);
		}
		internal set
		{
			containersIncluded = value;
		}
	}

	/// <summary>Gets a list of excluded directory containers.</summary>
	public List<string> ContainersExcluded
	{
		get
		{
			return new List<string>(containersExcluded);
		}
		internal set
		{
			containersExcluded = value;
		}
	}

	public List<string> PreferredDomainControllers => new List<string>(preferredDomainControllers);

	public bool UseOnlyPreferredDomainControllers => useOnlyPreferredDomainControllers;

	public DirectoryServiceNamingContext(string distinguishedName, string domainName, bool isDomain, Guid objectId, List<string> containersIncluded, List<string> containersExcluded, List<string> preferredDomainControllers, bool useOnlyPreferredDomainControllers, bool isConfigurationNamingContext)
		: this(distinguishedName, domainName, isDomain, objectId, containersIncluded, containersExcluded, preferredDomainControllers, useOnlyPreferredDomainControllers)
	{
		this.isConfigurationNamingContext = isConfigurationNamingContext;
	}

	public DirectoryServiceNamingContext(string distinguishedName, string domainName, bool isDomain, Guid objectId, List<string> containersIncluded, List<string> containersExcluded, List<string> preferredDomainControllers, bool useOnlyPreferredDomainControllers)
	{
		this.distinguishedName = distinguishedName;
		domain = domainName;
		this.isDomain = isDomain;
		this.objectId = objectId;
		if (containersIncluded != null)
		{
			this.containersIncluded = containersIncluded;
		}
		if (containersExcluded != null)
		{
			this.containersExcluded = containersExcluded;
		}
		if (preferredDomainControllers != null)
		{
			this.preferredDomainControllers = preferredDomainControllers;
		}
		this.useOnlyPreferredDomainControllers = useOnlyPreferredDomainControllers;
	}

	internal void RemovePreferredDomainControllers()
	{
		preferredDomainControllers.Clear();
		useOnlyPreferredDomainControllers = false;
	}
}
