using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

internal abstract class ResourceStoreCommandBase : CommandBase, IDisposable
{
	public const string RESOURCE_SUFFIX = "FASTSearchResource";

	public const string GET_RESOURCE_COMMAND = "Get-FASTSearchResource";

	public const string ADD_RESOURCE_COMMAND = "Add-FASTSearchResource";

	public const string REMOVE_RESOURCE_COMMAND = "Remove-FASTSearchResource";

	private ResourceStorageContext privateContext;

	[Alias(new string[] { "ResourceURI" })]
	[Parameter(Mandatory = true, Position = 0)]
	[ValidateNotNullOrEmpty]
	public string Path { get; set; }

	protected ResourceStorageContext rsContext
	{
		get
		{
			if (privateContext == null)
			{
				privateContext = new ResourceStorageContext();
			}
			return privateContext;
		}
		set
		{
			privateContext = value;
		}
	}

	protected override void BeginProcessingInternal()
	{
	}

	protected override void EndProcessingInternal()
	{
	}

	protected override void StopProcessingInternal()
	{
	}

	private void PerformCleanup()
	{
		rsContext = null;
	}

	~ResourceStoreCommandBase()
	{
		PerformCleanup();
	}

	public new void Dispose()
	{
		base.Dispose();
		GC.SuppressFinalize(this);
	}
}
