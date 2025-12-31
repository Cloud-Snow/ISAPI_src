using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>The members of this namespace or class are reserved for internal use and are not intended to be used directly from your code.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentJobOverrideSettings
{
	private SPExportMethodType exportMethod;

	private DateTime exportChangeSinceDate = DateTime.MinValue;

	private bool testRun;

	private string sourceDatabaseSnapshotName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SPExportMethodType ExportMethod
	{
		get
		{
			return exportMethod;
		}
		set
		{
			exportMethod = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public DateTime ExportChangesSinceDate
	{
		get
		{
			return exportChangeSinceDate;
		}
		set
		{
			exportChangeSinceDate = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool TestRun
	{
		get
		{
			return testRun;
		}
		set
		{
			testRun = value;
		}
	}

	public string SourceDatabaseSnapshotName
	{
		get
		{
			return sourceDatabaseSnapshotName;
		}
		set
		{
			sourceDatabaseSnapshotName = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ContentDeploymentJobOverrideSettings()
	{
	}
}
