using System.Security.Permissions;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Contains information about a specific version of a Content By Query Web Part.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CbqQueryVersionInfo
{
	private CrossListQueryInfo versionCrossListQueryInfo;

	private bool webAndBelow;

	private string feedTitle;

	private string feedDescription;

	private ContentByQueryWebPart.ProcessData processDataDelegate;

	private bool useCopyUtil;

	private string dataColumnRenames;

	private string dataMappings;

	/// <summary>Gets or sets the value of an object that represents data about how to perform a cross list query with audience targeting. </summary>
	/// <returns>An object that represents data about how to perform a cross list query with audience targeting.</returns>
	public CrossListQueryInfo VersionCrossListQueryInfo
	{
		get
		{
			return versionCrossListQueryInfo;
		}
		set
		{
			versionCrossListQueryInfo = value;
		}
	}

	/// <summary>Gets or sets a value that specifies whether to return data from the current Web site and its child sites.</summary>
	/// <returns>True to return the data from the current Web site and its child sites; otherwise, False.</returns>
	public bool WebAndBelow
	{
		get
		{
			return webAndBelow;
		}
		set
		{
			webAndBelow = value;
		}
	}

	/// <summary>Gets or sets the title of this Content By Query Web Part version information feed.</summary>
	/// <returns>A string value that represents the title of the Content By Query Web Part version information feed.</returns>
	public string FeedTitle
	{
		get
		{
			return feedTitle;
		}
		set
		{
			feedTitle = value;
		}
	}

	/// <summary>Gets or sets a string value that describes the Content By Query Web Part version information feed.</summary>
	/// <returns>A string value that describes the Content By Query Web Part version information feed.</returns>
	public string FeedDescription
	{
		get
		{
			return feedDescription;
		}
		set
		{
			feedDescription = value;
		}
	}

	/// <summary>Gets or sets the Delegate called to process data before it is sent to the XSL transform.</summary>
	public ContentByQueryWebPart.ProcessData ProcessDataDelegate
	{
		get
		{
			return processDataDelegate;
		}
		set
		{
			processDataDelegate = value;
		}
	}

	/// <summary>Gets or sets whether the URL for items should use the View Property page.</summary>
	public bool UseCopyUtil
	{
		get
		{
			return useCopyUtil;
		}
		set
		{
			useCopyUtil = value;
		}
	}

	/// <summary>Gets or sets the columns to rename after the data has been retrieved.</summary>
	/// <returns>A string containing the pairs of old and new column names.</returns>
	public string DataColumnRenames
	{
		get
		{
			return dataColumnRenames;
		}
		set
		{
			dataColumnRenames = value;
		}
	}

	public string DataMappings
	{
		get
		{
			return dataMappings;
		}
		set
		{
			dataMappings = value;
		}
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.CbqQueryVersionInfo" /> object.</summary>
	public CbqQueryVersionInfo()
	{
	}
}
