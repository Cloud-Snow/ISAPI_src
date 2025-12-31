namespace Microsoft.SharePoint.Administration;

/// <summary>Specifies whether Internet Information Services (IIS) overwrites Windows SharePoint Services error messages.</summary>
public enum HttpErrorsExistingResponseOptions
{
	/// <summary>Use the default setting for error messages.</summary>
	Auto,
	/// <summary>Overwrite Windows SharePoint Services error messages.</summary>
	Replace,
	/// <summary>Do not overwrite Windows SharePoint Services error messages.</summary>
	PassThrough
}
