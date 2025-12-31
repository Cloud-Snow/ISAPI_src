namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies the type of lookup relation between a field (column) in one list and a field in another list.</summary>
public enum AssociationType
{
	/// <summary>Unspecified or undefined relationship.</summary>
	None,
	/// <summary>Forward lookup with a single value.</summary>
	Single,
	/// <summary>Forward lookup with multiple values.</summary>
	Multi,
	/// <summary>Reverse lookup with multiple values.</summary>
	Backward
}
