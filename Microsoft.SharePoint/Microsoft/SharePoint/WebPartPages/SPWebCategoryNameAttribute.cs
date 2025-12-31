using System;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Defines the friendly or localized name of the category of a property in the <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" />control inside the <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPane" />.</summary>
[AttributeUsage(AttributeTargets.Property)]
public class SPWebCategoryNameAttribute : Attribute
{
	private static SPWebCategoryNameAttribute _default = new SPWebCategoryNameAttribute();

	private string _categoryName;

	/// <summary>Returns a default empty <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebCategoryNameAttribute" /> object.</summary>
	public static SPWebCategoryNameAttribute Default => _default;

	/// <summary>Specifies the friendly name of the category of a particular Web Part property (to be displayed in a <see cref="T:Microsoft.SharePoint.WebPartPages.CustomPropertyToolPart" /> control in the <see cref="T:Microsoft.SharePoint.WebPartPages.ToolPane" />).</summary>
	public virtual string CategoryName => CategoryNameValue;

	/// <summary>Gets or sets the category name value.</summary>
	protected string CategoryNameValue
	{
		get
		{
			return _categoryName;
		}
		set
		{
			_categoryName = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebCategoryNameAttribute" /> class.</summary>
	public SPWebCategoryNameAttribute()
		: this(string.Empty)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.SPWebCategoryNameAttribute" /> class that uses the specified category name.</summary>
	/// <param name="categoryName"></param>
	public SPWebCategoryNameAttribute(string categoryName)
	{
		_categoryName = categoryName;
	}

	/// <param name="obj"></param>
	public override bool Equals(object obj)
	{
		if (obj == this)
		{
			return true;
		}
		if (obj is SPWebCategoryNameAttribute sPWebCategoryNameAttribute)
		{
			return sPWebCategoryNameAttribute.CategoryName == CategoryName;
		}
		return false;
	}

	public override int GetHashCode()
	{
		return CategoryName.GetHashCode();
	}

	public override bool IsDefaultAttribute()
	{
		return Equals(Default);
	}
}
