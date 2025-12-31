using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Contains references to builders for a design application compatible with Microsoft Windows SharePoint Services, such as Microsoft Office SharePoint Designer 2007.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
public sealed class DesignerBuilderType
{
	/// <summary>Contains a constant used to reference a design application's File builder.</summary>
	public const string File = "file";

	/// <summary>Contains a constant used to reference a design application's Date builder.</summary>
	public const string Date = "date";

	/// <summary>Contains a constant used to reference a design application's Color builder.</summary>
	public const string Color = "color";

	/// <summary>Contains a constant used to reference a design application's Font builder.</summary>
	public const string Font = "font";

	/// <summary>Contains a constant used to reference a design application's Picture builder.</summary>
	public const string Picture = "picture";

	/// <summary>Contains a constant used to reference a design application's String builder.</summary>
	public const string String = "string";

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.DesignerBuilderType" /> class.</summary>
	public DesignerBuilderType()
	{
	}
}
