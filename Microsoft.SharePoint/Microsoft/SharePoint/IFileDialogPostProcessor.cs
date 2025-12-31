using System;
using System.Runtime.InteropServices;

namespace Microsoft.SharePoint;

/// <summary>Provides a method for customizing the Web views used in file dialog boxes and forms of document libraries. </summary>
[Guid("BDEADF14-C265-11d0-BCED-00A0C90AB50F")]
[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
public interface IFileDialogPostProcessor
{
	/// <summary>Customizes the Web view in the file dialog box or form that is used when opening or saving files in the specified document library.</summary>
	/// <param name="siteId"></param>
	/// <param name="webId"></param>
	/// <param name="listId"></param>
	/// <param name="type">A <see cref="T:Microsoft.SharePoint.WffRequestType" /> value that specifies the type of file dialog box.</param>
	/// <param name="location"></param>
	/// <param name="defaultPresentation"></param>
	/// <param name="alternatePresentation"></param>
	void Process(Guid siteId, Guid webId, Guid listId, WffRequestType type, string location, string defaultPresentation, ref string alternatePresentation);
}
