using System;
using System.Security.Permissions;
using Microsoft.HtmlTrans;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Provides methods for custom handling of transformed data, including preprocessing and postprocessing of data returned by the launcher.</summary>
[Obsolete("This interface is obsolete.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ISPConversionProcessor
{
	/// <summary>Provides customization of file content before it is sent to the document converter.</summary>
	/// <returns>A Byte array that contains the file content.</returns>
	/// <param name="request">An <see cref="T:Microsoft.SharePoint.SPExecutingConversionRequest" /> object that conveys the context of the conversion.</param>
	/// <param name="fileData">A Byte array that contains the contents of the file that is about to be converted. The PreProcess method can be used to customize the file content before it is sent to the converter.</param>
	byte[] PreProcess(SPExecutingConversionRequest request, byte[] fileData);

	/// <summary>Provides customization of file content after it has been sent to the document converter.</summary>
	/// <param name="request">An <see cref="T:Microsoft.SharePoint.SPExecutingConversionRequest" /> object that conveys the context of the conversion.</param>
	/// <param name="result">A <see cref="T:Microsoft.HtmlTrans.CreateDCInfo" /> object that contains return code from the converter as well as converted files in the form of byte arrays.</param>
	/// <param name="runDefaultPostProcessing">A Boolean value that specifies whether the conversion framework will continue processing, i.e., whether to save the resulting Byte array in a file. If not, it is assumed that the PostProcess method has consumed the contents of the Byte array.</param>
	void PostProcess(SPExecutingConversionRequest request, CreateDCInfo result, out bool runDefaultPostProcessing);
}
