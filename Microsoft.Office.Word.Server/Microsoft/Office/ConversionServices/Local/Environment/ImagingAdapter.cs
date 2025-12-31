using System;
using System.IO;
using Microsoft.Office.Web.Common;
using Microsoft.Office.Web.Common.EnvironmentAdapters;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class ImagingAdapter : IImagingAdapter
{
	internal ImagingAdapter()
	{
	}

	ValidatedImageInfo IImagingAdapter.GetValidatedImage(byte[] imageBytes, CroppingRectangle croppingRectangle, string logId)
	{
		Log.ShipAssertTag(1832021092u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	ProcessImageInfo IImagingAdapter.ProcessImage(Stream imageStream, double maxDefaultDimension, double maxWebFriendlyDimension, bool adjustOrientation, string logId)
	{
		Log.ShipAssertTag(1832021093u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	byte[] IImagingAdapter.TransformImage(Stream inStream, uint resizeWidth, uint resizeHeight, string format, string logId)
	{
		Log.ShipAssertTag(1832021094u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}
}
