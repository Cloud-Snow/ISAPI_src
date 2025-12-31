using System;
using System.Collections.Generic;
using System.Xml.Linq;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class LogLayer : Microsoft.Office.Server.Search.RankerTuning.Layer
{
	protected double mAct;

	protected double mX0;

	protected double mX;

	protected double mX0Mean;

	protected double mX0Prec;

	protected double mGradX0;

	protected double mMaxX;

	protected bool mParamPinned;

	internal LogLayer()
	{
		y = new double[1];
	}

	public override void MoveParams(double dw)
	{
		mX0 += dw;
	}

	public override double DeltaEFromGradient(double dw)
	{
		return mGradX0 * dw;
	}

	public override void ResetParameters(Microsoft.Office.Server.Search.RankerTuning.Uniform u)
	{
		if (!mParamPinned)
		{
			mX0 = mX0Mean + u.Sample();
		}
	}

	public override void FProp()
	{
		ConstructX();
		if (x[0] <= mMaxX)
		{
			mX = x[0] + Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.SoftPlus(mX0);
			if (mX <= 0.0)
			{
				y[0] = 0.0;
			}
			else
			{
				y[0] = Math.Log(mX);
			}
		}
		else
		{
			y[0] = Math.Log(mMaxX);
		}
	}

	public override void DecoratingFProp(XElement xe)
	{
		FProp();
		xe.Element("Inputs").Add(new XElement("InpVal", x[0]));
		xe.Element("Outputs").Add(new XElement("OutVal", y[0]));
	}

	protected override void BProp(double[] dEdY)
	{
		if (!mParamPinned && mX > 0.0 && x[0] <= mMaxX)
		{
			mGradX0 += dEdY[0] * Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.GradSoftPlus(mX0) / mX;
			mGradX0 -= mX0Prec * (mX0 - mX0Mean);
		}
	}

	public override void FlushGradientAccumulators(double stepSize)
	{
		mX0 -= mGradX0 * stepSize;
		mGradX0 = 0.0;
	}

	public override string PrintParameters()
	{
		return $"Layer:{mName}  {mX0:E4}";
	}

	protected override void FromXml(XElement xe, Dictionary<string, Microsoft.Office.Server.Search.RankerTuning.ILayer> layersByName, Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd)
	{
		base.FromXml(xe, layersByName, cfd);
		XElement xElement = xe.Element("Parameters");
		mParamPinned = Microsoft.Office.Server.Search.RankerTuning.Layer.ElementToBePinned(xElement, !Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.DefaultTrainAll);
		foreach (XElement item in xElement.Elements("Parameter"))
		{
			if (item.Attribute("name").Value == "X0")
			{
				mX0 = (mX0Mean = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute(item, "mean", mHyperMean));
				mX0Prec = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute(item, "prec", mHyperPrec);
				mParamPinned = Microsoft.Office.Server.Search.RankerTuning.Layer.ElementToBePinned(item, mParamPinned);
			}
			else if (item.Attribute("name").Value == "Maxx")
			{
				mMaxX = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute(item, "mean", mHyperMean);
			}
		}
	}

	internal override XElement ToXml(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd)
	{
		XElement xElement = base.ToXml(cfd);
		XElement xElement2 = new XElement("Parameters", new XAttribute("mean", mHyperMean), new XAttribute("prec", mHyperPrec), new XAttribute("pinned", mParamPinned));
		xElement2.Add(new XElement("Parameter", new XAttribute("name", "X0"), new XAttribute("mean", mX0), new XAttribute("pinned", mParamPinned)));
		xElement2.Add(new XElement("Parameter", new XAttribute("name", "Maxx"), new XAttribute("mean", mMaxX)));
		xElement.Add(xElement2);
		return xElement;
	}
}
