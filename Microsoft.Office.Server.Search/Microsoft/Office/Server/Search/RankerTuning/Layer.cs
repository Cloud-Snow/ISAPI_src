using System;
using System.Collections.Generic;
using System.Reflection;
using System.Xml.Linq;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal abstract class Layer : Microsoft.Office.Server.Search.RankerTuning.ILayer
{
	protected string mName;

	private int mNumInputs;

	protected double[] x;

	protected double[] y;

	protected double[] grad_yE;

	protected double[] grad_xE;

	protected double mHyperMean;

	protected double mHyperPrec;

	protected Microsoft.Office.Server.Search.RankerTuning.QueryData mQData;

	protected Microsoft.Office.Server.Search.RankerTuning.QueryDocData mQDocData;

	protected Fields mAllCoffinFields;

	protected List<Microsoft.Office.Server.Search.RankerTuning.Input> mInputs;

	protected List<Microsoft.Office.Server.Search.RankerTuning.Output> mOutputs;

	internal Dictionary<string, string> mOptionalKVPs;

	protected Microsoft.Office.Server.Search.RankerTuning.RankerTraceLevel mTraceLevel;

	public string Name => mName;

	internal virtual int NumInputsSlow => mInputs.Count;

	protected int NumInputs => mNumInputs;

	protected int NumOutputs => mOutputs.Count;

	public virtual double[] Grad_xE => grad_xE;

	internal List<Microsoft.Office.Server.Search.RankerTuning.Output> Outputs => mOutputs;

	public virtual double[] Y => y;

	internal Microsoft.Office.Server.Search.RankerTuning.RankerTraceLevel TraceLevel
	{
		set
		{
			mTraceLevel = value;
		}
	}

	protected virtual void UpdateNumInputs()
	{
		mNumInputs = NumInputsSlow;
	}

	public abstract void MoveParams(double dw);

	public abstract double DeltaEFromGradient(double dw);

	public virtual void SetGrad_yE(double dEdyi, int id)
	{
		grad_yE[id] = dEdyi;
	}

	public List<int> GetObservedOutputs()
	{
		List<int> list = new List<int>();
		foreach (Microsoft.Office.Server.Search.RankerTuning.Output mOutput in mOutputs)
		{
			if (mOutput.Observed)
			{
				list.Add(mOutput.ID);
			}
		}
		return list;
	}

	public virtual void SetParameter(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd, string paramName, double val)
	{
	}

	internal Layer()
	{
		mOutputs = new List<Microsoft.Office.Server.Search.RankerTuning.Output>();
		mInputs = new List<Microsoft.Office.Server.Search.RankerTuning.Input>();
		mOptionalKVPs = new Dictionary<string, string>();
	}

	internal static Microsoft.Office.Server.Search.RankerTuning.Layer Create(XElement xe, Dictionary<string, Microsoft.Office.Server.Search.RankerTuning.ILayer> layersByName, Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd)
	{
		string value = xe.Attribute("type").Value;
		_ = xe.Attribute("name").Value;
		Microsoft.Office.Server.Search.RankerTuning.Layer layer = CreateViaSwitchCase(value);
		layer?.FromXml(xe, layersByName, cfd);
		return layer;
	}

	internal static Microsoft.Office.Server.Search.RankerTuning.Layer CreateViaSwitchCase(string funType)
	{
		Type type = Type.GetType(funType, throwOnError: true);
		return type.FullName switch
		{
			"Microsoft.Office.Server.Search.RankerTuning.InvSatLayer" => new Microsoft.Office.Server.Search.RankerTuning.InvSatLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.SatLayer" => new Microsoft.Office.Server.Search.RankerTuning.SatLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.LogLayer" => new Microsoft.Office.Server.Search.RankerTuning.LogLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.LinearTransLayer" => new Microsoft.Office.Server.Search.RankerTuning.LinearTransLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.LinearLayer" => new Microsoft.Office.Server.Search.RankerTuning.LinearLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.BM25FLayer" => new Microsoft.Office.Server.Search.RankerTuning.BM25FLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.MinSpanLayer" => new Microsoft.Office.Server.Search.RankerTuning.MinSpanLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.LogisticLinearLayer" => new Microsoft.Office.Server.Search.RankerTuning.LogisticLinearLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.LogOddsClickLayer" => new Microsoft.Office.Server.Search.RankerTuning.LogOddsClickLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.FreshnessLayer" => new Microsoft.Office.Server.Search.RankerTuning.FreshnessLayer(), 
			"Microsoft.Office.Server.Search.RankerTuning.DateTimeBoostLayer" => new Microsoft.Office.Server.Search.RankerTuning.DateTimeBoostLayer(), 
			_ => null, 
		};
	}

	internal static Microsoft.Office.Server.Search.RankerTuning.Layer CreateViaReflection(string funType)
	{
		Type type = Type.GetType(funType, throwOnError: true);
		ConstructorInfo constructor = type.GetConstructor(Type.EmptyTypes);
		return (Microsoft.Office.Server.Search.RankerTuning.Layer)constructor.Invoke(null);
	}

	protected virtual void FromXml(XElement xe, Dictionary<string, Microsoft.Office.Server.Search.RankerTuning.ILayer> layersByName, Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd)
	{
		mName = xe.Attribute("name").Value;
		InitInputs(xe.Element("Inputs"), layersByName, cfd);
		InitOutputs(xe.Element("Outputs"));
		XElement xElement = xe.Element("Parameters");
		if (xElement != null)
		{
			mHyperMean = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute(xElement, "mean", 0.0);
			mHyperPrec = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute(xElement, "prec", 0.0);
		}
		UpdateNumInputs();
		InitOptionalAttributes(xe);
	}

	internal virtual XElement ToXml(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd)
	{
		XElement xElement = new XElement("Outputs");
		foreach (Microsoft.Office.Server.Search.RankerTuning.Output mOutput in mOutputs)
		{
			xElement.Add(mOutput.Xml);
		}
		XElement xElement2 = new XElement("Inputs");
		foreach (Microsoft.Office.Server.Search.RankerTuning.Input mInput in mInputs)
		{
			xElement2.Add(mInput.Xml);
		}
		XElement xElement3 = new XElement("Layer", new XAttribute("name", mName), new XAttribute("type", GetType().AssemblyQualifiedName), xElement2, xElement);
		if (mOptionalKVPs.Count > 0)
		{
			XElement xElement4 = new XElement("Attributes");
			foreach (KeyValuePair<string, string> mOptionalKVP in mOptionalKVPs)
			{
				xElement4.Add(new XElement("Attribute", new XAttribute("name", mOptionalKVP.Key), new XAttribute("value", mOptionalKVP.Value)));
			}
			xElement3.Add(xElement4);
		}
		return xElement3;
	}

	protected virtual void InitInputs(XElement xInputs, Dictionary<string, Microsoft.Office.Server.Search.RankerTuning.ILayer> layersByName, Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData cfd)
	{
		if (xInputs == null)
		{
			return;
		}
		foreach (XElement item in xInputs.Elements("Input"))
		{
			Microsoft.Office.Server.Search.RankerTuning.Input input = Microsoft.Office.Server.Search.RankerTuning.Input.FromXml(item, layersByName, cfd);
			if (!input.Observed)
			{
				Microsoft.Office.Server.Search.RankerTuning.ILayer layer = layersByName[input.Name];
				layer.AddSink(input.ID, this, mInputs.Count);
			}
			mInputs.Add(input);
		}
	}

	protected virtual void InitOutputs(XElement xOutputs)
	{
		foreach (XElement item in xOutputs.Elements("Output"))
		{
			InitLayerOutput(item);
		}
		y = new double[NumOutputs];
		grad_yE = new double[NumOutputs];
	}

	protected virtual void InitOptionalAttributes(XElement xe)
	{
		if (xe.Element("Attributes") == null)
		{
			return;
		}
		foreach (XElement item in xe.Element("Attributes").Elements("Attribute"))
		{
			string fromAttribute = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute<string>(item, "name", null);
			string fromAttribute2 = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetFromAttribute<string>(item, "value", null);
			if (!string.IsNullOrEmpty(fromAttribute) && !string.IsNullOrEmpty(fromAttribute2) && !mOptionalKVPs.ContainsKey(fromAttribute))
			{
				mOptionalKVPs.Add(fromAttribute, fromAttribute2);
			}
		}
	}

	public void AddSink(int outputID, Microsoft.Office.Server.Search.RankerTuning.ILayer sinkLayer, int sinkLayerInputID)
	{
		mOutputs[outputID].AddSink(sinkLayer, sinkLayerInputID);
	}

	public int GetOutputIDByName(string name)
	{
		for (int i = 0; i < mOutputs.Count; i++)
		{
			if (mOutputs[i].Name == name)
			{
				return mOutputs[i].ID;
			}
		}
		return -1;
	}

	public string GetOutputNameByID(int id)
	{
		for (int i = 0; i < mOutputs.Count; i++)
		{
			if (mOutputs[i].ID == id)
			{
				return mOutputs[i].Name;
			}
		}
		return null;
	}

	public void CheckForDanglingOutputs()
	{
		foreach (Microsoft.Office.Server.Search.RankerTuning.Output mOutput in mOutputs)
		{
			_ = mOutput;
		}
	}

	protected virtual void InitLayerOutput(XElement xo)
	{
		bool booleanFromAttribute = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetBooleanFromAttribute(xo.Attribute("observed"), optional: true);
		bool booleanFromAttribute2 = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetBooleanFromAttribute(xo.Attribute("bias"), optional: true);
		string value = xo.Attribute("name").Value;
		Microsoft.Office.Server.Search.RankerTuning.Output item = new Microsoft.Office.Server.Search.RankerTuning.Output(booleanFromAttribute, booleanFromAttribute2, mOutputs.Count, value);
		mOutputs.Add(item);
	}

	protected virtual void ConnectToCoffinExternalFeatures(Features coffinFeatures)
	{
		for (int i = 0; i < mInputs.Count; i++)
		{
			Microsoft.Office.Server.Search.RankerTuning.Input input = mInputs[i];
			if (input is Microsoft.Office.Server.Search.RankerTuning.ObservedInput)
			{
				Microsoft.Office.Server.Search.RankerTuning.ObservedInput observedInput = (Microsoft.Office.Server.Search.RankerTuning.ObservedInput)input;
				if (coffinFeatures.Contains(observedInput.Name))
				{
					observedInput.ID = coffinFeatures.OffsetByName(observedInput.Name);
				}
			}
		}
	}

	public virtual void SetObservablesFromCoffin(Microsoft.Office.Server.Search.RankerTuning.QueryData q, Microsoft.Office.Server.Search.RankerTuning.QueryDocData d)
	{
		mQData = q;
		mQDocData = d;
		int count = mInputs.Count;
		for (int i = 0; i < count; i++)
		{
			Microsoft.Office.Server.Search.RankerTuning.Input input = mInputs[i];
			if (input.Observed)
			{
				((Microsoft.Office.Server.Search.RankerTuning.ObservedInput)input).SetCoffinFeatureVector(mQDocData.ExtFeatureVector);
			}
		}
	}

	protected virtual void ConstructX()
	{
		if (x == null || x.Length < NumInputs)
		{
			x = new double[NumInputs];
		}
		int num = 0;
		int count = mInputs.Count;
		for (int i = 0; i < count; i++)
		{
			Microsoft.Office.Server.Search.RankerTuning.Input input = mInputs[i];
			x[num] = input.X;
			num++;
		}
	}

	internal virtual void SetX(double[] xExt)
	{
		x = xExt;
	}

	public abstract void FProp();

	public virtual void DecoratingFProp(XElement xe)
	{
	}

	public void BProp()
	{
		SetGrad_yE();
		BProp(grad_yE);
	}

	protected abstract void BProp(double[] dEdY);

	public virtual void SetGrad_yE()
	{
		foreach (Microsoft.Office.Server.Search.RankerTuning.Output mOutput in mOutputs)
		{
			if (!mOutput.Observed)
			{
				grad_yE[mOutput.ID] = mOutput.Grad_xE;
			}
		}
	}

	public abstract void FlushGradientAccumulators(double stepSize);

	public abstract string PrintParameters();

	public abstract void ResetParameters(Microsoft.Office.Server.Search.RankerTuning.Uniform u);

	public void StartNormalizingInputs()
	{
		foreach (Microsoft.Office.Server.Search.RankerTuning.Input mInput in mInputs)
		{
			if (mInput.NeedsNormalization)
			{
				mInput.StartNormalizingRawInputValues();
			}
		}
	}

	public void EndNormalizingInputs()
	{
		foreach (Microsoft.Office.Server.Search.RankerTuning.Input mInput in mInputs)
		{
			if (mInput.NeedsNormalization)
			{
				mInput.EndNormalizingRawInputValues();
			}
		}
	}

	public void PushRawInputValue()
	{
		foreach (Microsoft.Office.Server.Search.RankerTuning.Input mInput in mInputs)
		{
			if (mInput.NeedsNormalization)
			{
				mInput.PushRawInputValue();
			}
		}
	}

	public virtual double DitherTest(Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures qd, double dw)
	{
		double num = 0.0;
		for (int i = 0; i < qd.QDocData.Count; i++)
		{
			num += DitherTest(qd, qd.QDocData[i], dw);
		}
		return num / (double)qd.QDocData.Count;
	}

	public virtual double DitherTest(Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures qd, Microsoft.Office.Server.Search.RankerTuning.QueryDocData qdd, double dw)
	{
		SetObservablesFromCoffin(qd, qdd);
		FlushGradientAccumulators(0.0);
		FProp();
		List<double> list = new List<double>();
		double num = 0.0;
		for (int i = 0; i < Y.Length; i++)
		{
			list.Add(Y[i]);
			num += list[i];
		}
		MoveParams(dw);
		FProp();
		List<double> list2 = new List<double>();
		double num2 = 0.0;
		for (int j = 0; j < Y.Length; j++)
		{
			list2.Add(Y[j]);
			num2 += list2[j];
		}
		double num3 = num2 - num;
		MoveParams(0.0 - dw);
		FProp();
		List<double> list3 = new List<double>();
		for (int k = 0; k < Y.Length; k++)
		{
			list3.Add(Y[k]);
		}
		double[] array = new double[NumOutputs];
		for (int l = 0; l < NumOutputs; l++)
		{
			array[l] = 1.0;
		}
		BProp(array);
		double num4 = DeltaEFromGradient(dw);
		return Math.Abs(num3 - num4) / dw;
	}

	protected static bool ElementToBePinned(XElement xe, bool valIfNotSpecified)
	{
		string stringFromOptionalAttribute = Microsoft.Office.Server.Search.RankerTuning.XmlUtils.GetStringFromOptionalAttribute(xe.Attribute("pinned"));
		if (stringFromOptionalAttribute != null)
		{
			return stringFromOptionalAttribute == "true";
		}
		return !Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.DefaultTrainAll;
	}
}
