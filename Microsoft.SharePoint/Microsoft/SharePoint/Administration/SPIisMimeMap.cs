using System;
using System.Collections.Generic;
using System.DirectoryServices;
using System.Globalization;
using System.Reflection;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration;

internal class SPIisMimeMap : SPMetabaseObject
{
	protected override string SchemaClassName
	{
		get
		{
			throw new NotSupportedException();
		}
	}

	public Dictionary<string, string> MimeMap
	{
		get
		{
			PropertyValueCollection propertyValueCollection = base.CurrentDirectoryEntry.Properties["MimeMap"];
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			Type type = propertyValueCollection[0].GetType();
			foreach (object item in propertyValueCollection)
			{
				string key = (string)type.InvokeMember("Extension", BindingFlags.GetProperty, null, item, null, CultureInfo.InvariantCulture);
				string value = (string)type.InvokeMember("MimeType", BindingFlags.GetProperty, null, item, null, CultureInfo.InvariantCulture);
				dictionary[key] = value;
			}
			return dictionary;
		}
		set
		{
			PropertyValueCollection propertyValueCollection = base.CurrentDirectoryEntry.Properties["MimeMap"];
			Type typeFromCLSID = Type.GetTypeFromCLSID(new Guid("9036b028-a780-11d0-9b3d-0080c710ef95"));
			propertyValueCollection.Clear();
			foreach (KeyValuePair<string, string> item in value)
			{
				object obj = Activator.CreateInstance(typeFromCLSID);
				typeFromCLSID.InvokeMember("Extension", BindingFlags.SetProperty, null, obj, new object[1] { item.Key }, CultureInfo.InvariantCulture);
				typeFromCLSID.InvokeMember("MimeType", BindingFlags.SetProperty, null, obj, new object[1] { item.Value }, CultureInfo.InvariantCulture);
				propertyValueCollection.Add(obj);
			}
		}
	}

	public SPIisMimeMap()
		: base(null, SPMetabaseObject.s_MimeMap)
	{
		base.ParentIsDisposable = false;
	}

	public void Remove(string extensionName)
	{
		PropertyValueCollection propertyValueCollection = base.CurrentDirectoryEntry.Properties["MimeMap"];
		Type type = propertyValueCollection[0].GetType();
		object obj = null;
		foreach (object item in propertyValueCollection)
		{
			string text = (string)type.InvokeMember("Extension", BindingFlags.GetProperty, null, item, null, CultureInfo.InvariantCulture);
			if (text == extensionName)
			{
				obj = item;
				break;
			}
		}
		if (obj != null)
		{
			propertyValueCollection.Remove(obj);
			ULS.SendTraceTag(8749982u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Found an entry for {0}; removing it.", extensionName);
		}
	}
}
