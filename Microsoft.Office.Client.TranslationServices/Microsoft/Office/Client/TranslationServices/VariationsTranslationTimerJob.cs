using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Client.TranslationServices;

[ScriptType("SP.Translation.VariationsTranslationTimerJob", ServerTypeId = "{0e043428-89f2-4747-b485-bc6d77c90a11}")]
public static class VariationsTranslationTimerJob
{
	[Remote]
	public static void ExportItems(ClientRuntimeContext context, string list, int[] itemIds, string[] addressesToEmail)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{0e043428-89f2-4747-b485-bc6d77c90a11}", "ExportItems", new object[3] { list, itemIds, addressesToEmail });
		context.AddQuery(query);
	}

	[Remote]
	public static void ExportItemsRequiringTranslation(ClientRuntimeContext context, string list, string[] addressesToEmail)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{0e043428-89f2-4747-b485-bc6d77c90a11}", "ExportItemsRequiringTranslation", new object[2] { list, addressesToEmail });
		context.AddQuery(query);
	}

	[Remote]
	public static void MachineTranslateItems(ClientRuntimeContext context, string list, int[] itemIds, string[] addressesToEmail)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{0e043428-89f2-4747-b485-bc6d77c90a11}", "MachineTranslateItems", new object[3] { list, itemIds, addressesToEmail });
		context.AddQuery(query);
	}

	[Remote]
	public static void MachineTranslateItemsRequiringTranslation(ClientRuntimeContext context, string list, string[] addressesToEmail)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{0e043428-89f2-4747-b485-bc6d77c90a11}", "MachineTranslateItemsRequiringTranslation", new object[2] { list, addressesToEmail });
		context.AddQuery(query);
	}

	[Remote]
	public static void ImportTranslationPackage(ClientRuntimeContext context, string translatorName, int packageId, string[] addressesToEmail)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{0e043428-89f2-4747-b485-bc6d77c90a11}", "ImportTranslationPackage", new object[3] { translatorName, packageId, addressesToEmail });
		context.AddQuery(query);
	}
}
