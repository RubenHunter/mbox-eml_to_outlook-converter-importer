// The small part of Outlook that import_eml.ps1 uses, for tests without Outlook.
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;

public class FakeList<T> : IEnumerable {
    public List<T> All = new List<T>();
    public int Count { get { return All.Count; } }
    public IEnumerator GetEnumerator() { return All.GetEnumerator(); }
}
public class FakeFolders : FakeList<FakeFolder> {
    public FakeFolder Add(string name) { var f = new FakeFolder(name); All.Add(f); return f; }
}
public class FakeFolder {
    public string Name { get; set; }
    public string StoreID { get { return "store"; } }
    public FakeFolders Folders = new FakeFolders();
    public FakeItems Items = new FakeItems();
    public FakeFolder(string name) { Name = name; }
}
public class FakeItems : FakeList<FakeItem> {
    public FakeItem Add(int type) {
        if (type != 6) throw new ArgumentException("not a PostItem");
        var i = new FakeItem(); All.Add(i); return i;
    }
}
public class FakeRecipient { public string Name; public int Type { get; set; } }
public class FakeRecipients : FakeList<FakeRecipient> {
    public FakeRecipient Add(string name) { var r = new FakeRecipient { Name = name }; All.Add(r); return r; }
}
public class FakeAttachments : FakeList<string> {
    public string Add(string path) {
        var text = Path.GetFileName(path) + "=" + File.ReadAllText(path); All.Add(text); return text;
    }
}
public class FakeAccessor {
    public Hashtable Values = new Hashtable();
    public void SetProperty(string name, object value) { Values[name.Substring(name.Length - 10)] = value; }
}
public class FakeItem {
    public static Dictionary<string, FakeItem> Saved = new Dictionary<string, FakeItem>();
    public string EntryID { get; private set; }
    public string MessageClass { get; set; }
    public string Subject { get; set; }
    public string Body { get; set; }
    public string HTMLBody { get; set; }
    public FakeAccessor PropertyAccessor = new FakeAccessor();
    public FakeAttachments Attachments = new FakeAttachments();
    public FakeRecipients Recipients = new FakeRecipients();
    public void Save() { if (EntryID == null) EntryID = Guid.NewGuid().ToString(); Saved[EntryID] = this; }
}
public class FakeStore {
    public string FilePath { get; set; }
    public FakeFolder Root = new FakeFolder("Outlook Data File");
    public FakeFolder GetRootFolder() { return Root; }
}
public class FakeNamespace {
    public FakeList<FakeStore> Stores = new FakeList<FakeStore>();
    public FakeFolders Folders = new FakeFolders();
    public void AddStoreEx(string path, int type) {
        foreach (FakeStore s in Stores) if (s.FilePath == path) return;
        Stores.All.Add(new FakeStore { FilePath = path });
    }
    public FakeItem GetItemFromID(string id, string store) { return FakeItem.Saved[id]; }
}
public class FakeOutlook {
    public FakeNamespace Session = new FakeNamespace();
    public FakeNamespace GetNamespace(string name) { return Session; }
}
