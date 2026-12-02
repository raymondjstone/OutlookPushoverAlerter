using System;
using System.Collections.Generic;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookPushoverAlerter
{
    public partial class ThisAddIn
    {
        // Holds each hooked Inbox.Items collection so its ItemAdd event stays
        // alive (a COM event source that gets garbage-collected stops firing).
        // One entry per mailbox/store: the default account, any additional
        // Exchange mailboxes, and IMAP/POP accounts such as Gmail each have
        // their own Inbox, and ItemAdd only fires for the folder it's hooked on.
        private readonly List<Outlook.Items> _inboxItems = new List<Outlook.Items>();
        private readonly HashSet<string> _hookedStoreIds = new HashSet<string>();
        private Outlook.Stores _stores;
        private bool _inboxHooked;

        // The alerting engine, shared with the ribbon buttons.
        public PushoverAlerter Alerter { get; private set; } = new PushoverAlerter();

        // Called by FinishInitialization() (guaranteed path) and also by
        // ThisAddIn_Startup if that event happens to fire. Idempotent.
        internal void HookInbox()
        {
            if (_inboxHooked) return;
            Alerter.EnsureListFiles();
            Alerter.EnsureSettingsLoaded();
            try
            {
                Outlook.NameSpace ns = this.Application.GetNamespace("MAPI");
                _stores = ns.Stores;
                foreach (Outlook.Store store in _stores)
                    HookStore(store);

                // Pick up mailboxes/accounts added while Outlook is running.
                _stores.StoreAdd += Stores_StoreAdd;
                _inboxHooked = true;
            }
            catch
            {
                // If hooking fails, the ribbon buttons + Rescan still work.
            }
        }

        private void Stores_StoreAdd(Outlook.Store store)
        {
            HookStore(store);
        }

        // Hooks ItemAdd on one store's Inbox. Stores without an Inbox (archive
        // PSTs, public folders, shared calendars) throw and are skipped.
        private void HookStore(Outlook.Store store)
        {
            try
            {
                string id = store.StoreID;
                if (_hookedStoreIds.Contains(id)) return;

                Outlook.MAPIFolder inbox =
                    store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                if (inbox == null) return;

                Outlook.Items items = inbox.Items;
                items.ItemAdd += InboxItems_ItemAdd;
                _inboxItems.Add(items);
                _hookedStoreIds.Add(id);
            }
            catch { }
        }

        /// <summary>The Inbox folder of every mailbox/store that has one.</summary>
        internal List<Outlook.MAPIFolder> GetAllInboxes()
        {
            var result = new List<Outlook.MAPIFolder>();
            Outlook.NameSpace ns = this.Application.GetNamespace("MAPI");
            foreach (Outlook.Store store in ns.Stores)
            {
                try
                {
                    Outlook.MAPIFolder inbox =
                        store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderInbox);
                    if (inbox != null) result.Add(inbox);
                }
                catch { }
            }
            return result;
        }

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            HookInbox(); // no-op if FinishInitialization already called it
        }

        // Fires for every new item that lands in any hooked Inbox.
        private void InboxItems_ItemAdd(object item)
        {
            Outlook.MailItem mail = item as Outlook.MailItem;
            if (mail == null) return;
            try { Alerter.Process(mail); }
            catch { /* never let a single message crash Outlook */ }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            foreach (Outlook.Items items in _inboxItems)
            {
                try { items.ItemAdd -= InboxItems_ItemAdd; } catch { }
            }
            _inboxItems.Clear();
            _hookedStoreIds.Clear();
            if (_stores != null)
            {
                try { _stores.StoreAdd -= Stores_StoreAdd; } catch { }
                _stores = null;
            }
            _inboxHooked = false;
        }

        // Registers the ribbon defined in Ribbon1.cs / Ribbon1.xml.
        protected override Microsoft.Office.Core.IRibbonExtensibility
            CreateRibbonExtensibilityObject()
        {
            return new Ribbon1(this);
        }

        #region VSTO generated code
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        #endregion
    }
}
