//************************************************************************************************
// Copyright © 2026 Steven M. Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Settings
{
	partial class BadrSheet
	{
		/// <summary>
		/// Required designer variable.
		/// </summary>
		private System.ComponentModel.IContainer components = null;

		#region Component Designer generated code

		/// <summary>
		/// Required method for Designer support - do not modify
		/// the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent()
		{
			this.introBox = new River.OneMoreAddIn.UI.MoreMultilineLabel();
			this.disableStartupScanBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.disableRemindersBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.disableHashtagsBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.disableNavigationBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.disableIndexBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.disableBackupBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.separator = new River.OneMoreAddIn.UI.MorePanel();
			this.allBox = new River.OneMoreAddIn.UI.MoreCheckBox();
			this.selectLink = new River.OneMoreAddIn.UI.MoreLinkLabel();
			this.rebuildButton = new River.OneMoreAddIn.UI.MoreButton();
			this.deleteLink = new River.OneMoreAddIn.UI.MoreLinkLabel();
			this.statusLabel = new River.OneMoreAddIn.UI.MoreLabel();
			this.SuspendLayout();
			//
			// introBox
			//
			this.introBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.introBox.Dock = System.Windows.Forms.DockStyle.Top;
			this.introBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.introBox.Location = new System.Drawing.Point(13, 8);
			this.introBox.Name = "introBox";
			this.introBox.Padding = new System.Windows.Forms.Padding(0, 0, 0, 24);
			this.introBox.Size = new System.Drawing.Size(772, 66);
			this.introBox.TabIndex = 0;
			this.introBox.Text = "All periodic background work, in one place. Everything is off by default in this build"
				+ "; each switch is the same setting shown on its own page. Most take effect the next"
				+ " time OneNote starts.";
			this.introBox.ThemedBack = "ControlLightLight";
			this.introBox.ThemedFore = "ControlText";
			//
			// disableStartupScanBox
			//
			this.disableStartupScanBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.disableStartupScanBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.disableStartupScanBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.disableStartupScanBox.Location = new System.Drawing.Point(21, 86);
			this.disableStartupScanBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.disableStartupScanBox.Name = "disableStartupScanBox";
			this.disableStartupScanBox.AutoSize = true;
			this.disableStartupScanBox.StylizeImage = false;
			this.disableStartupScanBox.TabIndex = 1;
			this.disableStartupScanBox.Text = "Disable the startup scan (one-time hierarchy read + favorites healing at startup)";
			this.disableStartupScanBox.ThemedBack = null;
			this.disableStartupScanBox.ThemedFore = null;
			this.disableStartupScanBox.UseVisualStyleBackColor = true;
			//
			// disableRemindersBox
			//
			this.disableRemindersBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.disableRemindersBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.disableRemindersBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.disableRemindersBox.Location = new System.Drawing.Point(21, 120);
			this.disableRemindersBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.disableRemindersBox.Name = "disableRemindersBox";
			this.disableRemindersBox.AutoSize = true;
			this.disableRemindersBox.StylizeImage = false;
			this.disableRemindersBox.TabIndex = 2;
			this.disableRemindersBox.Text = "Disable the reminder service (5-minute scan that reads every notebook)";
			this.disableRemindersBox.ThemedBack = null;
			this.disableRemindersBox.ThemedFore = null;
			this.disableRemindersBox.UseVisualStyleBackColor = true;
			//
			// disableHashtagsBox
			//
			this.disableHashtagsBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.disableHashtagsBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.disableHashtagsBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.disableHashtagsBox.Location = new System.Drawing.Point(21, 154);
			this.disableHashtagsBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.disableHashtagsBox.Name = "disableHashtagsBox";
			this.disableHashtagsBox.AutoSize = true;
			this.disableHashtagsBox.StylizeImage = false;
			this.disableHashtagsBox.TabIndex = 3;
			this.disableHashtagsBox.Text = "Disable the hashtag service (2-minute scan that reads changed pages)";
			this.disableHashtagsBox.ThemedBack = null;
			this.disableHashtagsBox.ThemedFore = null;
			this.disableHashtagsBox.UseVisualStyleBackColor = true;
			//
			// disableNavigationBox
			//
			this.disableNavigationBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.disableNavigationBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.disableNavigationBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.disableNavigationBox.Location = new System.Drawing.Point(21, 188);
			this.disableNavigationBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.disableNavigationBox.Name = "disableNavigationBox";
			this.disableNavigationBox.AutoSize = true;
			this.disableNavigationBox.StylizeImage = false;
			this.disableNavigationBox.TabIndex = 4;
			this.disableNavigationBox.Text = "Disable the navigation service (1.25s poll + nav-pane auto-scroll on every page click)";
			this.disableNavigationBox.ThemedBack = null;
			this.disableNavigationBox.ThemedFore = null;
			this.disableNavigationBox.UseVisualStyleBackColor = true;
			//
			// disableIndexBox
			//
			this.disableIndexBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.disableIndexBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.disableIndexBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.disableIndexBox.Location = new System.Drawing.Point(21, 222);
			this.disableIndexBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.disableIndexBox.Name = "disableIndexBox";
			this.disableIndexBox.AutoSize = true;
			this.disableIndexBox.StylizeImage = false;
			this.disableIndexBox.TabIndex = 5;
			this.disableIndexBox.Text = "Disable the search index service (background indexing of changed pages)";
			this.disableIndexBox.ThemedBack = null;
			this.disableIndexBox.ThemedFore = null;
			this.disableIndexBox.UseVisualStyleBackColor = true;
			//
			// disableBackupBox
			//
			this.disableBackupBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.disableBackupBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.disableBackupBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.disableBackupBox.Location = new System.Drawing.Point(21, 256);
			this.disableBackupBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.disableBackupBox.Name = "disableBackupBox";
			this.disableBackupBox.AutoSize = true;
			this.disableBackupBox.StylizeImage = false;
			this.disableBackupBox.TabIndex = 6;
			this.disableBackupBox.Text = "Disable the database backup service (hourly copy of the OneMore database)";
			this.disableBackupBox.ThemedBack = null;
			this.disableBackupBox.ThemedFore = null;
			this.disableBackupBox.UseVisualStyleBackColor = true;
			//
			// separator
			//
			// a line between the switches and the index tools, so the two groups read apart.
			// Absolute like the controls around it: docking it would stack it under the
			// intro box instead of leaving it where the index tools begin
			this.separator.BottomBorderColor = System.Drawing.SystemColors.ActiveBorder;
			this.separator.BottomBorderSize = 1;
			this.separator.Location = new System.Drawing.Point(21, 290);
			this.separator.Name = "separator";
			this.separator.Size = new System.Drawing.Size(756, 2);
			this.separator.TabIndex = 7;
			this.separator.ThemedBack = null;
			this.separator.ThemedFore = null;
			this.separator.TopBorderColor = System.Drawing.SystemColors.ActiveBorder;
			this.separator.TopBorderSize = 0;
			//
			// allBox
			//
			this.allBox.BackColor = System.Drawing.SystemColors.ControlLightLight;
			this.allBox.Cursor = System.Windows.Forms.Cursors.Hand;
			this.allBox.ForeColor = System.Drawing.SystemColors.ControlText;
			this.allBox.Location = new System.Drawing.Point(21, 306);
			this.allBox.Margin = new System.Windows.Forms.Padding(0, 8, 0, 0);
			this.allBox.Name = "allBox";
			this.allBox.AutoSize = true;
			this.allBox.StylizeImage = false;
			this.allBox.TabIndex = 8;
			this.allBox.Text = "Index all notebooks (uncheck to choose notebooks below)";
			this.allBox.ThemedBack = null;
			this.allBox.ThemedFore = null;
			this.allBox.UseVisualStyleBackColor = true;
			this.allBox.CheckedChanged += new System.EventHandler(this.ToggleAllNotebooks);
			//
			// selectLink
			//
			this.selectLink.ActiveLinkColor = System.Drawing.Color.MediumOrchid;
			this.selectLink.AutoSize = true;
			this.selectLink.Cursor = System.Windows.Forms.Cursors.Hand;
			this.selectLink.HoverColor = System.Drawing.Color.Orchid;
			this.selectLink.LinkColor = System.Drawing.Color.MediumOrchid;
			this.selectLink.Location = new System.Drawing.Point(61, 338);
			this.selectLink.Name = "selectLink";
			this.selectLink.NavMode = false;
			this.selectLink.Selected = false;
			this.selectLink.StrictColors = false;
			this.selectLink.TabStop = true;
			this.selectLink.ThemedBack = null;
			this.selectLink.ThemedFore = null;
			this.selectLink.VisitedLinkColor = System.Drawing.Color.MediumOrchid;
			this.selectLink.LinkClicked += new System.Windows.Forms.LinkLabelLinkClickedEventHandler(this.SelectNotebooks);
			//
			// rebuildButton
			//
			this.rebuildButton.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(240)))), ((int)(((byte)(240)))), ((int)(((byte)(240)))));
			this.rebuildButton.Cursor = System.Windows.Forms.Cursors.Hand;
			this.rebuildButton.ForeColor = System.Drawing.SystemColors.ControlText;
			this.rebuildButton.Location = new System.Drawing.Point(21, 370);
			this.rebuildButton.Name = "rebuildButton";
			this.rebuildButton.Size = new System.Drawing.Size(230, 32);
			this.rebuildButton.TabIndex = 10;
			this.rebuildButton.Text = "Rebuild search index now";
			this.rebuildButton.ThemedBack = null;
			this.rebuildButton.ThemedFore = null;
			this.rebuildButton.UseVisualStyleBackColor = true;
			this.rebuildButton.Click += new System.EventHandler(this.RebuildIndex);
			//
			// deleteLink
			//
			this.deleteLink.ActiveLinkColor = System.Drawing.Color.MediumOrchid;
			this.deleteLink.AutoSize = true;
			this.deleteLink.Cursor = System.Windows.Forms.Cursors.Hand;
			this.deleteLink.HoverColor = System.Drawing.Color.Orchid;
			this.deleteLink.LinkColor = System.Drawing.Color.MediumOrchid;
			this.deleteLink.Location = new System.Drawing.Point(270, 376);
			this.deleteLink.Name = "deleteLink";
			this.deleteLink.NavMode = false;
			this.deleteLink.Selected = false;
			this.deleteLink.StrictColors = false;
			this.deleteLink.TabStop = true;
			this.deleteLink.Text = "Delete the index";
			this.deleteLink.ThemedBack = null;
			this.deleteLink.ThemedFore = null;
			this.deleteLink.VisitedLinkColor = System.Drawing.Color.MediumOrchid;
			this.deleteLink.LinkClicked += new System.Windows.Forms.LinkLabelLinkClickedEventHandler(this.DeleteIndex);
			//
			// statusLabel
			//
			this.statusLabel.AutoSize = true;
			this.statusLabel.ForeColor = System.Drawing.SystemColors.ControlText;
			this.statusLabel.Location = new System.Drawing.Point(24, 414);
			this.statusLabel.Name = "statusLabel";
			this.statusLabel.Size = new System.Drawing.Size(0, 20);
			this.statusLabel.TabIndex = 11;
			this.statusLabel.Text = "";
			//
			// BadrSheet
			//
			this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.None;
			this.Controls.Add(this.statusLabel);
			this.Controls.Add(this.deleteLink);
			this.Controls.Add(this.rebuildButton);
			this.Controls.Add(this.selectLink);
			this.Controls.Add(this.allBox);
			this.Controls.Add(this.separator);
			this.Controls.Add(this.disableBackupBox);
			this.Controls.Add(this.disableIndexBox);
			this.Controls.Add(this.disableNavigationBox);
			this.Controls.Add(this.disableHashtagsBox);
			this.Controls.Add(this.disableRemindersBox);
			this.Controls.Add(this.disableStartupScanBox);
			this.Controls.Add(this.introBox);
			this.Name = "BadrSheet";
			this.Size = new System.Drawing.Size(798, 516);
			this.ResumeLayout(false);
			this.PerformLayout();
		}

		#endregion

		internal UI.MoreMultilineLabel introBox;
		internal UI.MoreCheckBox disableStartupScanBox;
		internal UI.MoreCheckBox disableRemindersBox;
		internal UI.MoreCheckBox disableHashtagsBox;
		internal UI.MoreCheckBox disableNavigationBox;
		internal UI.MoreCheckBox disableIndexBox;
		internal UI.MoreCheckBox disableBackupBox;
		internal UI.MorePanel separator;
		internal UI.MoreCheckBox allBox;
		internal UI.MoreLinkLabel selectLink;
		internal UI.MoreButton rebuildButton;
		internal UI.MoreLinkLabel deleteLink;
		internal UI.MoreLabel statusLabel;
	}
}
