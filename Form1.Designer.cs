namespace DB_MixPage
{
    partial class Form1
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.ProgressBar1 = new System.Windows.Forms.ProgressBar();
            this.txt_OPinput = new System.Windows.Forms.TextBox();
            this.lab_scanOP = new System.Windows.Forms.Label();
            this.SuspendLayout();
            // 
            // ProgressBar1
            // 
            this.ProgressBar1.BackColor = System.Drawing.Color.Maroon;
            this.ProgressBar1.Location = new System.Drawing.Point(12, 73);
            this.ProgressBar1.Name = "ProgressBar1";
            this.ProgressBar1.Size = new System.Drawing.Size(199, 23);
            this.ProgressBar1.Step = 1;
            this.ProgressBar1.TabIndex = 23;
            // 
            // txt_OPinput
            // 
            this.txt_OPinput.Location = new System.Drawing.Point(60, 38);
            this.txt_OPinput.Name = "txt_OPinput";
            this.txt_OPinput.Size = new System.Drawing.Size(100, 20);
            this.txt_OPinput.TabIndex = 26;
            // 
            // lab_scanOP
            // 
            this.lab_scanOP.AutoSize = true;
            this.lab_scanOP.Font = new System.Drawing.Font("Microsoft Sans Serif", 9.75F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.lab_scanOP.ForeColor = System.Drawing.Color.Black;
            this.lab_scanOP.Location = new System.Drawing.Point(70, 9);
            this.lab_scanOP.Name = "lab_scanOP";
            this.lab_scanOP.Size = new System.Drawing.Size(85, 16);
            this.lab_scanOP.TabIndex = 28;
            this.lab_scanOP.Text = "Scan OP No.";
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(232, 112);
            this.Controls.Add(this.lab_scanOP);
            this.Controls.Add(this.txt_OPinput);
            this.Controls.Add(this.ProgressBar1);
            this.Name = "Form1";
            this.Text = "DB Mix Page";
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        internal System.Windows.Forms.ProgressBar ProgressBar1;
        private System.Windows.Forms.TextBox txt_OPinput;
        internal System.Windows.Forms.Label lab_scanOP;
    }
}

