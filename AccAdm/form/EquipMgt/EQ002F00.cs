using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Text;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraEditors;
using ComLib;
using System.Net;
using System.IO;
using DevExpress.XtraReports.UI;
using DevExpress.XtraGrid.Views.Grid;
using System.Data;
using System.Data.SqlClient;





namespace AccAdm.form.EquipMgt
{
    public partial class EQ002F00 : DevExpress.XtraEditors.XtraForm
    {
        private Timer timer = new Timer();


        public EQ002F00()
        {
            InitializeComponent();

            timer.Interval = 20000; // 20초
            timer.Tick += Timer_Tick;
            timer.Start();

            LoadData(); // 시작 시 1회 조회
        }

        private void Timer_Tick(object sender, EventArgs e)
        {
            LoadData();
        }

        private void LoadData()
        {
            string connStr = "Server=112.219.157.226,55443;Database=nFree;User Id=sa;Password=nfree0820!;TrustServerCertificate=True;";
            string query = @"SELECT TOP 100 SHDTEMP, RUNTIME, RUNSTAT
                         FROM SHD_STAT
                         ORDER BY RUNTIME DESC";

            using (SqlConnection conn = new SqlConnection(connStr))
            using (SqlDataAdapter da = new SqlDataAdapter(query, conn))
            {
                DataTable dt = new DataTable();
                da.Fill(dt);

                //금일 데이터만 조회하기
                DateTime today = DateTime.Today;
                DateTime tomorrow = today.AddDays(1);

                dt.DefaultView.RowFilter =
                    $"RUNTIME >= #{today:yyyy-MM-dd}# AND RUNTIME < #{tomorrow:yyyy-MM-dd}#";

                gridControl1.DataSource = dt;
            }
        }

        private void EQ002F00_Load(object sender, EventArgs e)
        {
            timerClock.Interval = 1000;   // 1초마다 갱신
            timerClock.Start();

            SetDateTime();
        }

        private void timerClock_Tick(object sender, EventArgs e)
        {
            SetDateTime();
        }

        private void SetDateTime()
        {
            DateTime now = DateTime.Now;

            lblDate.Text = now.ToString("yyyy-MM-dd");
            lblTime.Text = now.ToString("HH:mm:ss");
        }
    }
}
