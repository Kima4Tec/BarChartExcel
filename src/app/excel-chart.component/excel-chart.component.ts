import { Component } from '@angular/core';
import * as XLSX from 'xlsx';
import { ChartConfiguration } from 'chart.js';
import { BaseChartDirective } from 'ng2-charts';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';

@Component({
  selector: 'app-excel-chart',
  standalone: true,
  imports: [CommonModule, FormsModule, BaseChartDirective],
  templateUrl: './excel-chart.component.html',
  styleUrls: ['./excel-chart.component.css']
})
export class ExcelChartComponent {
  chartData: ChartConfiguration<'bar'>['data'] = { labels: [], datasets: [] };
  chartOptions: ChartConfiguration<'bar'>['options'] = {
    responsive: true,
    plugins: { legend: { position: 'bottom', labels: { color: 'grey' } } },
    scales: {
      x: { stacked: true },
      y: { stacked: true, beginAtZero: true, ticks: { stepSize: 1 } }
    }
  };

  chartDataPerAgreement: { [key: string]: ChartConfiguration<'pie'>['data'] } = {};
  chartOptionsPie: ChartConfiguration<'pie'>['options'] = {
    responsive: true,
    plugins: { legend: { position: 'bottom', labels: { color: 'grey' } } }
  };

  fileName: string | null = null;
  jsonData: any[] = [];

  agreements = [
    { name: 'Cybersecurity', selected: false },
    { name: 'Itsupporter', selected: false },
    { name: 'Infrastruktur', selected: false },
    { name: 'Programmering', selected: false }
  ];

  onFileChange(evt: any) {
    const target: DataTransfer = <DataTransfer>(evt.target);
    if (!target.files || target.files.length !== 1) return;

    const file = target.files[0];
    this.fileName = file.name;

    const reader: FileReader = new FileReader();
    reader.onload = (e: any) => {
      const wb: XLSX.WorkBook = XLSX.read(e.target.result, { type: 'binary' });
      const ws: XLSX.WorkSheet = wb.Sheets[wb.SheetNames[0]];
      this.jsonData = XLSX.utils.sheet_to_json(ws);

      this.updateCharts(); // tegn alle diagrammer første gang
    };
    reader.readAsBinaryString(file);
  }

  filterData() {
    this.updateCharts(); // kald samme funktion når checkbokse ændres
  }

  private updateCharts() {
    if (!this.jsonData || this.jsonData.length === 0) {
      this.chartData = { labels: [], datasets: [] };
      this.chartDataPerAgreement = {};
      return;
    }

    // ---- Stakket søjle for alle brugere ----
    let redCount = 0, yellowCount = 0, greenCount = 0;

    const selectedAgreements = this.agreements
      .filter(a => a.selected)
      .map(a => a.name);

    const filteredData = selectedAgreements.length > 0
      ? this.jsonData.filter(row => selectedAgreements.includes(row['aftale: Uddannelse/speciale']))
      : this.jsonData;

    filteredData.forEach(row => {
      const value = Number(row['søgte stillinger de seneste 30 dage']) || 0;
      if (value === 0) redCount++;
      else if (value <= 3) yellowCount++;
      else greenCount++;
    });

    this.chartData = {
      labels: ['Antal brugere'],
      datasets: [
        { label: 'Ikke søgt', data: [redCount], backgroundColor: '#ef4444' },
        { label: 'Søgt ≤3', data: [yellowCount], backgroundColor: '#facc15' },
        { label: 'Søgt ≥4', data: [greenCount], backgroundColor: '#10b981' }
      ]
    };

    // ---- Pie charts for hver aftale ----
    this.agreements.forEach(agreement => {
      const dataForAgreement = this.jsonData.filter(row => row['aftale: Uddannelse/speciale'] === agreement.name);

      let red = 0, yellow = 0, green = 0;
      dataForAgreement.forEach(row => {
        const value = Number(row['søgte stillinger de seneste 30 dage']) || 0;
        if (value === 0) red++;
        else if (value <= 3) yellow++;
        else green++;
      });

      this.chartDataPerAgreement[agreement.name] = {
        labels: ['Ikke søgt', 'Søgt ≤3', 'Søgt ≥4'],
        datasets: [{
          data: [red, yellow, green],
          backgroundColor: ['#ef4444', '#facc15', '#10b981']
        }]
      };
    });
  }
}
