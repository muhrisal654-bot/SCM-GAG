import React, { useEffect, useRef } from 'react';
import {
  BarController,
  BarElement,
  CategoryScale,
  Chart,
  DoughnutController,
  ArcElement,
  Legend,
  LinearScale,
  LineController,
  LineElement,
  PointElement,
  Tooltip,
} from 'chart.js';

Chart.register(
  BarController,
  BarElement,
  LineController,
  LineElement,
  PointElement,
  DoughnutController,
  ArcElement,
  CategoryScale,
  LinearScale,
  Tooltip,
  Legend
);

const LIGHT_TOOLTIP = {
  backgroundColor: '#ffffff',
  titleColor: '#0f172a',
  bodyColor: '#334155',
  borderColor: '#cbd5e1',
  borderWidth: 1,
  padding: 10,
  cornerRadius: 8,
};

interface DailyTrendProps {
  dates: string[];
  grCounts: number[];
  giCounts: number[];
}

export const DailyTrendChart: React.FC<DailyTrendProps> = ({ dates, grCounts, giCounts }) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const chart = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: dates,
        datasets: [
          { label: 'Goods Receive (GR)', data: grCounts, backgroundColor: '#16a34a', borderRadius: 4 },
          { label: 'Goods Issued (GI)', data: giCounts, backgroundColor: '#0b6bcb', borderRadius: 4 },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: {
            beginAtZero: true,
            grid: { color: '#e2e8f0' },
            border: { display: false },
            ticks: { color: '#64748b', stepSize: 1, font: { size: 11 } },
          },
          x: {
            grid: { display: false },
            border: { color: '#cbd5e1' },
            ticks: { color: '#334155', font: { size: 11 } },
          },
        },
        plugins: {
          legend: { labels: { color: '#334155', font: { size: 11, weight: 'bold' }, boxWidth: 12 } },
          tooltip: LIGHT_TOOLTIP,
        },
      },
    });
    return () => chart.destroy();
  }, [dates, grCounts, giCounts]);

  return <canvas ref={canvasRef} />;
};

interface StockHealthDonutProps {
  balance: number;
  plus: number;
  minus: number;
}

export const StockHealthDonutChart: React.FC<StockHealthDonutProps> = ({
  balance,
  plus,
  minus,
}) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const isEmpty = balance + plus + minus <= 0;
    const chart = new Chart(ctx, {
      type: 'doughnut',
      data: isEmpty
        ? {
            labels: ['Belum Ada Data'],
            datasets: [
              {
                data: [1],
                backgroundColor: ['#e2e8f0'],
                borderWidth: 0,
              },
            ],
          }
        : {
            labels: ['BALANCE', 'PLUS (+)', 'MINUS (-)'],
            datasets: [
              {
                data: [balance, plus, minus],
                backgroundColor: ['#16a34a', '#d97706', '#dc2626'],
                borderWidth: 2,
                borderColor: '#ffffff',
              },
            ],
          },
      options: {
        cutout: '72%',
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { display: false },
          tooltip: { ...LIGHT_TOOLTIP, enabled: !isEmpty },
        },
      },
    });
    return () => chart.destroy();
  }, [balance, plus, minus]);

  return <canvas ref={canvasRef} />;
};

interface CategoryValProps {
  labels: string[];
  values: number[];
}

export const CategoryValChart: React.FC<CategoryValProps> = ({ labels, values }) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const chart = new Chart(ctx, {
      type: 'bar',
      data: {
        labels,
        datasets: [
          { label: 'Inventory Value (IDR)', data: values, backgroundColor: '#1f8ce6', borderRadius: 4 },
        ],
      },
      options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: {
            grid: { color: '#e2e8f0' },
            border: { display: false },
            ticks: { color: '#64748b', font: { size: 11 } },
          },
          y: {
            grid: { display: false },
            border: { color: '#cbd5e1' },
            ticks: { color: '#1e293b', font: { size: 11, weight: 'bold' } },
          },
        },
        plugins: {
          legend: { display: false },
          tooltip: LIGHT_TOOLTIP,
        },
      },
    });
    return () => chart.destroy();
  }, [labels, values]);

  return <canvas ref={canvasRef} />;
};

interface DeptGIProps {
  labels: string[];
  grValues: number[];
  giValues: number[];
}

export const DeptGIChart: React.FC<DeptGIProps> = ({ labels, grValues, giValues }) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const chart = new Chart(ctx, {
      type: 'bar',
      data: {
        labels,
        datasets: [
          {
            label: 'Goods Receive (GR)',
            data: grValues,
            backgroundColor: '#16a34a',
            borderRadius: 4,
          },
          {
            label: 'Goods Issued (GI)',
            data: giValues,
            backgroundColor: '#0b6bcb',
            borderRadius: 4,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: {
            grid: { display: false },
            border: { color: '#cbd5e1' },
            ticks: { color: '#1e293b', font: { size: 11, weight: 'bold' } },
          },
          y: {
            beginAtZero: true,
            grid: { color: '#e2e8f0' },
            border: { display: false },
            ticks: { color: '#64748b', font: { size: 11 } },
          },
        },
        plugins: {
          legend: {
            display: true,
            labels: { color: '#334155', font: { size: 11, weight: 'bold' }, boxWidth: 12 },
          },
          tooltip: {
            ...LIGHT_TOOLTIP,
            callbacks: {
              label: (item) =>
                `${item.dataset.label}: Rp ${Number(item.raw || 0).toLocaleString('id-ID')}`,
            },
          },
        },
      },
    });
    return () => chart.destroy();
  }, [labels, grValues, giValues]);

  return <canvas ref={canvasRef} />;
};

interface LeadTimeSLAProps {
  labels: string[];
  targetSeries: number[];
  actualSeries: number[];
}

export const LeadTimeSLAChart: React.FC<LeadTimeSLAProps> = ({
  labels,
  targetSeries,
  actualSeries,
}) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const chart = new Chart(ctx, {
      type: 'bar',
      data: {
        labels,
        datasets: [
          {
            label: 'Target SLA (%)',
            data: targetSeries,
            backgroundColor: '#bfdbfe',
            borderColor: '#1f8ce6',
            borderWidth: 1,
            borderRadius: 4,
          },
          {
            label: 'Actual Achieve (%)',
            data: actualSeries,
            backgroundColor: '#0b6bcb',
            borderColor: '#0a58a8',
            borderWidth: 1,
            borderRadius: 4,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: {
            beginAtZero: true,
            max: 100,
            grid: { color: '#e2e8f0' },
            border: { display: false },
            ticks: {
              color: '#64748b',
              font: { size: 11 },
              callback: (v) => `${v}%`,
            },
          },
          x: {
            grid: { display: false },
            border: { color: '#cbd5e1' },
            ticks: { color: '#1e293b', font: { size: 11, weight: 'bold' } },
          },
        },
        plugins: {
          legend: { labels: { color: '#334155', font: { size: 11, weight: 'bold' }, boxWidth: 12 } },
          tooltip: LIGHT_TOOLTIP,
        },
      },
    });
    return () => chart.destroy();
  }, [labels, targetSeries, actualSeries]);

  return <canvas ref={canvasRef} />;
};

interface FastSlowDeadProps {
  fastSkuPct: number;
  slowSkuPct: number;
  deadSkuPct: number;
  fastValPct: number;
  slowValPct: number;
  deadValPct: number;
}

export const FastSlowDeadBarChart: React.FC<FastSlowDeadProps> = ({
  fastSkuPct,
  slowSkuPct,
  deadSkuPct,
  fastValPct,
  slowValPct,
  deadValPct,
}) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const chart = new Chart(ctx, {
      type: 'bar',
      data: {
        labels: ['% Qty SKU', '% Value (Rp)'],
        datasets: [
          {
            label: 'Fast Moving',
            data: [fastSkuPct, fastValPct],
            backgroundColor: '#0d9488',
            borderRadius: 3,
          },
          {
            label: 'Slow Moving',
            data: [slowSkuPct, slowValPct],
            backgroundColor: '#d97706',
            borderRadius: 3,
          },
          {
            label: 'Dead Stock',
            data: [deadSkuPct, deadValPct],
            backgroundColor: '#dc2626',
            borderRadius: 3,
          },
        ],
      },
      options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: {
            stacked: true,
            max: 100,
            grid: { color: '#e2e8f0' },
            border: { display: false },
            ticks: { color: '#64748b', font: { size: 11 }, callback: (v) => `${v}%` },
          },
          y: {
            stacked: true,
            grid: { display: false },
            border: { color: '#cbd5e1' },
            ticks: { color: '#1e293b', font: { size: 11, weight: 'bold' } },
          },
        },
        plugins: {
          legend: {
            position: 'top',
            align: 'end',
            labels: { color: '#334155', font: { size: 11, weight: 'bold' }, boxWidth: 12 },
          },
          tooltip: {
            ...LIGHT_TOOLTIP,
            callbacks: {
              label: (item) => `${item.dataset.label}: ${Number(item.raw || 0).toFixed(1)}%`,
            },
          },
        },
      },
    });
    return () => chart.destroy();
  }, [fastSkuPct, slowSkuPct, deadSkuPct, fastValPct, slowValPct, deadValPct]);

  return <canvas ref={canvasRef} />;
};

interface AbcParetoProps {
  valPcts: number[];
  cumPcts: number[];
}

export const AbcParetoChart: React.FC<AbcParetoProps> = ({ valPcts, cumPcts }) => {
  const canvasRef = useRef<HTMLCanvasElement>(null);

  useEffect(() => {
    const ctx = canvasRef.current?.getContext('2d');
    if (!ctx) return;
    const chart = new Chart(ctx, {
      data: {
        labels: ['Kelas A (High Value)', 'Kelas B (Medium)', 'Kelas C (Low Value)'],
        datasets: [
          {
            type: 'bar',
            label: 'Nilai Stok (%)',
            data: valPcts,
            backgroundColor: ['#1e3a8a', '#0d9488', '#d97706'],
            borderRadius: 4,
            order: 2,
          },
          {
            type: 'line',
            label: 'Kumulatif (%)',
            data: cumPcts,
            borderColor: '#ea580c',
            backgroundColor: '#ea580c',
            borderWidth: 2.5,
            pointRadius: 4,
            tension: 0.2,
            order: 1,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: {
            beginAtZero: true,
            max: 100,
            grid: { color: '#e2e8f0' },
            border: { display: false },
            ticks: { color: '#64748b', font: { size: 11 }, callback: (v) => `${v}%` },
          },
          x: {
            grid: { display: false },
            border: { color: '#cbd5e1' },
            ticks: { color: '#1e293b', font: { size: 11, weight: 'bold' } },
          },
        },
        plugins: {
          legend: { labels: { color: '#334155', font: { size: 11, weight: 'bold' }, boxWidth: 12 } },
          tooltip: {
            ...LIGHT_TOOLTIP,
            callbacks: {
              label: (item) => `${item.dataset.label}: ${Number(item.raw || 0).toFixed(1)}%`,
            },
          },
        },
      },
    });
    return () => chart.destroy();
  }, [valPcts, cumPcts]);

  return <canvas ref={canvasRef} />;
};
