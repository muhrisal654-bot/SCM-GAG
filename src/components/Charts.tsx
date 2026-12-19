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
  Tooltip,
} from 'chart.js';

Chart.register(
  BarController,
  BarElement,
  DoughnutController,
  ArcElement,
  CategoryScale,
  LinearScale,
  Tooltip,
  Legend
);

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
          { label: 'Goods Issued (GI)', data: giCounts, backgroundColor: '#dc2626', borderRadius: 4 },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: { beginAtZero: true, grid: { color: '#1e293b' }, ticks: { color: '#94a3b8', stepSize: 1 } },
          x: { grid: { display: false }, ticks: { color: '#e2e8f0' } },
        },
        plugins: { legend: { labels: { color: '#e2e8f0', font: { size: 11 } } } },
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
                backgroundColor: ['#1e293b'],
                borderWidth: 0,
              },
            ],
          }
        : {
            labels: ['BALANCE', 'PLUS (+)', 'MINUS (-)'],
            datasets: [
              {
                data: [balance, plus, minus],
                backgroundColor: ['#34d399', '#fbbf24', '#fb7185'],
                borderWidth: 0,
              },
            ],
          },
      options: {
        cutout: '72%',
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: { display: false },
          tooltip: { enabled: !isEmpty },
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
          { label: 'Inventory Value (IDR)', data: values, backgroundColor: '#facc15', borderRadius: 6 },
        ],
      },
      options: {
        indexAxis: 'y',
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { grid: { color: '#1e293b' }, ticks: { color: '#94a3b8' } },
          y: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { weight: 'bold' } } },
        },
        plugins: { legend: { display: false } },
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
            borderRadius: 6,
          },
          {
            label: 'Goods Issued (GI)',
            data: giValues,
            backgroundColor: '#3b82f6',
            borderRadius: 6,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          x: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { weight: 'bold' } } },
          y: { beginAtZero: true, grid: { color: '#1e293b' }, ticks: { color: '#94a3b8' } },
        },
        plugins: {
          legend: {
            display: true,
            labels: { color: '#e2e8f0', font: { size: 11, weight: 'bold' } },
          },
          tooltip: {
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
            backgroundColor: 'rgba(59,130,246,0.55)',
            borderColor: '#3b82f6',
            borderWidth: 1,
            borderRadius: 4,
          },
          {
            label: 'Actual Achieve (%)',
            data: actualSeries,
            backgroundColor: 'rgba(250,204,21,0.85)',
            borderColor: '#facc15',
            borderWidth: 1,
            borderRadius: 4,
          },
        ],
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        scales: {
          y: { beginAtZero: true, max: 100, grid: { color: '#1e293b' }, ticks: { color: '#94a3b8' } },
          x: { grid: { display: false }, ticks: { color: '#e2e8f0', font: { weight: 'bold' } } },
        },
        plugins: { legend: { labels: { color: '#e2e8f0', font: { size: 11 } } } },
      },
    });
    return () => chart.destroy();
  }, [labels, targetSeries, actualSeries]);

  return <canvas ref={canvasRef} />;
};
