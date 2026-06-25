'use client';
import dynamic from 'next/dynamic';

// The model uses browser APIs (FileReader, prompt, recharts ResponsiveContainer),
// so render it client-side only.
const FleetCostModel = dynamic(() => import('../components/FleetCostModel.jsx'), {
  ssr: false,
  loading: () => (
    <div style={{ padding: 40, color: '#cdc4b2', fontFamily: 'system-ui, Arial, sans-serif' }}>
      <h1 style={{ color: '#f5b21a', letterSpacing: 1 }}>FLEET O&amp;O COST MODEL</h1>
      <p>Loading the model&hellip;</p>
    </div>
  ),
});

export default function Page() {
  return <FleetCostModel />;
}
