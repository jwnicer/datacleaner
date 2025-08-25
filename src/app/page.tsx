import { DataDoctorWorkspace } from '@/components/data-doctor/data-doctor-workspace';
import { Header } from '@/components/header';

export default function Home() {
  return (
    <div className="flex flex-col min-h-screen bg-background">
      <Header />
      <main className="flex-1 container mx-auto p-4 md:p-8">
        <DataDoctorWorkspace />
      </main>
    </div>
  );
}
