// "My sender accounts" for users with the Sender role: accounts they added (editable) plus
// accounts the administrator allotted to them (read-only). Admins use /admin/senders instead.
import { Navigate } from 'react-router-dom';
import { useAuth } from '@/lib/auth';
import { SendersView } from '@/pages/admin/SendersPage';

export default function MySendersPage() {
  const { isAdmin } = useAuth();
  if (isAdmin) return <Navigate to="/admin/senders" replace />;
  return <SendersView scope="mine" />;
}
