import { useEffect, useState } from "react";
import { Navigate, useLocation } from "react-router-dom";
import { authSessionUser } from "./apiAuth";
import { useAuth } from "./AuthContext";
import { canAccessModule } from "./permissions";

export default function ProtectedRoute({ children, moduleCode = "", allowedRoles = [] }) {
  const { isAuthenticated, user, accessToken, setSession } = useAuth();
  const location = useLocation();
  const sinAcceso = Boolean(moduleCode && Array.isArray(user?.access) && !canAccessModule(user, moduleCode));
  // Modulo que no esta en los accesos guardados: antes de mandar al inicio se releen del backend una vez,
  // por si se asigno (o se creo) despues de cargar la pagina.
  const [revisado, setRevisado] = useState("");

  useEffect(() => {
    if (!sinAcceso || !accessToken || revisado === moduleCode) {
      return undefined;
    }
    let vigente = true;
    authSessionUser(accessToken).then((fresh) => {
      if (!vigente) return;
      if (fresh && Array.isArray(fresh.access)) {
        setSession(accessToken, fresh);
      }
      setRevisado(moduleCode);
    });
    return () => {
      vigente = false;
    };
    // setSession cambia en cada render del AuthProvider; basta con reaccionar al modulo y al acceso.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sinAcceso, accessToken, moduleCode, revisado]);

  if (!isAuthenticated) {
    return <Navigate to="/login" replace state={{ from: location }} />;
  }

  // Sesion guardada antes de que el backend enviara los accesos: AuthProvider la esta renovando.
  if (!Array.isArray(user?.access)) {
    return null;
  }

  if (user?.must_change_password && location.pathname !== "/change-password") {
    return <Navigate to="/change-password" replace />;
  }

  if (sinAcceso) {
    return revisado === moduleCode ? <Navigate to="/" replace /> : null;
  }

  if (allowedRoles.length && !allowedRoles.includes(user?.role || "")) {
    return <Navigate to="/" replace />;
  }

  return children;
}
