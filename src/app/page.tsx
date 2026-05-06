'use client'

import Image from 'next/image'
import {
  Target,
  Users,
  Briefcase,
  BarChart3,
  Database,
  Shield,
  Rocket,
  CalendarDays,
  AlertTriangle,
  CheckCircle2,
  ChevronRight,
  Building2,
  FileText,
  LayoutDashboard,
  Handshake,
  Server,
  Globe,
  Code2,
  Layers,
  Clock,
  TrendingUp,
  Lock,
  Zap,
  ArrowRight,
  CircleDot,
} from 'lucide-react'
import {
  Card,
  CardContent,
  CardDescription,
  CardHeader,
  CardTitle,
} from '@/components/ui/card'
import { Badge } from '@/components/ui/badge'
import { Tabs, TabsContent, TabsList, TabsTrigger } from '@/components/ui/tabs'
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from '@/components/ui/table'
import { Alert, AlertDescription, AlertTitle } from '@/components/ui/alert'
import {
  Accordion,
  AccordionContent,
  AccordionItem,
  AccordionTrigger,
} from '@/components/ui/accordion'
import { Separator } from '@/components/ui/separator'
import { Progress } from '@/components/ui/progress'

/* ------------------------------------------------------------------ */
/*  DATA                                                              */
/* ------------------------------------------------------------------ */

const painPoints = [
  {
    title: 'PTA Maître',
    icon: FileText,
    detail: '35 onglets, 267 activités, 28 membres — difficile à maintenir',
    color: 'text-red-600',
    bg: 'bg-red-50 dark:bg-red-950/40',
  },
  {
    title: 'Suivi des Partenariats',
    icon: Handshake,
    detail: '33 MOU/Projets, 26 champs — aucun croisement de données',
    color: 'text-orange-600',
    bg: 'bg-orange-50 dark:bg-orange-950/40',
  },
  {
    title: 'Pas de collaboration en temps réel',
    icon: Users,
    detail: 'Fichiers Excel statiques, aucun travail simultané',
    color: 'text-amber-600',
    bg: 'bg-amber-50 dark:bg-amber-950/40',
  },
  {
    title: 'Pas de contrôle d\'accès',
    icon: Lock,
    detail: 'Absence de gestion des rôles et permissions',
    color: 'text-yellow-600',
    bg: 'bg-yellow-50 dark:bg-yellow-950/40',
  },
  {
    title: 'Problèmes de contrôle de version',
    icon: Database,
    detail: 'Versions multiples, historique de modifications perdu',
    color: 'text-rose-600',
    bg: 'bg-rose-50 dark:bg-rose-950/40',
  },
]

const modules = [
  {
    id: 'pta',
    title: 'Gestion PTA',
    subtitle: 'Plan de Travail Annuel',
    icon: Target,
    color: 'text-emerald-700',
    iconBg: 'bg-emerald-100 dark:bg-emerald-900/50',
    borderColor: 'border-emerald-200 dark:border-emerald-800',
    features: [
      '28 PTA individuels avec 23 champs chacun',
      '5 axes stratégiques (Renforcement capacités, Services membres, Partenariats, Gouvernance, Données/Numérique)',
      '14 domaines ACBF avec ~72 livrables',
      '6 statuts (Non démarré, En cours, Réalisé, En retard, Suspendu, À reprogrammer)',
      '3 niveaux de priorité (Haute, Moyenne, Basse)',
      'Suivi d\'avancement par %, indicateur de performance, source de vérification',
      'Gantt interactif Avril–Décembre 2026',
      'Matrice RACI institutionnelle (72 entrées)',
    ],
  },
  {
    id: 'partenariats',
    title: 'Suivi des Partenariats',
    subtitle: 'MOU / Projets',
    icon: Handshake,
    color: 'text-teal-700',
    iconBg: 'bg-teal-100 dark:bg-teal-900/50',
    borderColor: 'border-teal-200 dark:border-teal-800',
    features: [
      '33 partenariats (24 MOU + 9 Projets)',
      '26 champs de données (Nature, Codification, Organisation, Sigle, Objet, Type, Axe stratégique…)',
      'Codification automatique : MOUYYYYMMDDsigle',
      'Rattachement aux axes stratégiques et activités PTA',
      'Suivi de l\'avancement (achevé / pas achevé)',
      'Gestion des documents liés',
    ],
  },
  {
    id: 'refdata',
    title: 'Données de Référence',
    subtitle: 'Référentiels',
    icon: Database,
    color: 'text-amber-700',
    iconBg: 'bg-amber-100 dark:bg-amber-900/50',
    borderColor: 'border-amber-200 dark:border-amber-800',
    features: [
      'Référentiel équipe AAEA (28 membres : code, nom, poste, direction, supérieur)',
      '3 départements (Cabinet DEx, DSMP, DAF)',
      'Référentiel ACBF (14 domaines, livrables)',
      'Axes stratégiques (5 axes avec indicateurs)',
      'Listes déroulantes prédéfinies (statuts, priorités, natures, types)',
    ],
  },
  {
    id: 'dashboard',
    title: 'Tableau de Bord et Reporting',
    subtitle: 'KPIs & Visualisation',
    icon: LayoutDashboard,
    color: 'text-orange-700',
    iconBg: 'bg-orange-100 dark:bg-orange-900/50',
    borderColor: 'border-orange-200 dark:border-orange-800',
    features: [
      'KPIs globaux (267 activités, taux d\'avancement, répartition par statut/priorité)',
      'Breakdown par direction (Cabinet DEx : 87, DSMP : 90, DAF : 90)',
      'Breakdown par axe stratégique (AXE 1 : 34, AXE 2 : 39, AXE 3 : 21, AXE 4 : 101, AXE 5 : 62)',
      'Breakdown par domaine ACBF (14 domaines)',
      'Gantt consolidé interactif',
      'Export Excel / PDF',
      'Alertes et notifications',
    ],
  },
]

const techStack = [
  { name: 'Framework', value: 'Next.js 16 (App Router)', icon: Globe },
  { name: 'Langage', value: 'TypeScript 5', icon: Code2 },
  { name: 'Interface', value: 'Tailwind CSS 4 + shadcn/ui', icon: Layers },
  { name: 'Base de données', value: 'Prisma ORM + SQLite', icon: Database },
  { name: 'State client', value: 'Zustand', icon: Zap },
  { name: 'State serveur', value: 'TanStack Query', icon: Server },
  { name: 'Authentification', value: 'NextAuth.js v4', icon: Shield },
  { name: 'Graphiques', value: 'Recharts', icon: BarChart3 },
]

const dbTables = [
  {
    name: 'Members',
    color: 'bg-emerald-600',
    fields: ['id', 'code', 'name', 'poste', 'direction', 'superior', 'email', 'departement'],
  },
  {
    name: 'Activities',
    color: 'bg-teal-600',
    fields: ['id', 'code', 'member_id', 'axe', 'acbf_domain', 'status', 'priority', 'dates', 'avancement'],
  },
  {
    name: 'Partnerships',
    color: 'bg-amber-600',
    fields: ['id', 'nature', 'codification', 'organization', 'sigle', 'objet', 'axe_strategique', 'avancement'],
  },
  {
    name: 'ACBF_Domains',
    color: 'bg-orange-600',
    fields: ['id', 'code', 'name', 'livrables', 'description'],
  },
  {
    name: 'Strategic_Axes',
    color: 'bg-rose-600',
    fields: ['id', 'code', 'name', 'description', 'indicateurs'],
  },
  {
    name: 'RACI',
    color: 'bg-violet-600',
    fields: ['id', 'livrable_id', 'responsable', 'autorite', 'contributeur', 'informe'],
  },
]

const phases = [
  {
    phase: 'Phase 1',
    title: 'Fondations + Données réf.',
    duration: '3 semaines',
    progress: 0,
    color: 'bg-emerald-500',
    borderColor: 'border-emerald-300',
    items: ['Architecture de base', 'Authentification', 'Référentiels (équipe, ACBF, axes)'],
  },
  {
    phase: 'Phase 2',
    title: 'PTA Management',
    duration: '4 semaines',
    progress: 0,
    color: 'bg-teal-500',
    borderColor: 'border-teal-300',
    items: ['CRUD activités', 'Gantt interactif', 'Matrice RACI', 'Filtres & recherche'],
  },
  {
    phase: 'Phase 3',
    title: 'Partenariats + Dashboard',
    duration: '3 semaines',
    progress: 0,
    color: 'bg-amber-500',
    borderColor: 'border-amber-300',
    items: ['Module partenariats', 'Tableau de bord', 'KPIs & graphiques'],
  },
  {
    phase: 'Phase 4',
    title: 'Auth + Rôles + Exports',
    duration: '2 semaines',
    progress: 0,
    color: 'bg-orange-500',
    borderColor: 'border-orange-300',
    items: ['Rôles & permissions', 'Export Excel/PDF', 'Notifications'],
  },
  {
    phase: 'Phase 5',
    title: 'Tests + Déploiement',
    duration: '2 semaines',
    progress: 0,
    color: 'bg-rose-500',
    borderColor: 'border-rose-300',
    items: ['Tests end-to-end', 'Formation utilisateurs', 'Déploiement production'],
  },
]

const risks = [
  {
    risque: 'Adoption lente',
    probabilite: 'Moyenne',
    impact: 'Élevé',
    mitigation: 'Formation + accompagnement',
    probColor: 'bg-amber-100 text-amber-800',
    impactColor: 'bg-red-100 text-red-800',
  },
  {
    risque: 'Données de mauvaise qualité',
    probabilite: 'Moyenne',
    impact: 'Moyen',
    mitigation: 'Validation + contrôles',
    probColor: 'bg-amber-100 text-amber-800',
    impactColor: 'bg-amber-100 text-amber-800',
  },
  {
    risque: 'Évolution des besoins',
    probabilite: 'Haute',
    impact: 'Moyen',
    mitigation: 'Architecture modulaire',
    probColor: 'bg-red-100 text-red-800',
    impactColor: 'bg-amber-100 text-amber-800',
  },
  {
    risque: 'Problèmes de performance',
    probabilite: 'Faible',
    impact: 'Élevé',
    mitigation: 'Optimisation progressive',
    probColor: 'bg-emerald-100 text-emerald-800',
    impactColor: 'bg-red-100 text-red-800',
  },
]

const recommandations = [
  {
    title: 'Approche progressive (Phased Rollout)',
    icon: Rocket,
    color: 'text-emerald-700',
    iconBg: 'bg-emerald-100 dark:bg-emerald-900/50',
    borderColor: 'border-l-emerald-500',
    items: [
      { phase: 'Phase 1 (Mois 1-2)', detail: 'Module Données Référence + Module PTA (lecture)' },
      { phase: 'Phase 2 (Mois 2-3)', detail: 'Module PTA complet (CRUD) + Tableau de bord' },
      { phase: 'Phase 3 (Mois 3-4)', detail: 'Module Partenariats + Exports + Auth' },
      { phase: 'Phase 4 (Mois 4-5)', detail: 'Notifications + Alertes + Optimisations' },
    ],
  },
  {
    title: 'Gestion du changement',
    icon: Users,
    color: 'text-teal-700',
    iconBg: 'bg-teal-100 dark:bg-teal-900/50',
    borderColor: 'border-l-teal-500',
    items: [
      { phase: 'Formation', detail: 'Formation des 28 utilisateurs' },
      { phase: 'Migration', detail: 'Migration progressive depuis Excel' },
      { phase: 'Double saisie', detail: 'Période de double saisie pour validation' },
    ],
  },
  {
    title: 'Sécurité et rôles',
    icon: Shield,
    color: 'text-amber-700',
    iconBg: 'bg-amber-100 dark:bg-amber-900/50',
    borderColor: 'border-l-amber-500',
    items: [
      { phase: '3 profils', detail: 'Admin (DEX), Manager (DSMP, DAF), Lecteur (équipe)' },
      { phase: 'Contrôle d\'accès', detail: 'Contrôle d\'accès par direction' },
      { phase: 'Audit', detail: 'Journal d\'audit des modifications' },
    ],
  },
  {
    title: 'Scalabilité',
    icon: TrendingUp,
    color: 'text-orange-700',
    iconBg: 'bg-orange-100 dark:bg-orange-900/50',
    borderColor: 'border-l-orange-500',
    items: [
      { phase: 'Modulaire', detail: 'Architecture modulaire pour ajouter d\'autres modules' },
      { phase: 'API REST', detail: 'API REST pour intégrations futures' },
      { phase: 'Interopérabilité', detail: 'Export/import Excel pour interopérabilité' },
    ],
  },
]

/* ------------------------------------------------------------------ */
/*  HELPER COMPONENTS                                                  */
/* ------------------------------------------------------------------ */

function SectionHeading({
  number,
  title,
  subtitle,
}: {
  number: string
  title: string
  subtitle?: string
}) {
  return (
    <div className="mb-10 flex items-start gap-4">
      <span className="flex h-12 w-12 shrink-0 items-center justify-center rounded-xl bg-gradient-to-br from-amber-500 to-orange-600 text-lg font-bold text-white shadow-md">
        {number}
      </span>
      <div>
        <h2 className="text-2xl font-bold tracking-tight sm:text-3xl">{title}</h2>
        {subtitle && (
          <p className="mt-1 text-muted-foreground">{subtitle}</p>
        )}
      </div>
    </div>
  )
}

/* ------------------------------------------------------------------ */
/*  MAIN PAGE                                                          */
/* ------------------------------------------------------------------ */

export default function Home() {
  return (
    <div className="min-h-screen flex flex-col bg-background text-foreground">
      {/* ========== HERO ========== */}
      <header className="relative overflow-hidden bg-gradient-to-br from-slate-900 via-slate-800 to-amber-900">
        <div className="pointer-events-none absolute inset-0 bg-[radial-gradient(ellipse_at_top_right,_var(--tw-gradient-stops))] from-amber-500/20 via-transparent to-transparent" />
        <div className="pointer-events-none absolute -bottom-24 -left-24 h-72 w-72 rounded-full bg-amber-500/10 blur-3xl" />
        <div className="pointer-events-none absolute -top-24 -right-24 h-72 w-72 rounded-full bg-orange-500/10 blur-3xl" />

        <div className="relative mx-auto max-w-5xl px-6 py-20 text-center sm:py-28">
          <Badge className="mb-6 border-amber-400/30 bg-amber-500/10 px-4 py-1.5 text-amber-300">
            Version 1.0 — Avril 2026
          </Badge>

          <h1 className="text-3xl font-extrabold leading-tight tracking-tight text-white sm:text-5xl lg:text-6xl">
            Cahier des Charges
            <br />
            <span className="bg-gradient-to-r from-amber-400 to-orange-400 bg-clip-text text-transparent">
              Application PTA Manager AAEA
            </span>
          </h1>

          <p className="mx-auto mt-6 max-w-2xl text-base leading-relaxed text-slate-300 sm:text-lg">
            Spécification fonctionnelle et technique pour la digitalisation de la
            gestion stratégique de l&apos;AAEA — Association Africaine de l&apos;Eau et de
            l&apos;Assainissement
          </p>

          <div className="mt-10 flex flex-wrap items-center justify-center gap-3">
            <Badge variant="outline" className="border-slate-600 text-slate-300">
              <Building2 className="mr-1.5 h-3.5 w-3.5" />
              AAEA
            </Badge>
            <Badge variant="outline" className="border-slate-600 text-slate-300">
              <FileText className="mr-1.5 h-3.5 w-3.5" />
              267 activités
            </Badge>
            <Badge variant="outline" className="border-slate-600 text-slate-300">
              <Users className="mr-1.5 h-3.5 w-3.5" />
              28 membres
            </Badge>
            <Badge variant="outline" className="border-slate-600 text-slate-300">
              <Handshake className="mr-1.5 h-3.5 w-3.5" />
              33 partenariats
            </Badge>
          </div>
        </div>
      </header>

      {/* ========== MAIN CONTENT ========== */}
      <main className="flex-1">
        {/* ---- SECTION 1: CONTEXTE ET OBJECTIFS ---- */}
        <section className="border-b bg-muted/30 py-16 sm:py-20">
          <div className="mx-auto max-w-5xl px-6">
            <SectionHeading
              number="1"
              title="Contexte et Objectifs"
              subtitle="Pourquoi cette application ?"
            />

            <div className="mb-10 rounded-xl border bg-card p-6 shadow-sm sm:p-8">
              <div className="flex items-start gap-4">
                <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-amber-100 dark:bg-amber-900/40">
                  <Building2 className="h-5 w-5 text-amber-700" />
                </div>
                <div>
                  <h3 className="font-semibold">
                    L&apos;AAEA — Association Africaine de l&apos;Eau et de l&apos;Assainissement
                  </h3>
                  <p className="mt-2 text-sm leading-relaxed text-muted-foreground">
                    L&apos;AAEA coordonne les actions de ses 28 membres répartis dans 3
                    départements (Cabinet DEx, DSMP, DAF) autour d&apos;un Plan de
                    Travail Annuel (PTA) structuré en 5 axes stratégiques et 14
                    domaines ACBF. Aujourd&apos;hui, toute la gestion opérationnelle
                    repose sur des fichiers Excel complexes qui atteignent leurs
                    limites.
                  </p>
                </div>
              </div>
            </div>

            <h3 className="mb-5 text-lg font-semibold flex items-center gap-2">
              <AlertTriangle className="h-5 w-5 text-red-500" />
              Points de douleur identifiés
            </h3>

            <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
              {painPoints.map((p) => (
                <Card key={p.title} className="gap-3 border shadow-sm">
                  <CardHeader className="pb-0">
                    <div className="flex items-center gap-3">
                      <div className={`flex h-9 w-9 items-center justify-center rounded-lg ${p.bg}`}>
                        <p.icon className={`h-4 w-4 ${p.color}`} />
                      </div>
                      <CardTitle className="text-base">{p.title}</CardTitle>
                    </div>
                  </CardHeader>
                  <CardContent>
                    <p className="text-sm text-muted-foreground">{p.detail}</p>
                  </CardContent>
                </Card>
              ))}
            </div>

            <Separator className="my-10" />

            <div className="rounded-xl border border-emerald-200 bg-emerald-50 p-6 dark:border-emerald-900 dark:bg-emerald-950/30 sm:p-8">
              <h3 className="mb-4 text-lg font-semibold flex items-center gap-2 text-emerald-800 dark:text-emerald-300">
                <CheckCircle2 className="h-5 w-5" />
                Objectifs de l&apos;application
              </h3>
              <ul className="grid gap-3 sm:grid-cols-2">
                {[
                  'Centraliser la gestion du PTA dans une interface web unifiée',
                  'Remplacer les 35 onglets Excel par un système relationnel',
                  'Permettre la collaboration en temps réel entre 28 utilisateurs',
                  'Automatiser le suivi des indicateurs de performance',
                  'Fournir un tableau de bord avec KPIs en temps réel',
                  'Sécuriser les données avec contrôle d\'accès par rôle',
                  'Assurer la traçabilité complète des modifications',
                  'Faciliter l\'export et le reporting vers Excel / PDF',
                ].map((obj, i) => (
                  <li key={i} className="flex items-start gap-2 text-sm">
                    <ArrowRight className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600" />
                    <span>{obj}</span>
                  </li>
                ))}
              </ul>
            </div>
          </div>
        </section>

        {/* ---- SECTION 2: PÉRIMÈTRE FONCTIONNEL ---- */}
        <section className="py-16 sm:py-20">
          <div className="mx-auto max-w-5xl px-6">
            <SectionHeading
              number="2"
              title="Périmètre Fonctionnel"
              subtitle="Les 4 modules cœur de l'application"
            />

            <Tabs defaultValue="pta" className="w-full">
              <TabsList className="mb-6 flex-wrap h-auto gap-1 bg-muted p-1">
                {modules.map((m) => (
                  <TabsTrigger
                    key={m.id}
                    value={m.id}
                    className="flex items-center gap-1.5 data-[state=active]:shadow-sm"
                  >
                    <m.icon className="h-4 w-4 hidden sm:inline-block" />
                    {m.title}
                  </TabsTrigger>
                ))}
              </TabsList>

              {modules.map((m) => (
                <TabsContent key={m.id} value={m.id}>
                  <Card className={`border-l-4 ${m.borderColor}`}>
                    <CardHeader>
                      <div className="flex items-center gap-4">
                        <div className={`flex h-12 w-12 items-center justify-center rounded-xl ${m.iconBg}`}>
                          <m.icon className={`h-6 w-6 ${m.color}`} />
                        </div>
                        <div>
                          <CardTitle className="text-xl">{m.title}</CardTitle>
                          <CardDescription>{m.subtitle}</CardDescription>
                        </div>
                      </div>
                    </CardHeader>
                    <CardContent>
                      <ul className="grid gap-3 sm:grid-cols-2">
                        {m.features.map((f, i) => (
                          <li key={i} className="flex items-start gap-2 text-sm">
                            <CircleDot className={`mt-0.5 h-4 w-4 shrink-0 ${m.color}`} />
                            <span>{f}</span>
                          </li>
                        ))}
                      </ul>
                    </CardContent>
                  </Card>
                </TabsContent>
              ))}
            </Tabs>
          </div>
        </section>

        {/* ---- SECTION 3: ARCHITECTURE TECHNIQUE ---- */}
        <section className="border-t bg-muted/30 py-16 sm:py-20">
          <div className="mx-auto max-w-5xl px-6">
            <SectionHeading
              number="3"
              title="Architecture Technique"
              subtitle="Stack technologique et schéma de base de données"
            />

            {/* Architecture Diagram */}
            <Card className="mb-10 overflow-hidden">
              <CardHeader>
                <CardTitle className="flex items-center gap-2">
                  <Server className="h-5 w-5 text-amber-600" />
                  Vue d&apos;ensemble de l&apos;architecture
                </CardTitle>
                <CardDescription>
                  Architecture en couches : Frontend → API → Base de données
                </CardDescription>
              </CardHeader>
              <CardContent>
                <div className="relative overflow-hidden rounded-lg border bg-muted/50">
                  <Image
                    src="/architecture_diagram.png"
                    alt="Architecture technique de l'application PTA Manager"
                    width={1344}
                    height={768}
                    className="mx-auto w-full h-auto object-contain"
                  />
                </div>
              </CardContent>
            </Card>

            {/* Tech Stack */}
            <h3 className="mb-5 text-lg font-semibold flex items-center gap-2">
              <Layers className="h-5 w-5 text-amber-600" />
              Stack Technologique
            </h3>

            <div className="mb-10 grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
              {techStack.map((t) => (
                <Card key={t.name} className="gap-3 py-4">
                  <CardContent className="flex items-center gap-3 px-4">
                    <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-lg bg-amber-100 dark:bg-amber-900/40">
                      <t.icon className="h-5 w-5 text-amber-700" />
                    </div>
                    <div className="min-w-0">
                      <p className="text-xs font-medium text-muted-foreground">
                        {t.name}
                      </p>
                      <p className="text-sm font-semibold truncate">{t.value}</p>
                    </div>
                  </CardContent>
                </Card>
              ))}
            </div>

            {/* Database Schema */}
            <h3 className="mb-5 text-lg font-semibold flex items-center gap-2">
              <Database className="h-5 w-5 text-amber-600" />
              Schéma de la Base de Données
            </h3>

            <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-3">
              {dbTables.map((t) => (
                <Card key={t.name} className="gap-2 py-4">
                  <CardHeader className="pb-0 px-4">
                    <div className="flex items-center gap-2">
                      <div className={`h-3 w-3 rounded-full ${t.color}`} />
                      <CardTitle className="text-sm font-bold">{t.name}</CardTitle>
                    </div>
                  </CardHeader>
                  <CardContent className="px-4">
                    <div className="flex flex-wrap gap-1.5">
                      {t.fields.map((f) => (
                        <Badge
                          key={f}
                          variant="secondary"
                          className="font-mono text-xs"
                        >
                          {f}
                        </Badge>
                      ))}
                    </div>
                  </CardContent>
                </Card>
              ))}
            </div>
          </div>
        </section>

        {/* ---- SECTION 4: RECOMMANDATIONS STRATÉGIQUES ---- */}
        <section className="py-16 sm:py-20">
          <div className="mx-auto max-w-5xl px-6">
            <SectionHeading
              number="4"
              title="Recommandations Stratégiques"
              subtitle="Bonnes pratiques pour le succès du projet"
            />

            <div className="grid gap-6 lg:grid-cols-2">
              {recommandations.map((r) => (
                <Alert
                  key={r.title}
                  className={`border-l-4 ${r.borderColor} py-5`}
                >
                  <r.icon className={`h-5 w-5 ${r.color}`} />
                  <AlertTitle className="text-base font-semibold mb-3">
                    {r.title}
                  </AlertTitle>
                  <AlertDescription>
                    <div className="space-y-2">
                      {r.items.map((item, i) => (
                        <div
                          key={i}
                          className="flex items-start gap-2 rounded-md bg-muted/50 p-2.5"
                        >
                          <ChevronRight className="mt-0.5 h-3.5 w-3.5 shrink-0 text-muted-foreground" />
                          <div>
                            <span className="text-xs font-semibold">{item.phase}</span>
                            <p className="text-sm text-muted-foreground">
                              {item.detail}
                            </p>
                          </div>
                        </div>
                      ))}
                    </div>
                  </AlertDescription>
                </Alert>
              ))}
            </div>
          </div>
        </section>

        {/* ---- SECTION 5: PLANNING ESTIMÉ ---- */}
        <section className="border-t bg-muted/30 py-16 sm:py-20">
          <div className="mx-auto max-w-5xl px-6">
            <SectionHeading
              number="5"
              title="Planning Estimé"
              subtitle="Roadmap de développement sur 14 semaines"
            />

            <div className="mb-8 rounded-xl border bg-card p-6 shadow-sm">
              <div className="flex items-center gap-3 mb-1">
                <Clock className="h-5 w-5 text-amber-600" />
                <h3 className="font-semibold">Durée totale estimée</h3>
              </div>
              <p className="text-3xl font-extrabold text-amber-700">14 semaines</p>
              <p className="text-sm text-muted-foreground">soit environ 3,5 mois</p>
            </div>

            <div className="space-y-4">
              {phases.map((p, i) => (
                <Card key={p.phase} className="gap-4 py-4">
                  <CardContent className="flex flex-col gap-4 sm:flex-row sm:items-center px-6">
                    <div className="flex items-center gap-3 sm:w-48 shrink-0">
                      <div className={`flex h-10 w-10 items-center justify-center rounded-lg ${p.color} text-white text-sm font-bold`}>
                        {i + 1}
                      </div>
                      <div>
                        <p className="font-semibold text-sm">{p.phase}</p>
                        <p className="text-xs text-muted-foreground">{p.title}</p>
                      </div>
                    </div>
                    <div className="flex-1 min-w-0">
                      <div className="mb-1.5 flex items-center justify-between text-xs text-muted-foreground">
                        <span>{p.duration}</span>
                      </div>
                      <div className="h-2 w-full rounded-full bg-muted">
                        <div
                          className={`h-2 rounded-full ${p.color} transition-all`}
                          style={{ width: `${((i + 1) / phases.length) * 100}%` }}
                        />
                      </div>
                    </div>
                    <div className="flex flex-wrap gap-1.5 sm:w-56 shrink-0">
                      {p.items.map((item) => (
                        <Badge
                          key={item}
                          variant="outline"
                          className="text-xs whitespace-nowrap"
                        >
                          {item}
                        </Badge>
                      ))}
                    </div>
                  </CardContent>
                </Card>
              ))}
            </div>
          </div>
        </section>

        {/* ---- SECTION 6: RISQUES ET MITIGATIONS ---- */}
        <section className="py-16 sm:py-20">
          <div className="mx-auto max-w-5xl px-6">
            <SectionHeading
              number="6"
              title="Risques et Mitigations"
              subtitle="Identification et gestion proactive des risques"
            />

            <Card>
              <CardContent className="p-0">
                <Table>
                  <TableHeader>
                    <TableRow className="bg-muted/50">
                      <TableHead className="font-semibold">Risque</TableHead>
                      <TableHead className="font-semibold">Probabilité</TableHead>
                      <TableHead className="font-semibold">Impact</TableHead>
                      <TableHead className="font-semibold">Mitigation</TableHead>
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {risks.map((r, i) => (
                      <TableRow key={i}>
                        <TableCell className="font-medium">{r.risque}</TableCell>
                        <TableCell>
                          <Badge
                            variant="secondary"
                            className={`text-xs ${r.probColor}`}
                          >
                            {r.probabilite}
                          </Badge>
                        </TableCell>
                        <TableCell>
                          <Badge
                            variant="secondary"
                            className={`text-xs ${r.impactColor}`}
                          >
                            {r.impact}
                          </Badge>
                        </TableCell>
                        <TableCell className="text-muted-foreground">
                          {r.mitigation}
                        </TableCell>
                      </TableRow>
                    ))}
                  </TableBody>
                </Table>
              </CardContent>
            </Card>

            <Separator className="my-10" />

            {/* FAQ / Complementary info */}
            <Accordion type="single" collapsible className="w-full">
              <AccordionItem value="resume">
                <AccordionTrigger className="text-base font-semibold">
                  Résumé exécutif
                </AccordionTrigger>
                <AccordionContent>
                  <div className="rounded-lg bg-muted/50 p-5 text-sm leading-relaxed space-y-3">
                    <p>
                      Le projet PTA Manager vise à transformer la gestion stratégique
                      de l&apos;AAEA en remplaçant un écosystème de fichiers Excel
                      complexes par une application web moderne, sécurisée et
                      collaborative.
                    </p>
                    <p>
                      Avec <strong>267 activités</strong> à suivre sur{' '}
                      <strong>5 axes stratégiques</strong>, gérées par{' '}
                      <strong>28 membres</strong> à travers{' '}
                      <strong>3 départements</strong>, l&apos;application centralisera
                      l&apos;ensemble des données dans une base relationnelle avec
                      contrôle d&apos;accès par rôle, tableau de bord temps réel, et
                      capacités d&apos;export.
                    </p>
                    <p>
                      Le déploiement progressif sur <strong>14 semaines</strong>,
                      combiné à une stratégie de gestion du changement adaptée,
                      garantira une adoption réussie par l&apos;ensemble des équipes.
                    </p>
                  </div>
                </AccordionContent>
              </AccordionItem>

              <AccordionItem value="chiffres">
                <AccordionTrigger className="text-base font-semibold">
                  Chiffres clés du projet
                </AccordionTrigger>
                <AccordionContent>
                  <div className="grid gap-4 sm:grid-cols-2 lg:grid-cols-4">
                    {[
                      { label: 'Activités PTA', value: '267', icon: Target },
                      { label: 'Membres AAEA', value: '28', icon: Users },
                      { label: 'Partenariats', value: '33', icon: Handshake },
                      { label: 'Semaines estimées', value: '14', icon: CalendarDays },
                    ].map((stat) => (
                      <div
                        key={stat.label}
                        className="flex items-center gap-3 rounded-lg border bg-card p-4"
                      >
                        <div className="flex h-10 w-10 items-center justify-center rounded-lg bg-amber-100 dark:bg-amber-900/40">
                          <stat.icon className="h-5 w-5 text-amber-700" />
                        </div>
                        <div>
                          <p className="text-2xl font-bold">{stat.value}</p>
                          <p className="text-xs text-muted-foreground">{stat.label}</p>
                        </div>
                      </div>
                    ))}
                  </div>
                </AccordionContent>
              </AccordionItem>

              <AccordionItem value="axes">
                <AccordionTrigger className="text-base font-semibold">
                  Détail des 5 axes stratégiques
                </AccordionTrigger>
                <AccordionContent>
                  <div className="space-y-3">
                    {[
                      { axe: 'AXE 1', name: 'Renforcement des capacités', count: 34, total: 267 },
                      { axe: 'AXE 2', name: 'Services aux membres', count: 39, total: 267 },
                      { axe: 'AXE 3', name: 'Partenariats et alliances', count: 21, total: 267 },
                      { axe: 'AXE 4', name: 'Gouvernance institutionnelle', count: 101, total: 267 },
                      { axe: 'AXE 5', name: 'Données et numérique', count: 62, total: 267 },
                    ].map((a) => (
                      <div
                        key={a.axe}
                        className="flex flex-col gap-2 rounded-lg border bg-card p-4"
                      >
                        <div className="flex items-center justify-between">
                          <div>
                            <span className="text-xs font-semibold text-muted-foreground">
                              {a.axe}
                            </span>
                            <p className="text-sm font-semibold">{a.name}</p>
                          </div>
                          <span className="text-sm font-bold">
                            {a.count} activités
                          </span>
                        </div>
                        <Progress value={(a.count / a.total) * 100} className="h-2" />
                        <p className="text-xs text-right text-muted-foreground">
                          {Math.round((a.count / a.total) * 100)}% du total
                        </p>
                      </div>
                    ))}
                  </div>
                </AccordionContent>
              </AccordionItem>
            </Accordion>
          </div>
        </section>
      </main>

      {/* ========== FOOTER ========== */}
      <footer className="border-t bg-muted/40">
        <div className="mx-auto max-w-5xl px-6 py-8">
          <Separator className="mb-8" />
          <div className="flex flex-col items-center gap-3 text-center sm:flex-row sm:justify-between sm:text-left">
            <div>
              <p className="text-sm font-semibold">
                AAEA — Association Africaine de l&apos;Eau et de l&apos;Assainissement
              </p>
              <p className="text-xs text-muted-foreground">
                Document généré par Z.ai — Version 1.0
              </p>
            </div>
            <div className="flex items-center gap-4">
              <Badge variant="outline" className="text-xs">
                <FileText className="mr-1 h-3 w-3" />
                Cahier des Charges
              </Badge>
              <Badge variant="outline" className="text-xs">
                <CalendarDays className="mr-1 h-3 w-3" />
                Avril 2026
              </Badge>
            </div>
          </div>
        </div>
      </footer>
    </div>
  )
}
