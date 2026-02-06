# SmartFit Pro - Premium Smartwatch Landing Page

Een professionele, geanimeerde product landing page voor de SmartFit Pro smartwatch.

![SmartFit Pro Preview](public/hero-watch.jpg)

## Features

- ✨ **Particle Background** - Zwevende deeltjes met verbindingslijnen
- 🌈 **Aurora Effects** - Kleurrijke gradient gloed effecten
- 🎯 **Floating Animations** - Zwevend product effect
- 💎 **Glass Morphism** - Moderne frosted glass kaarten
- ⚡ **Glow Effects** - Pulsing glow op knoppen
- 📱 **Fully Responsive** - Werkt op alle devices

## Tech Stack

- React + TypeScript
- Vite
- Tailwind CSS
- shadcn/ui components
- Lucide React icons

## Live Demo

🌐 **Website:** https://2dgqzhgoay72a.ok.kimi.link

## Shopify Integratie

Om deze website te koppelen aan Shopify:

1. Maak een Shopify Buy Button aan in je Shopify Admin
2. Vervang de "Koop Nu" knoppen in `src/App.tsx` met de Shopify Buy Button code
3. Deploy opnieuw

## Local Development

```bash
# Installeer dependencies
npm install

# Start development server
npm run dev

# Build voor productie
npm run build
```

## Project Structuur

```
├── public/           # Afbeeldingen en assets
│   ├── hero-watch.jpg
│   ├── feature-heart.jpg
│   ├── feature-fitness.jpg
│   ├── feature-sleep.jpg
│   └── feature-smart.jpg
├── src/
│   ├── App.tsx      # Hoofd component met alle secties
│   ├── index.css    # Styling en animaties
│   ├── main.tsx     # Entry point
│   └── components/  # UI components (shadcn)
└── index.html       # HTML template
```

## Secties

1. **Hero** - Indrukwekkende openingssectie met zwevend product
2. **Features** - 4 functiekaarten (Hartslag, Fitness, Slaap, Notifications)
3. **Specificaties** - Technische details
4. **Galerij** - Productfoto's
5. **Reviews** - Klantbeoordelingen
6. **CTA** - Call-to-action met prijs

## Deployen

### Optie 1: Vercel (Aanbevolen)
```bash
npm i -g vercel
vercel
```

### Optie 2: Netlify
```bash
npm run build
# Upload de dist/ folder naar Netlify
```

### Optie 3: GitHub Pages
1. Push naar GitHub
2. Ga naar Settings → Pages
3. Selecteer branch en folder

## Credits

- Ontwerp & Development: Kimi AI
- Product afbeeldingen: AI Generated
- Icons: Lucide React

## License

MIT License
