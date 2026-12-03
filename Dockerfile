FROM node:22-alpine
RUN apk add --no-cache tzdata
ENV NODE_ENV=production TZ=Africa/Abidjan DATA_DIR=/data PORT=3000 HOST=0.0.0.0
WORKDIR /app
# versions figées par package-lock.json : même installation à chaque déploiement
COPY package.json package-lock.json ./
RUN npm ci --omit=dev && npm cache clean --force
# tous les fichiers .js de la racine (server, mailer, kprint, pointage, xlsximg, scripts de plats...) + données des plats
COPY *.js plats-resto*.json ./
COPY public ./public
COPY defaults ./defaults
RUN mkdir -p /data && chown -R node:node /data /app
USER node
VOLUME /data
EXPOSE 3000
HEALTHCHECK --interval=30s --timeout=5s --start-period=25s CMD wget -qO- http://127.0.0.1:3000/healthz >/dev/null || exit 1
# les scripts de plats ne font rien tant que la base n'existe pas (1er démarrage) ni quand ils ont déjà tourné
CMD ["sh","-c","node charger-plats.js; node ajouter-plats-v2.js; node riz-sans-stock.js; exec node server.js"]
