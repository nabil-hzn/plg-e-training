FROM node:20-alpine
WORKDIR /app
COPY package.json ./
RUN npm install --omit=dev
COPY server.js index.html pontiac_icon_navy.png pontiac_icon_white.png favicon_navy.png favicon_white.png bond-letter-mpl.pdf bond-letter-mppl.pdf bond-letter-plpl.pdf sw.js manifest.webmanifest icon-192.png icon-512.png icon-maskable-512.png apple-touch-icon.png ./
RUN node --check server.js
ENV PORT=8080
EXPOSE 8080
CMD ["node", "server.js"]
