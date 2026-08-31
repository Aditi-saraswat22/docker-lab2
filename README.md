# Lab 2: Containerization & Kubernetes Orchestration

**Student Name**: Aditi  
**Roll Number**: 2301010020  
**Course**: Containerization & Kubernetes Orchestration  
**Lab Assignment**: Lab 2 (Task 1 & Task 2)

---

## 📌 Repository Overview

This repository contains the complete implementation, Dockerfiles, configuration files, and documentation for **Lab 2: Containerization & Kubernetes Orchestration**.

### 📁 Directory Structure
```
.
├── lab2_containerize/           # Task 1: Containerization of Sample App
│   ├── Dockerfile               # Dockerfile with nginx:alpine base & healthcheck
│   ├── html/                    # Web Application Source
│   │   └── index.html           # Custom Glassmorphic Status Dashboard
│   └── screenshots/             # Step-by-step terminal & browser screenshots
├── lab2_manage/                 # Task 2: Container & Image Management
│   ├── compose.yaml             # Docker Compose multi-container configuration
│   ├── html/                    # Multi-container Compose Status Dashboard
│   │   └── index.html           # Custom Compose Dashboard Page
│   └── screenshots/             # Step-by-step terminal & browser screenshots
├── Lab2_Question1_Containerization.docx # Lab 1 Final Report Document
├── Lab2_Question2_Management.docx       # Lab 2 Final Report Document
├── run_tasks_and_screenshots.py          # Python automation script
└── README.md                             # Repository Documentation
```

---

## 🚀 Task 1: Containerize a Sample Application Using Docker

### Objective
Containerize a custom single-page web dashboard using Docker, write a multi-stage/layered `Dockerfile`, build the image, run the container with resource constraints, and inspect image layers and container behavior.

### Key Implementation Steps
1. **Dockerfile Configuration**: Uses `nginx:alpine` base image with built-in health check probes (`HEALTHCHECK`).
2. **Build Image**: `docker build -t sample-web:1.0 .`
3. **Inspect Image Layers**: `docker image history sample-web:1.0` and `docker inspect sample-web:1.0`
4. **Deploy Container**: `docker run -d --name sample-web-container -p 8080:80 --memory 256m --cpus 0.5 sample-web:1.0`
5. **Verify & Monitor**: Checked running state (`docker ps`), resource metrics (`docker stats`), and execution logs (`docker logs`).
6. **Offline Archive & Restore**: Saved image to tar archive (`docker save`), deleted local copies, restored from archive (`docker load`), and redeployed.

---

## 🛠️ Task 2: Manage Docker Containers and Images

### Objective
Demonstrate complete container lifecycle management, configure a local private Docker Registry to tag and push custom images, and orchestrate a multi-container stack (Nginx + Redis) using Docker Compose.

### Key Implementation Steps
1. **Lifecycle Management**: Tested container creation, grace stop (`docker stop`), state inspection (`docker inspect`), restart (`docker start`), and force removal (`docker rm -f`).
2. **Local Registry Operations**:
   - Deployed a private registry container on port 5000: `docker run -d -p 5000:5000 --name local-registry registry:2`
   - Tagged custom image: `docker tag sample-web:1.0 localhost:5000/sample-web:latest`
   - Pushed image to registry: `docker push localhost:5000/sample-web:latest`
   - Removed local image copies and verified pulling from private registry: `docker pull localhost:5000/sample-web:latest`
3. **Multi-Container Orchestration (Docker Compose)**:
   - Configured `compose.yaml` declaring an Nginx web frontend and a Redis caching database linked via a custom bridge network (`compose-net`) and persistent volume (`redis-data`).
   - Deployed stack: `docker compose up -d`
   - Inspected services & networking: `docker compose ps` and `docker network ls`
   - Aggregated logs: `docker compose logs`
   - Teardown stack & volumes: `docker compose down -v`

---

## 🧪 How to Run Locally

### Prerequisites
- Docker Engine / Docker Desktop (v24.0+)
- Docker Compose (v2.0+)

### Running Task 1
```bash
cd lab2_containerize
docker build -t sample-web:1.0 .
docker run -d --name sample-web-container -p 8080:80 sample-web:1.0
# Access via browser at http://localhost:8080
```

### Running Task 2 (Docker Compose)
```bash
cd lab2_manage
docker compose up -d
# Access web frontend at http://localhost:8082
```

---

## 📄 Submission Files
- `Lab2_Question1_Containerization.docx`
- `Lab2_Question2_Management.docx`
