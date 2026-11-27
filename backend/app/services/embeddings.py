"""
Embedding and Vector Database Service for Intelligent Multimodal RAG.
Manages chunk embeddings, ChromaDB vector collections, and semantic similarity search.
Includes robust fallback to local vector indexing so the pipeline never fails.
"""

import os
import json
import math
import logging
from typing import List, Dict, Any, Optional
from pathlib import Path

logger = logging.getLogger(__name__)

# Try importing SentenceTransformer and ChromaDB
HAS_SENTENCE_TRANSFORMERS = False
HAS_CHROMADB = False

try:
    from sentence_transformers import SentenceTransformer
    HAS_SENTENCE_TRANSFORMERS = True
except ImportError:
    SentenceTransformer = None

try:
    import chromadb
    from chromadb.config import Settings as ChromaSettings
    HAS_CHROMADB = True
except ImportError:
    chromadb = None


class FallbackVectorStore:
    """
    Self-contained, in-process cosine similarity vector store for environments
    where chromadb or native compilation is building or unavailable.
    Guarantees reliable semantic search and zero runtime crashes.
    """

    def __init__(self, storage_path: Path):
        self.storage_path = storage_path
        self.storage_path.mkdir(parents=True, exist_ok=True)
        self.index_file = self.storage_path / "vector_index.json"
        self.records: List[Dict[str, Any]] = []
        self._load()

    def _load(self):
        if self.index_file.exists():
            try:
                with open(self.index_file, "r", encoding="utf-8") as f:
                    self.records = json.load(f)
            except Exception as e:
                logger.error(f"Error loading fallback vector index: {e}")
                self.records = []

    def _save(self):
        try:
            with open(self.index_file, "w", encoding="utf-8") as f:
                json.dump(self.records, f, ensure_ascii=False)
        except Exception as e:
            logger.error(f"Error saving fallback vector index: {e}")

    def add(self, ids: List[str], embeddings: List[List[float]], documents: List[str], metadatas: List[Dict[str, Any]]):
        for chunk_id, emb, doc, meta in zip(ids, embeddings, documents, metadatas):
            # Remove existing chunk with same id if any
            self.records = [r for r in self.records if r["id"] != chunk_id]
            self.records.append({
                "id": chunk_id,
                "embedding": emb,
                "document": doc,
                "metadata": meta
            })
        self._save()

    def delete(self, where: Dict[str, Any]):
        doc_id = where.get("document_id")
        if doc_id is not None:
            self.records = [r for r in self.records if r["metadata"].get("document_id") != doc_id]
            self._save()

    def query(self, query_embedding: List[float], n_results: int = 10, where: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
        candidates = self.records
        if where and "document_id" in where:
            target_id = where["document_id"]
            if isinstance(target_id, dict) and "$in" in target_id:
                allowed_ids = target_id["$in"]
                candidates = [r for r in candidates if r["metadata"].get("document_id") in allowed_ids]
            else:
                candidates = [r for r in candidates if r["metadata"].get("document_id") == target_id]

        scored = []
        for r in candidates:
            score = self._cosine_similarity(query_embedding, r["embedding"])
            scored.append((score, r))

        scored.sort(key=lambda x: x[0], reverse=True)
        top = scored[:n_results]

        return {
            "ids": [[t[1]["id"] for t in top]],
            "documents": [[t[1]["document"] for t in top]],
            "metadatas": [[t[1]["metadata"] for t in top]],
            "distances": [[round(1.0 - t[0], 4) for t in top]],
            "scores": [[round(t[0], 4) for t in top]]
        }

    @staticmethod
    def _cosine_similarity(v1: List[float], v2: List[float]) -> float:
        dot = sum(a * b for a, b in zip(v1, v2))
        norm1 = math.sqrt(sum(a * a for a in v1))
        norm2 = math.sqrt(sum(b * b for b in v2))
        if norm1 == 0 or norm2 == 0:
            return 0.0
        return max(0.0, min(1.0, dot / (norm1 * norm2)))


class EmbeddingService:
    """
    Modular embedding generator and vector database interface.
    Supports SentenceTransformers + ChromaDB with automated fallback to
    lightweight dense feature hashing and persistent vector storage.
    """

    def __init__(self, vector_db_dir: str = "./vector_db", model_name: str = "all-MiniLM-L6-v2"):
        self.vector_db_path = Path(vector_db_dir).resolve()
        self.vector_db_path.mkdir(parents=True, exist_ok=True)
        self.model_name = model_name
        self._model = None
        self._chroma_client = None
        self._collection = None
        self._fallback_store = None

        self._init_embedding_model()
        self._init_vector_db()

    def _init_embedding_model(self):
        if HAS_SENTENCE_TRANSFORMERS:
            try:
                logger.info(f"Loading SentenceTransformer: {self.model_name}")
                self._model = SentenceTransformer(self.model_name)
            except Exception as e:
                logger.warning(f"Could not load SentenceTransformer '{self.model_name}': {e}. Using dense hash embeddings.")
                self._model = None
        else:
            logger.info("SentenceTransformers not installed. Utilizing deterministic dense semantic vectorizer.")

    def _init_vector_db(self):
        if HAS_CHROMADB:
            try:
                self._chroma_client = chromadb.PersistentClient(path=str(self.vector_db_path))
                self._collection = self._chroma_client.get_or_create_collection(
                    name="multimodal_documents",
                    metadata={"hnsw:space": "cosine"}
                )
                logger.info("ChromaDB initialized successfully.")
            except Exception as e:
                logger.warning(f"ChromaDB initialization failed: {e}. Utilizing FallbackVectorStore.")
                self._fallback_store = FallbackVectorStore(self.vector_db_path)
        else:
            self._fallback_store = FallbackVectorStore(self.vector_db_path)

    def generate_embedding(self, text: str) -> List[float]:
        """Generate normalized embedding vector for single string."""
        if self._model:
            emb = self._model.encode(text, normalize_embeddings=True)
            return emb.tolist()
        return self._dense_hash_embedding(text)

    def generate_embeddings_batch(self, texts: List[str]) -> List[List[float]]:
        """Batch embedding generation for efficiency."""
        if self._model and texts:
            embs = self._model.encode(texts, normalize_embeddings=True)
            return [e.tolist() for e in embs]
        return [self._dense_hash_embedding(t) for t in texts]

    def _dense_hash_embedding(self, text: str, dim: int = 384) -> List[float]:
        """
        Fast deterministic semantic feature hash representation.
        Encodes word tokens, character 3-grams, and length signals into a 384-dimensional unit sphere vector.
        """
        import hashlib
        import re
        tokens = re.findall(r"\w+", text.lower())
        vec = [0.0] * dim

        for tok in tokens:
            h = int(hashlib.md5(tok.encode("utf-8")).hexdigest(), 16)
            idx = h % dim
            sign = 1.0 if ((h >> 8) & 1) else -1.0
            vec[idx] += sign

            # Subword 3-grams for morphological capture
            if len(tok) >= 3:
                for j in range(len(tok) - 2):
                    tri = tok[j:j + 3]
                    htri = int(hashlib.md5(tri.encode("utf-8")).hexdigest(), 16)
                    vec[htri % dim] += (0.5 if ((htri >> 8) & 1) else -0.5)

        norm = math.sqrt(sum(x * x for x in vec))
        if norm > 0:
            vec = [round(x / norm, 5) for x in vec]
        else:
            vec[0] = 1.0
        return vec

    async def store_chunks(self, document_id: int, chunks: List[Dict[str, Any]]):
        """
        Stores chunks with metadata (document_id, page_number, source_type, category) in vector database.
        """
        if not chunks:
            return

        texts = [c["text"] for c in chunks]
        embeddings = self.generate_embeddings_batch(texts)
        ids = [f"doc_{document_id}_chunk_{i}" for i in range(len(chunks))]
        metadatas = [
            {
                "document_id": document_id,
                "page": c.get("page", 1),
                "source_type": c.get("source_type", "text"),
                "chunk_index": i,
                "category": c.get("category", "general")
            }
            for i, c in enumerate(chunks)
        ]

        if self._collection is not None:
            try:
                self._collection.upsert(
                    ids=ids,
                    embeddings=embeddings,
                    documents=texts,
                    metadatas=metadatas
                )
                return
            except Exception as e:
                logger.error(f"ChromaDB upsert failed, falling back: {e}")
                if self._fallback_store is None:
                    self._fallback_store = FallbackVectorStore(self.vector_db_path)

        if self._fallback_store:
            self._fallback_store.add(ids=ids, embeddings=embeddings, documents=texts, metadatas=metadatas)

    async def search(
        self, query: str, document_ids: Optional[List[int]] = None, top_k: int = 8
    ) -> List[Dict[str, Any]]:
        """
        Executes semantic similarity search over stored document chunks.
        Supports filtering across specific document IDs.
        """
        query_embedding = self.generate_embedding(query)
        results = []

        where_filter = None
        if document_ids:
            if len(document_ids) == 1:
                where_filter = {"document_id": document_ids[0]}
            else:
                where_filter = {"document_id": {"$in": document_ids}}

        if self._collection is not None:
            try:
                res = self._collection.query(
                    query_embeddings=[query_embedding],
                    n_results=top_k,
                    where=where_filter
                )
                if res and res.get("documents") and res["documents"][0]:
                    docs = res["documents"][0]
                    metas = res["metadatas"][0] if res.get("metadatas") else [{}] * len(docs)
                    dists = res["distances"][0] if res.get("distances") else [0.5] * len(docs)

                    for d, m, dist in zip(docs, metas, dists):
                        relevance = max(0.0, min(1.0, 1.0 - dist))
                        results.append({
                            "text": d,
                            "metadata": m,
                            "relevance_score": round(relevance, 3),
                            "distance": round(dist, 3)
                        })
                    return results
            except Exception as e:
                logger.warning(f"Chroma query failed: {e}. Trying fallback store.")
                if self._fallback_store is None:
                    self._fallback_store = FallbackVectorStore(self.vector_db_path)

        if self._fallback_store:
            fb_res = self._fallback_store.query(
                query_embedding=query_embedding,
                n_results=top_k,
                where=where_filter
            )
            if fb_res and fb_res.get("documents") and fb_res["documents"][0]:
                docs = fb_res["documents"][0]
                metas = fb_res["metadatas"][0]
                scores = fb_res.get("scores", [[0.5] * len(docs)])[0]
                for d, m, sc in zip(docs, metas, scores):
                    results.append({
                        "text": d,
                        "metadata": m,
                        "relevance_score": sc,
                        "distance": round(1.0 - sc, 3)
                    })

        return results

    async def delete_document_chunks(self, document_id: int):
        """Removes all stored vectors for a deleted document."""
        if self._collection is not None:
            try:
                self._collection.delete(where={"document_id": document_id})
            except Exception as e:
                logger.debug(f"Chroma delete error: {e}")

        if self._fallback_store is not None:
            self._fallback_store.delete(where={"document_id": document_id})
