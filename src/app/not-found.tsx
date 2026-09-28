import Link from "next/link";
export default function NotFound() {
  return (
    <div className="container-x py-20 text-center">
      <h1 className="text-3xl font-bold text-navy">That page isn&apos;t here</h1>
      <p className="mt-3 text-muted">It may have moved. Try the tools or the blog.</p>
      <div className="mt-6 flex gap-3 justify-center"><Link href="/#tools" className="btn btn-primary">All tools</Link><Link href="/blog" className="btn btn-secondary">Blog</Link></div>
    </div>
  );
}
