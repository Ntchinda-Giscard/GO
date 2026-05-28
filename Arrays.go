package main

import (
	"crypto/sha256"
	"fmt"
)

func Arrays() {
	var a [3]int
	var r [3]int = [3]int{1, 2, 3}
	var q [3]int = [3]int{1, 2}
	p := [...]int{1, 2, 3}

	fmt.Printf("First element = %v\n", a[0])
	fmt.Printf("Last element = %v\n", a[len(a)-1])
	fmt.Printf("New arrays %v, %v, %v\n", r, q, p)
	fmt.Printf("%T\n", p)

	// The size of an array is part of its type
	type Currency int
	const (
		USD Currency = iota
		EUR
		GBP
		RMB
	)
	symbol := [...]string{USD: "$", GBP: "£", RMB: "¥", EUR: "€"}

	fmt.Println(RMB, symbol[RMB])

	experimentalArray := [...]int{99}
	fmt.Println(experimentalArray)

	fmt.Printf("The capacity of q: is %v, and the length of q is %v\n", cap(q), len(q))

	c1 := sha256.Sum256([]byte("xoxo"))
	c2 := sha256.Sum256([]byte("X"))
	fmt.Printf("%x\n%x\n%t\n%T\n", c1, c2, c1 == c2, c1)
}
